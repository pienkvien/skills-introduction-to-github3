#Requires -Version 5.1
<#
.SYNOPSIS
    Automates lookup of Belgian enterprise numbers on NBB Consult website.
.DESCRIPTION
    Reads enterprise numbers from an Excel column and searches each one on
    https://consult.cbso.nbb.be/, then downloads or processes the latest PDF.
.NOTES
    Prerequisites:
    1. Install Selenium module: Install-Module -Name Selenium -Scope CurrentUser
    2. Chrome browser installed
    3. ChromeDriver matching your Chrome version (Selenium module may handle this)
    4. ImportExcel module: Install-Module -Name ImportExcel -Scope CurrentUser
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ExcelPath,

    [Parameter(Mandatory = $false)]
    [string]$ColumnName = "EnterpriseNumber",  # Column header name in Excel

    [Parameter(Mandatory = $false)]
    [int]$SleepSeconds = 30,

    [Parameter(Mandatory = $false)]
    [string]$OutputFolder = ".\Downloads",

    [Parameter(Mandatory = $false)]
    [int]$PdfLineToSelect = 1  # Which PDF line to select (1 = latest/first)
)

# Import required modules
try {
    Import-Module Selenium -ErrorAction Stop
    Import-Module ImportExcel -ErrorAction Stop
}
catch {
    Write-Error "Required modules not found. Please install them first:`nInstall-Module -Name Selenium -Scope CurrentUser`nInstall-Module -Name ImportExcel -Scope CurrentUser"
    exit 1
}

# Create output folder if it doesn't exist
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}

# Read Excel file
Write-Host "Reading Excel file: $ExcelPath" -ForegroundColor Cyan
try {
    $excelData = Import-Excel -Path $ExcelPath
    $enterpriseNumbers = $excelData.$ColumnName | Where-Object { $_ -ne $null -and $_ -ne "" }
    Write-Host "Found $($enterpriseNumbers.Count) enterprise numbers to process" -ForegroundColor Green
}
catch {
    Write-Error "Failed to read Excel file: $_"
    exit 1
}

# Configure Chrome options
$chromeOptions = New-Object OpenQA.Selenium.Chrome.ChromeOptions
$chromeOptions.AddArgument("--start-maximized")
$chromeOptions.AddUserProfilePreference("download.default_directory", (Resolve-Path $OutputFolder).Path)
$chromeOptions.AddUserProfilePreference("download.prompt_for_download", $false)
$chromeOptions.AddUserProfilePreference("plugins.always_open_pdf_externally", $true)

# Initialize the Chrome driver
Write-Host "Starting Chrome browser..." -ForegroundColor Cyan
try {
    $driver = New-Object OpenQA.Selenium.Chrome.ChromeDriver($chromeOptions)
    $driver.Manage().Timeouts().ImplicitWait = [TimeSpan]::FromSeconds(10)
}
catch {
    Write-Error "Failed to start Chrome driver: $_"
    exit 1
}

# Process each enterprise number
$results = @()
$counter = 0

foreach ($enterpriseNumber in $enterpriseNumbers) {
    $counter++
    Write-Host "`n[$counter/$($enterpriseNumbers.Count)] Processing: $enterpriseNumber" -ForegroundColor Yellow

    $result = [PSCustomObject]@{
        EnterpriseNumber = $enterpriseNumber
        Status           = "Pending"
        PdfName          = ""
        Error            = ""
        Timestamp        = Get-Date
    }

    try {
        # Navigate to NBB Consult
        $driver.Navigate().GoToUrl("https://consult.cbso.nbb.be/")
        Start-Sleep -Seconds 3

        # Accept cookies if the popup appears (adjust selector as needed)
        try {
            $cookieButton = $driver.FindElement([OpenQA.Selenium.By]::Id("onetrust-accept-btn-handler"))
            if ($cookieButton) {
                $cookieButton.Click()
                Start-Sleep -Seconds 1
            }
        }
        catch {
            # Cookie popup may not appear, continue
        }

        # Find the search input field and enter the enterprise number
        # Note: You may need to adjust these selectors based on the actual page structure
        $searchField = $driver.FindElement([OpenQA.Selenium.By]::CssSelector("input[type='text'], input[type='search'], #searchInput, .search-input"))
        $searchField.Clear()
        $searchField.SendKeys($enterpriseNumber)

        # Submit the search (press Enter or click search button)
        $searchField.SendKeys([OpenQA.Selenium.Keys]::Enter)
        # Or find and click a search button:
        # $searchButton = $driver.FindElement([OpenQA.Selenium.By]::CssSelector("button[type='submit'], .search-button"))
        # $searchButton.Click()

        Start-Sleep -Seconds 5  # Wait for results to load

        # Find PDF links in results (adjust selector based on actual page structure)
        # NBB typically shows a list of annual accounts with PDF links
        $pdfLinks = $driver.FindElements([OpenQA.Selenium.By]::CssSelector("a[href*='.pdf'], a[href*='pdf'], .pdf-link, tr.result-row"))

        if ($pdfLinks.Count -ge $PdfLineToSelect) {
            $selectedLink = $pdfLinks[$PdfLineToSelect - 1]  # Convert to 0-based index

            # Get PDF name or info before clicking
            $result.PdfName = $selectedLink.Text

            # Click to download/open the PDF
            $selectedLink.Click()

            Start-Sleep -Seconds 3  # Wait for download to start

            $result.Status = "Success"
            Write-Host "  -> Successfully processed. PDF: $($result.PdfName)" -ForegroundColor Green
        }
        else {
            $result.Status = "No PDF Found"
            $result.Error = "Found $($pdfLinks.Count) PDFs, but requested line $PdfLineToSelect"
            Write-Host "  -> No PDF found at line $PdfLineToSelect" -ForegroundColor Red
        }
    }
    catch {
        $result.Status = "Error"
        $result.Error = $_.Exception.Message
        Write-Host "  -> Error: $($_.Exception.Message)" -ForegroundColor Red
    }

    $results += $result

    # Wait before next request (except for the last one)
    if ($counter -lt $enterpriseNumbers.Count) {
        Write-Host "  Waiting $SleepSeconds seconds before next request..." -ForegroundColor Gray
        Start-Sleep -Seconds $SleepSeconds
    }
}

# Close the browser
Write-Host "`nClosing browser..." -ForegroundColor Cyan
$driver.Quit()

# Export results to CSV
$resultsPath = Join-Path $OutputFolder "lookup_results_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$results | Export-Csv -Path $resultsPath -NoTypeInformation
Write-Host "`nResults saved to: $resultsPath" -ForegroundColor Green

# Summary
Write-Host "`n=== Summary ===" -ForegroundColor Cyan
Write-Host "Total processed: $($results.Count)"
Write-Host "Successful: $(($results | Where-Object { $_.Status -eq 'Success' }).Count)" -ForegroundColor Green
Write-Host "Failed: $(($results | Where-Object { $_.Status -ne 'Success' }).Count)" -ForegroundColor Red

# Return results
return $results
