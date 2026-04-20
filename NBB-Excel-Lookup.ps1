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
    2. Install ImportExcel module: Install-Module -Name ImportExcel -Scope CurrentUser
    3. Chrome browser installed (ChromeDriver is downloaded automatically)
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ExcelPath,

    [Parameter(Mandatory = $false)]
    [string]$ColumnName = "EnterpriseNumber",

    [Parameter(Mandatory = $false)]
    [int]$SleepSeconds = 30,

    [Parameter(Mandatory = $false)]
    [string]$OutputFolder = ".\Downloads",

    [Parameter(Mandatory = $false)]
    [int]$PdfLineToSelect = 1
)

# ─── Auto-manage ChromeDriver (no admin rights needed) ───────────────────────

function Get-ChromeVersion {
    $paths = @(
        "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",  # user install
        "$env:PROGRAMFILES\Google\Chrome\Application\chrome.exe",
        "${env:PROGRAMFILES(X86)}\Google\Chrome\Application\chrome.exe"
    )
    foreach ($p in $paths) {
        if (Test-Path $p) {
            return (Get-Item $p).VersionInfo.ProductVersion
        }
    }
    # Fallback: registry (works for both user and machine installs)
    try {
        return (Get-ItemProperty "HKCU:\SOFTWARE\Google\Chrome\BLBeacon" -ErrorAction Stop).version
    } catch {}
    try {
        return (Get-ItemProperty "HKLM:\SOFTWARE\Google\Chrome\BLBeacon" -ErrorAction Stop).version
    } catch {}
    throw "Chrome not found. Please install Google Chrome."
}

function Update-ChromeDriver {
    param([string]$DriverDir)

    $chromeVersion = Get-ChromeVersion
    $chromeMajor   = $chromeVersion.Split(".")[0]
    Write-Host "Detected Chrome version: $chromeVersion (major: $chromeMajor)" -ForegroundColor Cyan

    $driverExe     = Join-Path $DriverDir "chromedriver.exe"
    $versionFile   = Join-Path $DriverDir "chromedriver.version"
    $cachedVersion = if (Test-Path $versionFile) { Get-Content $versionFile } else { "" }

    if ($cachedVersion -like "$chromeMajor.*") {
        Write-Host "ChromeDriver $cachedVersion already matches Chrome $chromeMajor — skipping download." -ForegroundColor Green
        return $DriverDir
    }

    Write-Host "Downloading matching ChromeDriver for Chrome $chromeMajor..." -ForegroundColor Yellow

    # Chrome for Testing JSON API (works for Chrome 115+)
    $apiUrl   = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
    $manifest = Invoke-RestMethod -Uri $apiUrl -UseBasicParsing

    # Find the highest patch version matching our major
    $match = $manifest.versions |
        Where-Object { $_.version -like "$chromeMajor.*" } |
        Sort-Object { [version]$_.version } |
        Select-Object -Last 1

    if (-not $match) {
        throw "No ChromeDriver found for Chrome major version $chromeMajor."
    }

    $downloadUrl = ($match.downloads.chromedriver |
        Where-Object { $_.platform -eq "win64" }).url

    if (-not $downloadUrl) {
        $downloadUrl = ($match.downloads.chromedriver |
            Where-Object { $_.platform -eq "win32" }).url
    }

    if (-not $downloadUrl) {
        throw "No win32/win64 ChromeDriver download found for version $($match.version)."
    }

    $zipPath = Join-Path $env:TEMP "chromedriver_$($match.version).zip"
    Write-Host "Downloading: $downloadUrl" -ForegroundColor Gray
    Invoke-WebRequest -Uri $downloadUrl -OutFile $zipPath -UseBasicParsing

    # Extract — zip contains a subfolder like chromedriver-win64\chromedriver.exe
    $extractDir = Join-Path $env:TEMP "chromedriver_extract"
    if (Test-Path $extractDir) { Remove-Item $extractDir -Recurse -Force }
    Expand-Archive -Path $zipPath -DestinationPath $extractDir -Force

    $extractedExe = Get-ChildItem -Path $extractDir -Filter "chromedriver.exe" -Recurse | Select-Object -First 1
    if (-not $extractedExe) { throw "chromedriver.exe not found in downloaded archive." }

    if (-not (Test-Path $DriverDir)) { New-Item -ItemType Directory -Path $DriverDir -Force | Out-Null }
    Copy-Item $extractedExe.FullName -Destination $driverExe -Force

    $match.version | Set-Content $versionFile
    Remove-Item $zipPath -Force
    Remove-Item $extractDir -Recurse -Force

    Write-Host "ChromeDriver $($match.version) installed to $DriverDir" -ForegroundColor Green
    return $DriverDir
}

# ─── Main ────────────────────────────────────────────────────────────────────

try {
    Import-Module Selenium   -ErrorAction Stop
    Import-Module ImportExcel -ErrorAction Stop
}
catch {
    Write-Error "Required modules not found.`nInstall-Module -Name Selenium -Scope CurrentUser`nInstall-Module -Name ImportExcel -Scope CurrentUser"
    exit 1
}

if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}

# Download/update ChromeDriver into a local folder next to the script — no admin needed
$driverDir = Update-ChromeDriver -DriverDir (Join-Path $PSScriptRoot ".chromedriver")

Write-Host "Reading Excel file: $ExcelPath" -ForegroundColor Cyan
try {
    $excelData        = Import-Excel -Path $ExcelPath
    $enterpriseNumbers = $excelData.$ColumnName | Where-Object { $_ -ne $null -and $_ -ne "" }
    Write-Host "Found $($enterpriseNumbers.Count) enterprise numbers to process" -ForegroundColor Green
}
catch {
    Write-Error "Failed to read Excel file: $_"
    exit 1
}

$chromeOptions = New-Object OpenQA.Selenium.Chrome.ChromeOptions
$chromeOptions.AddArgument("--start-maximized")
$chromeOptions.AddUserProfilePreference("download.default_directory", (Resolve-Path $OutputFolder).Path)
$chromeOptions.AddUserProfilePreference("download.prompt_for_download", $false)
$chromeOptions.AddUserProfilePreference("plugins.always_open_pdf_externally", $true)

Write-Host "Starting Chrome browser..." -ForegroundColor Cyan
try {
    # Pass the local driver directory so Selenium uses our auto-downloaded driver
    $driver = New-Object OpenQA.Selenium.Chrome.ChromeDriver($driverDir, $chromeOptions)
    $driver.Manage().Timeouts().ImplicitWait = [TimeSpan]::FromSeconds(10)
}
catch {
    Write-Error "Failed to start Chrome driver: $_"
    exit 1
}

$results = @()
$counter  = 0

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
        $driver.Navigate().GoToUrl("https://consult.cbso.nbb.be/")
        Start-Sleep -Seconds 3

        # Dismiss cookie consent if present
        try {
            $cookieBtn = $driver.FindElement([OpenQA.Selenium.By]::Id("onetrust-accept-btn-handler"))
            if ($cookieBtn) { $cookieBtn.Click(); Start-Sleep -Seconds 1 }
        } catch {}

        $searchField = $driver.FindElement(
            [OpenQA.Selenium.By]::CssSelector("input[type='text'], input[type='search'], #searchInput, .search-input"))
        $searchField.Clear()
        $searchField.SendKeys($enterpriseNumber)
        $searchField.SendKeys([OpenQA.Selenium.Keys]::Enter)
        Start-Sleep -Seconds 5

        $pdfLinks = $driver.FindElements(
            [OpenQA.Selenium.By]::CssSelector("a[href*='.pdf'], a[href*='pdf'], .pdf-link, tr.result-row"))

        if ($pdfLinks.Count -ge $PdfLineToSelect) {
            $selectedLink   = $pdfLinks[$PdfLineToSelect - 1]
            $result.PdfName = $selectedLink.Text
            $selectedLink.Click()
            Start-Sleep -Seconds 3
            $result.Status = "Success"
            Write-Host "  -> Success. PDF: $($result.PdfName)" -ForegroundColor Green
        }
        else {
            $result.Status = "No PDF Found"
            $result.Error  = "Found $($pdfLinks.Count) PDFs, requested line $PdfLineToSelect"
            Write-Host "  -> No PDF at line $PdfLineToSelect" -ForegroundColor Red
        }
    }
    catch {
        $result.Status = "Error"
        $result.Error  = $_.Exception.Message
        Write-Host "  -> Error: $($_.Exception.Message)" -ForegroundColor Red
    }

    $results += $result

    if ($counter -lt $enterpriseNumbers.Count) {
        Write-Host "  Waiting $SleepSeconds seconds..." -ForegroundColor Gray
        Start-Sleep -Seconds $SleepSeconds
    }
}

$driver.Quit()

$resultsPath = Join-Path $OutputFolder "lookup_results_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$results | Export-Csv -Path $resultsPath -NoTypeInformation
Write-Host "`nResults saved to: $resultsPath" -ForegroundColor Green

Write-Host "`n=== Summary ===" -ForegroundColor Cyan
Write-Host "Total:   $($results.Count)"
Write-Host "Success: $(($results | Where-Object { $_.Status -eq 'Success' }).Count)" -ForegroundColor Green
Write-Host "Failed:  $(($results | Where-Object { $_.Status -ne 'Success' }).Count)" -ForegroundColor Red

return $results
