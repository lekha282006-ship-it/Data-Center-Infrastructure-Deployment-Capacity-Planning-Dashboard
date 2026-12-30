param(
    [string]$ProjectRoot = (Split-Path -Parent $PSScriptRoot)
)

$ErrorActionPreference = "Stop"
$workbookPath = Join-Path $ProjectRoot "Data_Center_Infrastructure_Management.xlsx"
$screenshotFolder = Join-Path $ProjectRoot "screenshots"
New-Item -ItemType Directory -Force -Path $screenshotFolder | Out-Null
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ProjectScreenshotWindow {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr windowHandle);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr windowHandle, int command);
    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);
}
"@

function Save-ExcelScreenshot {
    param(
        [Parameter(Mandatory = $true)][string]$FileName,
        [Parameter(Mandatory = $true)][string]$SheetName,
        [Parameter(Mandatory = $true)][int]$Zoom,
        [int]$ScrollColumn = 1,
        [string]$SelectStart = "A1"
    )

    $sheet = $workbook.Worksheets.Item($SheetName)
    $window = $workbook.Windows.Item(1)
    $null = $window.Activate()
    $null = $sheet.Activate()
    $window.WindowState = -4137
    $window.Zoom = $Zoom
    $window.ScrollColumn = $ScrollColumn
    $window.ScrollRow = 1
    $null = $sheet.Range($SelectStart).Select()
    $excel.StatusBar = $false
    $excel.ScreenUpdating = $true
    $excelProcessId = [uint32]0
    $null = [ProjectScreenshotWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelProcessId)
    $shell = New-Object -ComObject WScript.Shell
    $null = $shell.AppActivate($excelProcessId)
    $null = [ProjectScreenshotWindow]::ShowWindow([IntPtr]$excel.Hwnd, 3)
    $null = [ProjectScreenshotWindow]::SetForegroundWindow([IntPtr]$excel.Hwnd)
    $captureDeadline = (Get-Date).AddSeconds(12)
    $excelIsForeground = $false
    while ((Get-Date) -lt $captureDeadline) {
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 300
        $foregroundProcessId = [uint32]0
        $foregroundWindow = [ProjectScreenshotWindow]::GetForegroundWindow()
        $null = [ProjectScreenshotWindow]::GetWindowThreadProcessId($foregroundWindow, [ref]$foregroundProcessId)
        if ($foregroundProcessId -eq $excelProcessId) {
            $excelIsForeground = $true
            break
        }
        $null = $shell.AppActivate($excelProcessId)
        $null = [ProjectScreenshotWindow]::SetForegroundWindow([IntPtr]$excel.Hwnd)
    }
    if (-not $excelIsForeground) {
        throw "Excel did not reach the foreground; refusing to save a misleading screenshot for $SheetName."
    }
    $window.WindowState = -4137
    $window.Zoom = $Zoom
    $window.ScrollColumn = $ScrollColumn
    $window.ScrollRow = 1
    $null = $sheet.Range($SelectStart).Select()
    [System.Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 1400

    $bounds = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
    $bitmap = New-Object System.Drawing.Bitmap($bounds.Width, $bounds.Height)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.CopyFromScreen($bounds.Location, [System.Drawing.Point]::Empty, $bounds.Size)
        $titleBarPixel = $bitmap.GetPixel(500, 30)
        if (
            $titleBarPixel.R -lt 40 -or $titleBarPixel.R -gt 140 -or
            $titleBarPixel.G -lt 40 -or $titleBarPixel.G -gt 140 -or
            $titleBarPixel.B -lt 40 -or $titleBarPixel.B -gt 140 -or
            [Math]::Abs([int]$titleBarPixel.R - [int]$titleBarPixel.G) -gt 25 -or
            [Math]::Abs([int]$titleBarPixel.G - [int]$titleBarPixel.B) -gt 25
        ) {
            throw "The captured desktop at 500x30 is not showing the Excel window for $SheetName; refusing to save the image."
        }
        $outputPath = Join-Path $screenshotFolder $FileName
        $bitmap.Save($outputPath, [System.Drawing.Imaging.ImageFormat]::Png)
        Write-Output "$FileName ($($bounds.Width)x$($bounds.Height))"
    }
    finally {
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

$excel = $null
$workbook = $null
try {
    if (-not (Test-Path -LiteralPath $workbookPath)) {
        throw "The finished Excel workbook was not found: $workbookPath"
    }

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $workbook = $excel.Workbooks.Open($workbookPath, 0, $true)
    $excel.WindowState = -4137

    if ($workbook.SlicerCaches.Count -ne 3) {
        throw "Expected all three native dashboard slicers before capturing screenshots."
    }

    $dashboard = $workbook.Worksheets.Item("Executive Dashboard")
    $slicerLayout = @(
        @{ Index = 1; Left = 845; Top = 52; Width = 235; Height = 92 },
        @{ Index = 2; Left = 845; Top = 151; Width = 235; Height = 151 },
        @{ Index = 3; Left = 845; Top = 309; Width = 235; Height = 125 }
    )
    foreach ($item in $slicerLayout) {
        $shape = $workbook.SlicerCaches.Item($item.Index).Slicers.Item(1).Shape
        $shape.Left = $item.Left
        $shape.Top = $item.Top
        $shape.Width = $item.Width
        $shape.Height = $item.Height
    }
    $null = $excel.CalculateFullRebuild()

    Save-ExcelScreenshot -FileName "01-project-overview.png" -SheetName "Project Overview" -SelectStart "A1" -Zoom 75
    Save-ExcelScreenshot -FileName "02-executive-dashboard.png" -SheetName "Executive Dashboard" -SelectStart "A1" -Zoom 75
    Save-ExcelScreenshot -FileName "03-gantt-chart.png" -SheetName "Gantt Chart" -SelectStart "N5" -ScrollColumn 14 -Zoom 80

    foreach ($fileName in @("01-project-overview.png", "02-executive-dashboard.png", "03-gantt-chart.png")) {
        $screenshotPath = Join-Path $screenshotFolder $fileName
        if (-not (Test-Path -LiteralPath $screenshotPath) -or (Get-Item -LiteralPath $screenshotPath).Length -lt 25000) {
            throw "The screenshot is missing or unexpectedly small: $screenshotPath"
        }
    }
}
finally {
    if ($workbook) {
        $workbook.Close($false)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
