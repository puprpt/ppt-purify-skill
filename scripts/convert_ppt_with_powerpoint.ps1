param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"
$presentation = $null
$powerPoint = $null

try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    try {
        $powerPoint.Visible = $false
    }
    catch {
        # Some PowerPoint versions do not allow changing Visible.
        # The presentation is still opened with WithWindow=$false below.
    }

    # msoTrue=-1, msoFalse=0.
    # Open parameters: FileName, ReadOnly, Untitled, WithWindow.
    $presentation = $powerPoint.Presentations.Open($InputPath, -1, 0, 0)
    $outputDirectory = Split-Path -Parent $OutputPath
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }

    # ppSaveAsOpenXMLPresentation = 24.
    $presentation.SaveAs($OutputPath, 24)
    $presentation.Close()
}
finally {
    if ($null -ne $presentation) {
        try {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null
        }
        catch {
        }
    }
    if ($null -ne $powerPoint) {
        try {
            $powerPoint.Quit()
        }
        catch {
        }
        try {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint) | Out-Null
        }
        catch {
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
