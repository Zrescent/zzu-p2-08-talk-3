param(
    [Parameter(Mandatory = $true)][string]$PptxPath,
    [Parameter(Mandatory = $true)][string]$PdfPath,
    [Parameter(Mandatory = $true)][string]$DiagnosticsPath
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$application = $null
$presentation = $null
try {
    $source = (Resolve-Path -LiteralPath $PptxPath).Path
    $pdf = [System.IO.Path]::GetFullPath($PdfPath)
    $diagnostics = [System.IO.Path]::GetFullPath($DiagnosticsPath)
    $application = New-Object -ComObject PowerPoint.Application
    $presentation = $application.Presentations.Open($source, $true, $false, $false)
    $slideCount = $presentation.Slides.Count
    $version = $application.Version
    # SaveAs PDF is reliable through Windows PowerPoint COM; ExportAsFixedFormat
    # has an Object-typed overload that Windows PowerShell 5.1 may fail to bind.
    $presentation.SaveAs($pdf, 32)
    $record = @{
        renderer = "Microsoft PowerPoint"
        version = $version
        slide_count = $slideCount
        pdf = $pdf
    } | ConvertTo-Json
    [System.IO.File]::WriteAllText($diagnostics, $record, [System.Text.UTF8Encoding]::new($false))
}
finally {
    if ($null -ne $presentation) {
        $presentation.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
    }
    if ($null -ne $application) {
        $application.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($application)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
