param(
    [string]$InputDir = "E:\Projects\Courses\CGAndGIS\hit-catalogue",
    [string]$OutputDir = "E:\Projects\Courses\CGAndGIS\hit-catalogue\rendered"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

try {
    $files = Get-ChildItem -LiteralPath $InputDir -Filter "*.docx" | Sort-Object Name
    foreach ($file in $files) {
        $docPath = $file.FullName
        $pdfPath = Join-Path $OutputDir ($file.BaseName + ".pdf")
        Write-Output ("opening {0}" -f $docPath)
        $doc = $word.Documents.OpenNoRepairDialog(
            $docPath,
            $false,
            $true,
            $false,
            "",
            "",
            $false,
            "",
            "",
            0,
            0,
            $false,
            $false,
            0,
            $true
        )
        try {
            $doc.ExportAsFixedFormat($pdfPath, 17)
            Write-Output ("rendered {0}" -f $pdfPath)
        }
        finally {
            $doc.Close($false)
        }
    }
}
finally {
    $word.Quit()
}
