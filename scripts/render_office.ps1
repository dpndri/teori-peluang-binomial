# Memperbarui daftar isi makalah lalu mengekspor makalah (.docx) dan slide (.pptx) ke PDF
# memakai Microsoft Word/PowerPoint. Jalankan dari folder proyek:
#   powershell -ExecutionPolicy Bypass -File scripts/render_office.ps1 [-Target docx|pptx|all]
param([string]$Target = "all")
$root = Split-Path -Parent $PSScriptRoot

if ($Target -in @("docx", "all")) {
    $docx = Join-Path $root "makalah\Makalah_Binomial_FreeThrow.docx"
    $pdf = [IO.Path]::ChangeExtension($docx, ".pdf")
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try {
        $d = $word.Documents.Open($docx)
        foreach ($toc in $d.TablesOfContents) { $toc.Update() }
        $d.Fields.Update() | Out-Null
        $d.Save()
        $d.ExportAsFixedFormat($pdf, 17)   # 17 = wdExportFormatPDF
        $pages = $d.ComputeStatistics(2)  # 2 = wdStatisticPages
        $d.Close()
        Write-Output "Makalah: $pages halaman -> $pdf"
    } finally { $word.Quit() }
}

if ($Target -in @("pptx", "all")) {
    $pptx = Join-Path $root "presentasi\Presentasi_Binomial_FreeThrow.pptx"
    if (Test-Path $pptx) {
        $pdf = [IO.Path]::ChangeExtension($pptx, ".pdf")
        $pp = New-Object -ComObject PowerPoint.Application
        try {
            $p = $pp.Presentations.Open($pptx, $true, $false, $false)
            $p.SaveAs($pdf, 32)   # 32 = ppSaveAsPDF
            Write-Output "Slide: $($p.Slides.Count) slide -> $pdf"
            $p.Close()
        } finally { $pp.Quit() }
    }
}
