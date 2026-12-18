# Kompilasi laporan MORRIS IF 26 dengan MiKTeX.
# powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File .\compile-latex.ps1
# Tambahkan -Clean untuk langsung membersihkan atau -KeepAux untuk menyimpan.
# Tambahkan -Docx untuk membuat salinan Word dari PDF dengan Python dan python-docx.
[CmdletBinding(DefaultParameterSetName='Clean')]
param(
    [switch]$Docx,
    [Parameter(ParameterSetName='Clean')][switch]$Clean,
    [Parameter(ParameterSetName='Keep')][switch]$KeepAux
)

$ErrorActionPreference = 'Stop'
$TexFile = 'Template-Pengganti Puncak-MORRIS-IF-26'
$Build = Join-Path $PSScriptRoot 'tmp\latex'
$OutputDir = Join-Path $PSScriptRoot 'output\pdf'
$Draft = Join-Path $Build "$TexFile.pdf"
$Log = Join-Path $Build "$TexFile.log"
$Pdf = Join-Path $OutputDir 'Templat-MORRIS-IF-26.pdf'

function Export-MorrisDocx {
    param([string]$SourcePdf, [string]$Destination)
    $Converter = (Get-Command pdftohtml.exe -CommandType Application).Source
    $Bundled = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
    $Python = if (Test-Path -LiteralPath $Bundled) { $Bundled } else { (Get-Command python.exe).Source }
    & $Python (Join-Path $PSScriptRoot 'export_docx.py') $Converter $SourcePdf $Destination
    if ($LASTEXITCODE -ne 0) { throw 'Ekspor DOCX gagal. Periksa pesan di atas.' }
}
Push-Location -LiteralPath $PSScriptRoot
try {
    Write-Host "Kompilasi MORRIS IF 26  |  $TexFile.tex" -ForegroundColor Cyan
    if (!(Test-Path -LiteralPath "$TexFile.tex" -PathType Leaf)) {
        throw "Berkas $TexFile.tex tidak ditemukan di folder skrip."
    }
    $Engine = (Get-Command xelatex.exe -CommandType Application).Source
    New-Item -ItemType Directory -Path $Build, $OutputDir -Force | Out-Null
    if (Test-Path -LiteralPath $Draft -PathType Leaf) {
        Remove-Item -LiteralPath $Draft
    }

    # Daftar pustaka ditulis langsung dengan thebibliography, tanpa BibTeX.
    $Options = '--disable-installer', '-interaction=nonstopmode', '-halt-on-error', '-file-line-error'
    foreach ($Pass in 1..3) {
        Write-Host "[$Pass/3] Menjalankan XeLaTeX..." -ForegroundColor Yellow
        $Tail = & $Engine @Options "-output-directory=$Build" "$TexFile.tex" | Select-Object -Last 15
        if ($LASTEXITCODE -ne 0) {
            $Tail | Out-Host
            throw "XeLaTeX gagal pada putaran $Pass. Periksa $Log"
        }
    }
    if (!(Test-Path -LiteralPath $Draft -PathType Leaf) -or (Get-Item -LiteralPath $Draft).Length -eq 0) {
        throw "PDF baru tidak ditemukan. Periksa $Log"
    }
    $Issues = Select-String -LiteralPath $Log -Pattern 'Warning:|Overfull|Underfull|Missing character:'
    if ($Issues) { $Issues | ForEach-Object { Write-Warning $_.Line } }

    # Perbarui hasil hanya setelah semua putaran berhasil.
    Move-Item -LiteralPath $Draft -Destination $Pdf -Force
    $Info = Get-Item -LiteralPath $Pdf
    Write-Host "PDF berhasil dibuat: $Pdf" -ForegroundColor Green
    Write-Host ('Ukuran {0:N2} KB | Diperbarui {1:dd-MM-yyyy HH:mm:ss}' -f ($Info.Length / 1KB), $Info.LastWriteTime)

    if (!$Clean -and !$KeepAux) {
        $Clean = (Read-Host 'Hapus berkas bantu? (y/n)') -eq 'y'
    }
    if ($Clean) {
        # Hanya berkas bantu laporan ini, termasuk hasil kompilasi manual di folder sumber.
        $Suffixes = '.aux', '.log', '.out', '.toc', '.lot', '.lof', '.lap', '.equ',
                    '.bbl', '.blg', '.bcf', '.run.xml', '-blx.bib', '.synctex.gz',
                    '.fls', '.fdb_latexmk', '.xdv'
        foreach ($Folder in $Build, $PSScriptRoot) {
            foreach ($Suffix in $Suffixes) {
                $Path = Join-Path $Folder "$TexFile$Suffix"
                if (Test-Path -LiteralPath $Path -PathType Leaf) {
                    Remove-Item -LiteralPath $Path
                }
            }
        }
        Write-Host 'Berkas bantu laporan telah dihapus.' -ForegroundColor Green
    }
    else { Write-Host "Berkas bantu disimpan di $Build" }
    if ($Docx) {
        $WordFile = Join-Path $PSScriptRoot 'output\docx\Templat-MORRIS-IF-26.docx'
        Write-Host 'Menyusun DOCX dari hasil XeLaTeX...' -ForegroundColor Yellow
        Export-MorrisDocx -SourcePdf $Pdf -Destination $WordFile
        Write-Host "DOCX berhasil dibuat: $WordFile" -ForegroundColor Green
    }
}
catch {
    Write-Host "Gagal: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
finally {
    Pop-Location
}
exit 0
