# Run with the shared portfolio environment. Stop before publishing partial data.
$ErrorActionPreference = 'Stop'
$python = Join-Path $PSScriptRoot '..\.venv\Scripts\python.exe'
Push-Location -LiteralPath $PSScriptRoot
try {
    & $python -B scraper.py --mode scroll --limit 24
    if ($LASTEXITCODE) { throw 'Scroll test failed' }
    $sample = @(Import-Csv -LiteralPath 'output\products.csv' -Encoding UTF8)
    if ($sample.Count -ne 24) { throw 'Expected 24 scroll products' }

    & $python -B scraper.py
    if ($LASTEXITCODE) { throw 'Full AJAX run failed' }
    & $python -B compare_static.py
    if ($LASTEXITCODE) { throw 'Static comparison failed' }
    & $python -B portfolio/make_cover.py
    if ($LASTEXITCODE) { throw 'Cover generation failed' }
    Get-Content -LiteralPath 'output\static_vs_js.txt' -Encoding UTF8
    Get-Item -LiteralPath 'output\products.xlsx','output\products.csv','portfolio\cover.png' |
        Select-Object Name, Length
} finally {
    Pop-Location
}
