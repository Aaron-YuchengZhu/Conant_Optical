# Thin entry point: run.ps1 -Mode legacy|standard|compare <其余参数>
$target = Join-Path $PSScriptRoot 'scripts\run-audit.ps1'
if (-not (Test-Path -LiteralPath $target)) { throw "run-audit.ps1 not found: $target" }
& $target @args
exit $LASTEXITCODE
