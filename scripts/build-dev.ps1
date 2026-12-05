$ErrorActionPreference = "Stop"

if ((Test-Path "C:\Program Files\Go\bin") -and ($env:PATH -notlike "*C:\Program Files\Go\bin*")) {
    $env:PATH = "C:\Program Files\Go\bin;$env:USERPROFILE\go\bin;$env:PATH"
}

New-Item -ItemType Directory -Force -Path "dist", "tmp" | Out-Null

Write-Host "[build] Compilando motor Go a WebAssembly (dist/main.wasm)..."
$env:GOOS = "js"
$env:GOARCH = "wasm"
go build -o dist/main.wasm .
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Remove-Item Env:GOOS -ErrorAction SilentlyContinue
Remove-Item Env:GOARCH -ErrorAction SilentlyContinue

$goroot = (go env GOROOT).Trim()
if (Test-Path "$goroot\lib\wasm\wasm_exec.js") {
    Copy-Item "$goroot\lib\wasm\wasm_exec.js" "dist\wasm_exec.js" -Force
} elseif (Test-Path "$goroot\misc\wasm\wasm_exec.js") {
    Copy-Item "$goroot\misc\wasm\wasm_exec.js" "dist\wasm_exec.js" -Force
} else {
    Write-Error "No se encontró wasm_exec.js en GOROOT ($goroot)"
    exit 1
}

Copy-Item "index.html" "dist\index.html" -Force

Write-Host "[build] Compilando servidor estático local (tmp/devserver.exe)..."
go build -o tmp/devserver.exe ./cmd/devserver
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "[build] Compilación completada con éxito."
