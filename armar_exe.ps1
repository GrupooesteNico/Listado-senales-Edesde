# Arma ListadoSenales.exe (con lector de PDF incluido) y lo deja en ListadoSenales.zip
# Lo corre ARMAR_EXE.bat. Sin acentos a proposito (compatibilidad con PowerShell 5).
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
Set-Location -LiteralPath $PSScriptRoot

function Paso($t) { Write-Host ""; Write-Host "==> $t" -ForegroundColor Cyan }
function Ok($t) { Write-Host "    $t" -ForegroundColor Green }
function Falla($t) {
    Write-Host ""; Write-Host "ERROR: $t" -ForegroundColor Red
    Write-Host "Mandale una captura de esta ventana a quien te paso el kit."
    Read-Host "Apreta Enter para cerrar"; exit 1
}
function Refrescar-Path {
    $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User")
}
function Hay-Winget { return [bool](Get-Command winget -ErrorAction SilentlyContinue) }

function Buscar-Python {
    if (Get-Command py -ErrorAction SilentlyContinue) {
        try {
            $p = & py -3 -c "import sys; print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $p) { return ($p | Select-Object -First 1).Trim() }
        } catch {}
    }
    $cands = @(
        "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe",
        "C:\Program Files\Python312\python.exe",
        "C:\Program Files\Python313\python.exe",
        "C:\Program Files\Python311\python.exe")
    foreach ($c in $cands) { if (Test-Path $c) { return $c } }
    return $null
}

$TESS_DIR = "C:\Program Files\Tesseract-OCR"
$TESS_URL = "https://github.com/UB-Mannheim/tesseract/releases/download/v5.4.0.20240606/tesseract-ocr-w64-setup-5.4.0.20240606.exe"
$SPA_URL  = "https://github.com/tesseract-ocr/tessdata/raw/main/spa.traineddata"
$APP      = Join-Path $PSScriptRoot "dist\ListadoSenales"

Write-Host "ARMADO DE ListadoSenales.exe" -ForegroundColor Yellow
Write-Host "La primera vez tarda entre 5 y 15 minutos (descarga unos 300 MB). Puede pedir permiso de administrador."

# ---------------------------------------------------------------- 1. Python
Paso "1/6 Python"
$py = Buscar-Python
if (-not $py) {
    if (-not (Hay-Winget)) { Falla "No encontre Python ni winget. Instala Python 3.12 desde python.org (tildar 'Add python.exe to PATH') y volve a correr ARMAR_EXE.bat" }
    Write-Host "    Instalando Python 3.12 con winget..."
    winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements | Out-Host
    Refrescar-Path
    $py = Buscar-Python
    if (-not $py) { Falla "No pude instalar Python. Instalalo a mano desde python.org y volve a correr ARMAR_EXE.bat" }
}
Ok "Python: $py"

# ---------------------------------------------------------------- 2. Librerias
Paso "2/6 Librerias (PyInstaller, Excel, PDF, OCR, funcionales)"
if (-not (Test-Path ".venv\Scripts\python.exe")) { & $py -m venv .venv; if ($LASTEXITCODE -ne 0) { Falla "No pude crear el entorno de Python (.venv)" } }
$vpy = Join-Path $PSScriptRoot ".venv\Scripts\python.exe"
& $vpy -m pip install --upgrade pip --quiet --disable-pip-version-check
& $vpy -m pip install --quiet --disable-pip-version-check pyinstaller openpyxl pymupdf opencv-python-headless pytesseract numpy pdfplumber pypdfium2
if ($LASTEXITCODE -ne 0) { Falla "No pude instalar las librerias (revisa la conexion a internet o el proxy de la empresa)" }
Ok "Librerias instaladas"
& $vpy ListadoSenales.py --probar
if ($LASTEXITCODE -ne 0) { Falla "La autoprueba del programa fallo: esta version de ListadoSenales.py tiene un error. No se arma el .exe." }
Ok "Autoprueba del programa: OK"

# ---------------------------------------------------------------- 3. Tesseract
Paso "3/6 Tesseract OCR (lector de PDF)"
if (-not (Test-Path "$TESS_DIR\tesseract.exe")) {
    if (Hay-Winget) {
        Write-Host "    Instalando Tesseract con winget (puede pedir permiso de administrador)..."
        winget install -e --id UB-Mannheim.TesseractOCR --silent --accept-package-agreements --accept-source-agreements | Out-Host
    }
    if (-not (Test-Path "$TESS_DIR\tesseract.exe")) {
        Write-Host "    Descargando instalador de Tesseract..."
        $inst = Join-Path $env:TEMP "tesseract-setup.exe"
        Invoke-WebRequest -Uri $TESS_URL -OutFile $inst
        Start-Process -FilePath $inst -ArgumentList "/S" -Verb RunAs -Wait
    }
    if (-not (Test-Path "$TESS_DIR\tesseract.exe")) { Falla "No pude instalar Tesseract. Instalalo a mano (buscar 'Tesseract UB Mannheim') en la carpeta por defecto y volve a correr ARMAR_EXE.bat" }
}
Ok "Tesseract: $TESS_DIR"

# ---------------------------------------------------------------- 4. Armar el .exe
Paso "4/6 Armando el programa (PyInstaller)"
$ICONO = @()
if (Test-Path "$PSScriptRoot\icono.ico") { $ICONO = @("--icon", "$PSScriptRoot\icono.ico") }
& $vpy -m PyInstaller --noconfirm --clean --windowed --onedir --name ListadoSenales `
    --distpath dist --workpath build --specpath build --collect-all pymupdf `
    --collect-all pypdfium2 --collect-all pypdfium2_raw --collect-data pdfminer --hidden-import funcionales `
    $ICONO ListadoSenales.py
if ($LASTEXITCODE -ne 0 -or -not (Test-Path "$APP\ListadoSenales.exe")) { Falla "PyInstaller no pudo armar el .exe" }
Ok "ListadoSenales.exe armado"

# ---------------------------------------------------------------- 5. Tesseract + espanol + reglas adentro
Paso "5/6 Agregando Tesseract en espanol y reglas.xlsx"
if (Test-Path "$APP\tesseract") { Remove-Item -Recurse -Force "$APP\tesseract" }
Copy-Item -Recurse -Force $TESS_DIR "$APP\tesseract"
$spa = "$APP\tesseract\tessdata\spa.traineddata"
if (-not (Test-Path $spa)) {
    Write-Host "    Descargando idioma espanol..."
    Invoke-WebRequest -Uri $SPA_URL -OutFile $spa
}
$langs = & "$APP\tesseract\tesseract.exe" --list-langs 2>&1 | Out-String
if ($langs -notmatch "spa") { Falla "Tesseract no tiene el idioma espanol (spa)" }
& $vpy ListadoSenales.py --crear-reglas "$APP\reglas.xlsx"
if (-not (Test-Path "$APP\reglas.xlsx")) { Falla "No pude crear reglas.xlsx" }
Copy-Item -Force "LEEME_USUARIOS.txt" "$APP\LEEME.txt"

# prueba: el .exe arranca y responde
$prueba = Join-Path $env:TEMP "prueba_reglas_listado.xlsx"
if (Test-Path $prueba) { Remove-Item $prueba }
Start-Process -FilePath "$APP\ListadoSenales.exe" -ArgumentList "--crear-reglas", "`"$prueba`"" -Wait
if (-not (Test-Path $prueba)) { Falla "El .exe se armo pero no arranca bien" }
Ok "Prueba del .exe: OK"
$pocr = Join-Path $env:TEMP "prueba_ocr_listado.txt"
if (Test-Path $pocr) { Remove-Item $pocr }
Start-Process -FilePath "$APP\ListadoSenales.exe" -ArgumentList "--probar-ocr", "`"$pocr`"" -Wait
$rocr = if (Test-Path $pocr) { Get-Content -Raw -Encoding UTF8 $pocr } else { "el .exe no respondio" }
if ($rocr -notmatch "^OK") { Falla "El lector de texto (Tesseract) del .exe no funciona: $rocr" }
Ok "Prueba de lectura (OCR) del .exe: OK"

# ---------------------------------------------------------------- 6. Zip para repartir
Paso "6/6 Armando ListadoSenales.zip para repartir"
$zip = Join-Path $PSScriptRoot "ListadoSenales.zip"
if (Test-Path $zip) { Remove-Item $zip }
Compress-Archive -Path $APP -DestinationPath $zip -CompressionLevel Optimal
$mb = [math]::Round((Get-Item $zip).Length / 1MB)
Ok "ListadoSenales.zip ($mb MB)"

Write-Host ""
Write-Host "LISTO." -ForegroundColor Green
Write-Host "Para usarlo: descomprimir ListadoSenales.zip y abrir ListadoSenales\ListadoSenales.exe"
Write-Host "Para repartirlo: pasar ListadoSenales.zip (nadie tiene que instalar nada)."
Start-Process explorer.exe -ArgumentList "/select,`"$zip`""
Read-Host "Apreta Enter para cerrar"
