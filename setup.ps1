#Requires -Version 5.1
$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Root = $PSScriptRoot
$PyDir = Join-Path $Root "py"
$OcrDir = Join-Path $Root "ocr"
$TessDataDir = Join-Path $OcrDir "tessdata"
$LlmDir = Join-Path $Root "llm"
$ModelsDir = Join-Path $LlmDir "models"
$TmpDir = Join-Path $Root "tmp"

foreach ($d in @($PyDir, $OcrDir, $TessDataDir, $LlmDir, $ModelsDir, $TmpDir)) {
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

$env:TEMP = $TmpDir
$env:TMP = $TmpDir
$env:PYTHONNOUSERSITE = "1"

$Headers = @{ "User-Agent" = "QA-Portable-Setup/1.0" }

function Download-File {
    param([string]$Url, [string]$OutFile)
    Write-Host "  -> Скачиваю: $Url" -ForegroundColor Gray
    if (Get-Command curl.exe -ErrorAction SilentlyContinue) {
        & curl.exe -L --fail --retry 3 --progress-bar -o $OutFile $Url
        if ($LASTEXITCODE -ne 0) { throw "curl.exe failed with exit code $LASTEXITCODE" }
    } else {
        Invoke-WebRequest -Uri $Url -OutFile $OutFile -Headers $Headers -UseBasicParsing
    }
}

Write-Host "==============================================" -ForegroundColor Cyan
Write-Host " Автонастройка переносной сборки QA ($Root)" -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan

# --- STEP 1: WinPython dot (64-bit) ---
Write-Host "`n[1/6] Проверка портативного WinPython (с tkinter)..." -ForegroundColor Yellow
if (-not (Test-Path (Join-Path $PyDir "python.exe"))) {
    try {
        $rel = Invoke-RestMethod -Uri "https://api.github.com/repos/winpython/winpython/releases/latest" -Headers $Headers
        $asset = $rel.assets | Where-Object { $_.name -match "Winpython64.*dot\.zip$" } | Select-Object -First 1
        if (-not $asset) {
            $asset = $rel.assets | Where-Object { $_.name -match "Winpython64.*dot\.exe$" } | Select-Object -First 1
        }
        if (-not $asset) { throw "Не найден архив Winpython64 dot в последнем релизе." }

        $dlPath = Join-Path $TmpDir $asset.name
        Download-File -Url $asset.browser_download_url -OutFile $dlPath

        $extractTmp = Join-Path $TmpDir "winpy_extract"
        if (Test-Path $extractTmp) { Remove-Item $extractTmp -Recurse -Force }
        New-Item -ItemType Directory -Path $extractTmp -Force | Out-Null

        if ($asset.name.EndsWith(".zip")) {
            Write-Host "  -> Распаковываю WinPython..." -ForegroundColor Gray
            Expand-Archive -Path $dlPath -DestinationPath $extractTmp -Force
        } else {
            Write-Host "  -> Распаковываю самораспаковывающийся архив WinPython..." -ForegroundColor Gray
            & $dlPath -o"$extractTmp" -y | Out-Null
            Start-Sleep -Seconds 3
        }

        $pyExeFound = Get-ChildItem -Path $extractTmp -Filter "python.exe" -Recurse | Where-Object { $_.DirectoryName -match "python-" } | Select-Object -First 1
        if (-not $pyExeFound) {
            $pyExeFound = Get-ChildItem -Path $extractTmp -Filter "python.exe" -Recurse | Select-Object -First 1
        }
        if (-not $pyExeFound) { throw "Не удалось найти python.exe после распаковки WinPython." }

        Write-Host "  -> Копирую файлы Python в $PyDir..." -ForegroundColor Gray
        Copy-Item -Path (Join-Path $pyExeFound.DirectoryName "*") -Destination $PyDir -Recurse -Force
        Remove-Item $extractTmp -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item $dlPath -Force -ErrorAction SilentlyContinue
        Write-Host "  [OK] WinPython установлен." -ForegroundColor Green
    } catch {
        Write-Host "  [!] Не удалось скачать WinPython автоматически: $_" -ForegroundColor Red
        Write-Host "      Скачай вручную Winpython64 dot с https://github.com/winpython/winpython/releases" -ForegroundColor Red
        Write-Host "      и скопируй содержимое папки python-3.x.x.amd64 внутрь $PyDir" -ForegroundColor Red
    }
} else {
    Write-Host "  [OK] python.exe уже на месте." -ForegroundColor Green
}

# --- STEP 2: Python packages ---
Write-Host "`n[2/6] Установка Python-библиотек (без PyTorch)..." -ForegroundColor Yellow
$PyExe = Join-Path $PyDir "python.exe"
if (Test-Path $PyExe) {
    & $PyExe -m pip install --upgrade pip --no-warn-script-location
    & $PyExe -m pip install rapidfuzz pillow pytesseract pymupdf rank-bm25 python-docx --no-warn-script-location
    Write-Host "  [OK] Библиотеки установлены." -ForegroundColor Green
} else {
    Write-Host "  [!] Пропуск установки пакетов (нет python.exe)." -ForegroundColor Red
}

# --- STEP 3: llama.cpp CPU (Windows x64) ---
Write-Host "`n[3/6] Проверка llama-server.exe (CPU Windows x64)..." -ForegroundColor Yellow
if (-not (Test-Path (Join-Path $LlmDir "llama-server.exe"))) {
    try {
        $rel = Invoke-RestMethod -Uri "https://api.github.com/repos/ggml-org/llama.cpp/releases/latest" -Headers $Headers
        $asset = $rel.assets | Where-Object { $_.name -match "bin-win-cpu-x64\.zip$" } | Select-Object -First 1
        if (-not $asset) { throw "Не найден архив bin-win-cpu-x64.zip." }

        $dlPath = Join-Path $TmpDir $asset.name
        Download-File -Url $asset.browser_download_url -OutFile $dlPath

        $extractTmp = Join-Path $TmpDir "llama_extract"
        if (Test-Path $extractTmp) { Remove-Item $extractTmp -Recurse -Force }
        Expand-Archive -Path $dlPath -DestinationPath $extractTmp -Force

        $serverFound = Get-ChildItem -Path $extractTmp -Filter "llama-server.exe" -Recurse | Select-Object -First 1
        if (-not $serverFound) { throw "Не найден llama-server.exe внутри архива." }
        Copy-Item -Path (Join-Path $serverFound.DirectoryName "*.dll") -Destination $LlmDir -Force -ErrorAction SilentlyContinue
        Copy-Item -Path $serverFound.FullName -Destination $LlmDir -Force
        Remove-Item $extractTmp -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item $dlPath -Force -ErrorAction SilentlyContinue
        Write-Host "  [OK] llama-server.exe и DLL установлены." -ForegroundColor Green
    } catch {
        Write-Host "  [!] Не удалось скачать llama.cpp автоматически: $_" -ForegroundColor Red
        Write-Host "      Скачай llama-*-bin-win-cpu-x64.zip с https://github.com/ggml-org/llama.cpp/releases" -ForegroundColor Red
        Write-Host "      и распакуй llama-server.exe + все *.dll в $LlmDir" -ForegroundColor Red
    }
} else {
    Write-Host "  [OK] llama-server.exe уже на месте." -ForegroundColor Green
}

# --- STEP 4: VC++ Redistributable DLLs ---
Write-Host "`n[4/6] Копирование системных VC++ DLL из System32..." -ForegroundColor Yellow
$Sys32 = Join-Path $env:WINDIR "System32"
foreach ($dll in @("vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll")) {
    $src = Join-Path $Sys32 $dll
    if (Test-Path $src) {
        Copy-Item $src (Join-Path $PyDir $dll) -Force
        Copy-Item $src (Join-Path $LlmDir $dll) -Force
        Write-Host "  [OK] Скопирован $dll" -ForegroundColor Green
    } else {
        Write-Host "  [!] Не найден в System32: $dll (установи VC++ Redistributable x64)" -ForegroundColor Red
    }
}

# --- STEP 5: Tesseract OCR + tessdata_best ---
Write-Host "`n[5/6] Проверка Tesseract OCR и языковых пакетов (rus+eng)..." -ForegroundColor Yellow
function Find-SystemTesseractDir {
    $candidates = @(
        (Join-Path $env:ProgramFiles "Tesseract-OCR"),
        (Join-Path $env:LOCALAPPDATA "Programs\Tesseract-OCR")
    )
    if (${env:ProgramFiles(x86)}) {
        $candidates += (Join-Path ${env:ProgramFiles(x86)} "Tesseract-OCR")
    }
    $cmd = Get-Command tesseract.exe -ErrorAction SilentlyContinue
    if ($cmd) {
        $candidates = @((Split-Path -Parent $cmd.Source)) + $candidates
    }
    foreach ($dir in $candidates) {
        if ($dir -and (Test-Path (Join-Path $dir "tesseract.exe"))) {
            return $dir
        }
    }
    return $null
}

if (-not (Test-Path (Join-Path $OcrDir "tesseract.exe"))) {
    $existingTess = Find-SystemTesseractDir
    if (-not $existingTess -and (Get-Command winget -ErrorAction SilentlyContinue)) {
        Write-Host "  -> Устанавливаю Tesseract OCR через winget..." -ForegroundColor Gray
        try {
            & winget install --id UB-Mannheim.TesseractOCR -e --accept-package-agreements --accept-source-agreements --silent
            $existingTess = Find-SystemTesseractDir
        } catch {
            Write-Host "  [!] Автоустановка через winget не удалась: $_" -ForegroundColor DarkYellow
        }
    }

    if ($existingTess) {
        Write-Host "  -> Копирую Tesseract из $existingTess в $OcrDir..." -ForegroundColor Gray
        Copy-Item -Path (Join-Path $existingTess "*") -Destination $OcrDir -Recurse -Force
        Write-Host "  [OK] Tesseract скопирован." -ForegroundColor Green
    } else {
        Write-Host "  [!] tesseract.exe пока нет в $OcrDir." -ForegroundColor DarkYellow
        Write-Host "      Установи 64-bit Tesseract (https://github.com/UB-Mannheim/tesseract/wiki)," -ForegroundColor DarkYellow
        Write-Host "      затем скопируй содержимое папки Tesseract-OCR в $OcrDir" -ForegroundColor DarkYellow
    }
} else {
    Write-Host "  [OK] tesseract.exe уже на месте." -ForegroundColor Green
}

foreach ($lang in @("rus", "eng")) {
    $tdFile = Join-Path $TessDataDir "$lang.traineddata"
    if (-not (Test-Path $tdFile)) {
        try {
            $url = "https://github.com/tesseract-ocr/tessdata_best/raw/main/$lang.traineddata"
            Download-File -Url $url -OutFile $tdFile
            Write-Host "  [OK] Загружен tessdata_best: $lang.traineddata" -ForegroundColor Green
        } catch {
            Write-Host "  [!] Не удалось скачать $lang.traineddata: $_" -ForegroundColor Red
        }
    } else {
        Write-Host "  [OK] $lang.traineddata уже на месте." -ForegroundColor Green
    }
}

# --- STEP 6: Local LLM models (Qwen3-4B + Qwen3-1.7B) ---
Write-Host "`n[6/6] Проверка локальных моделей (Qwen3-4B ~2.5 ГБ и Qwen3-1.7B ~1.1 ГБ)..." -ForegroundColor Yellow
$ModelsToFetch = @(
    @{
        Name    = "Qwen3-4B-Q4_K_M.gguf"
        Url     = "https://huggingface.co/Qwen/Qwen3-4B-GGUF/resolve/main/Qwen3-4B-Q4_K_M.gguf"
        MinSize = 2000000000
    },
    @{
        Name    = "Qwen3-1.7B-Q4_K_M.gguf"
        Url     = "https://huggingface.co/unsloth/Qwen3-1.7B-GGUF/resolve/main/Qwen3-1.7B-Q4_K_M.gguf"
        MinSize = 1000000000
    }
)

foreach ($m in $ModelsToFetch) {
    $targetPath = Join-Path $ModelsDir $m.Name
    $alreadyOk = (Test-Path $targetPath) -and ((Get-Item $targetPath).Length -ge $m.MinSize)
    if ($alreadyOk) {
        Write-Host "  [OK] Модель $($m.Name) уже на месте." -ForegroundColor Green
        continue
    }
    try {
        Write-Host "  -> Скачиваю модель $($m.Name)..." -ForegroundColor Gray
        Download-File -Url $m.Url -OutFile $targetPath
        $sz = (Get-Item $targetPath).Length
        if ($sz -lt $m.MinSize) {
            throw "Скачанный файл слишком мал ($sz байт)."
        }
        Write-Host "  [OK] Модель $($m.Name) скачана ($([math]::Round($sz / 1GB, 2)) ГиБ)." -ForegroundColor Green
    } catch {
        Write-Host "  [!] Не удалось скачать $($m.Name) автоматически: $_" -ForegroundColor Red
        Write-Host "      Можешь скачать файл вручную с $($m.Url) и положить в $ModelsDir" -ForegroundColor Red
    }
}

# --- Final Self-Test ---
Write-Host "`n[ТЕСТ] Проверка синтаксиса, библиотек и конфигурации..." -ForegroundColor Cyan
if (Test-Path $PyExe) {
    $pyFiles = (Get-ChildItem -Path (Join-Path $Root "app\*.py")).FullName
    & $PyExe -m py_compile $pyFiles
    $checkScript = @"
import json, pathlib, tkinter
import rapidfuzz, PIL, pytesseract, fitz, rank_bm25, docx
root = pathlib.Path(r'$Root')
cfg = json.loads((root / 'app' / 'config.json').read_text(encoding='utf-8'))
qa = json.loads((root / 'data' / 'qa.json').read_text(encoding='utf-8'))
print(f'  [OK] Все библиотеки загружены, config.json валиден, вопросов в qa.json: {len(qa)}')
"@
    $checkScript | & $PyExe -
}

Write-Host "`nГотово! Для запуска с консолью нажми run.bat, для скрытого фонового режима — run_silent.bat." -ForegroundColor Cyan
