# Instala o Ollama (programa gratuito que roda modelos de IA no próprio computador)
# e baixa o modelo Llama usado na revisão do material. Não precisa ser administrador.
param([string]$Modelo = "llava-llama3")

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.Encoding]::UTF8

function Achar-Ollama {
    $c = Get-Command ollama -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    $p = Join-Path $env:LOCALAPPDATA "Programs\Ollama\ollama.exe"
    if (Test-Path $p) { return $p }
    return $null
}

function Falhar($msg) {
    Write-Host ""
    Write-Host "ERRO: $msg" -ForegroundColor Red
    Write-Host "Nada foi alterado no envio de laudos; só a revisão do material fica desligada."
    exit 1
}

Write-Host ""
Write-Host "=== Instalação do Llama (revisão do material, roda no próprio computador) ===" -ForegroundColor Cyan
Write-Host "Vai baixar cerca de 7 GB (o Ollama, o modelo $Modelo e o OCR em português). Pode demorar."

$livre = (Get-PSDrive -Name ($env:LOCALAPPDATA.Substring(0,1))).Free / 1GB
if ($livre -lt 9) {
    Falhar ("espaço livre insuficiente no disco: {0:N1} GB (precisa de pelo menos 9 GB)." -f $livre)
}
$ram = (Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB
if ($ram -lt 15) {
    Write-Host ("ATENÇÃO: o computador tem {0:N0} GB de memória; recomendado 16 GB. Feche outros programas durante a revisão." -f $ram) -ForegroundColor Yellow
}

# 1. Ollama
$exe = Achar-Ollama
$noAr = $false
try { Invoke-RestMethod "http://127.0.0.1:11434/api/version" -TimeoutSec 3 | Out-Null; $noAr = $true } catch {}
if (-not $exe -and -not $noAr) {
    Write-Host "`n[1/3] Instalando o Ollama..."
    $ok = $false
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        winget install --id Ollama.Ollama -e --silent --accept-package-agreements --accept-source-agreements --disable-interactivity
        $ok = [bool](Achar-Ollama)
    }
    if (-not $ok) {
        $setup = Join-Path $env:TEMP "OllamaSetup.exe"
        Write-Host "Baixando o instalador de https://ollama.com ..."
        try {
            $wc = New-Object Net.WebClient
            $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy()
            $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials
            $wc.DownloadFile("https://ollama.com/download/OllamaSetup.exe", $setup)
        } catch {
            & curl.exe -L --fail -o $setup "https://ollama.com/download/OllamaSetup.exe"
            if ($LASTEXITCODE -ne 0) { Falhar "não consegui baixar o Ollama (verifique a internet/proxy)." }
        }
        Start-Process -FilePath $setup -ArgumentList "/VERYSILENT", "/NORESTART", "/SUPPRESSMSGBOXES" -Wait
        Remove-Item $setup -ErrorAction SilentlyContinue
    }
    $exe = Achar-Ollama
    if (-not $exe) { Falhar "o Ollama não foi instalado." }
} else {
    Write-Host "`n[1/3] Ollama já instalado: $exe"
}

# 2. serviço no ar + modelo
try { Invoke-RestMethod "http://127.0.0.1:11434/api/version" -TimeoutSec 3 | Out-Null }
catch {
    if (-not $exe) { Falhar "o Ollama não está respondendo. Reinicie o computador e tente de novo." }
    Start-Process -FilePath $exe -ArgumentList "serve" -WindowStyle Hidden
    Start-Sleep -Seconds 5
}
Write-Host "`n[2/3] Baixando o modelo $Modelo (cerca de 5,5 GB)..."
if ($exe) {
    & $exe pull $Modelo
    if ($LASTEXITCODE -ne 0) { Falhar "não consegui baixar o modelo $Modelo." }
} else {
    try { Invoke-RestMethod "http://127.0.0.1:11434/api/pull" -Method Post -ContentType "application/json" -TimeoutSec 7200 -Body (@{model=$Modelo; stream=$false} | ConvertTo-Json) | Out-Null }
    catch { Falhar "não consegui baixar o modelo $Modelo." }
}

# 3. OCR em português (lê requisições escaneadas; o motor de OCR já vem no PyMuPDF)
$tess = Join-Path $env:LOCALAPPDATA "galileu-automacao\tessdata"
$por = Join-Path $tess "por.traineddata"
if (-not (Test-Path $por) -or (Get-Item $por).Length -lt 1000000) {
    Write-Host "`n[3/3] Baixando o OCR em português (2 MB)..."
    New-Item -ItemType Directory -Force $tess | Out-Null
    $url = "https://github.com/tesseract-ocr/tessdata_fast/raw/main/por.traineddata"
    try {
        $wc = New-Object Net.WebClient
        $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy()
        $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials
        $wc.DownloadFile($url, $por)
    } catch {
        & curl.exe -L --fail -o $por $url
        if ($LASTEXITCODE -ne 0) { Falhar "não consegui baixar o OCR em português." }
    }
} else {
    Write-Host "`n[3/3] OCR em português já instalado."
}

Write-Host "`nPronto: revisão do material com o $Modelo instalada." -ForegroundColor Green
exit 0
