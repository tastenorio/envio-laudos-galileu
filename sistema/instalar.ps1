# Prepara o ambiente do "Envio de laudos ao Galileu" (roda sozinho na primeira vez).
# - baixa um Python portátil (pacote oficial "python" do NuGet, sem instalador e sem
#   precisar de administrador) para %LOCALAPPDATA%\galileu-automacao\python
# - instala as bibliotecas playwright e pymupdf
# - usa o Microsoft Edge já instalado no Windows (nada de navegador extra)
param([switch]$Forcar)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$VersaoPython = '3.12.10'
$Bibliotecas = @('playwright>=1.49,<2', 'pymupdf>=1.24,<2', 'google-genai>=1.0,<3')

$base = Join-Path $env:LOCALAPPDATA 'galileu-automacao'
$destino = Join-Path $base 'python'
$py = Join-Path $destino 'python.exe'
$marca = Join-Path $destino '.pronto-v2'

function Etapa($texto) { Write-Host ""; Write-Host ">> $texto" -ForegroundColor Cyan }

function Baixar($url, $arquivo) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    try {
        $wc = New-Object Net.WebClient
        $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy()
        $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials
        $wc.DownloadFile($url, $arquivo)
    } catch {
        Write-Host "   primeira tentativa falhou ($($_.Exception.Message)); tentando com curl..."
        & curl.exe -L --fail -s -S -o $arquivo $url
        if ($LASTEXITCODE -ne 0) { throw "Não foi possível baixar $url" }
    }
}

try {
    Write-Host "=============================================================="
    Write-Host " Preparando o ambiente (só na primeira vez; leva de 2 a 5 min)"
    Write-Host "=============================================================="

    if ($Forcar -and (Test-Path $destino)) {
        Etapa "Removendo a instalação anterior"
        Remove-Item $destino -Recurse -Force
    }

    Etapa "Verificando o Microsoft Edge"
    $edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
              "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ }
    if ($edge) { Write-Host "   OK" } else { Write-Host "   ATENÇÃO: Edge não encontrado. O programa precisa dele para abrir o Galileu." -ForegroundColor Yellow }

    if (-not (Test-Path $py)) {
        Etapa "Baixando o Python $VersaoPython (cerca de 14 MB)"
        $tmp = Join-Path $env:TEMP ("galileu-py-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Force $tmp | Out-Null
        $zip = Join-Path $tmp 'python.zip'
        Baixar "https://www.nuget.org/api/v2/package/python/$VersaoPython" $zip

        Etapa "Descompactando"
        Expand-Archive $zip (Join-Path $tmp 'x') -Force
        New-Item -ItemType Directory -Force $base | Out-Null
        Move-Item (Join-Path $tmp 'x\tools') $destino
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    & $py --version
    if ($LASTEXITCODE -ne 0) { throw "O Python baixado não executou." }

    Etapa "Instalando as bibliotecas (playwright, pymupdf e google-genai; cerca de 80 MB)"
    & $py -m pip install --disable-pip-version-check --no-warn-script-location --upgrade @Bibliotecas
    if ($LASTEXITCODE -ne 0) { throw "Falha ao instalar as bibliotecas (verifique a internet/proxy)." }

    Etapa "Testando"
    & $py -c "import pymupdf; from playwright.sync_api import sync_playwright; from google import genai; print('   OK')"
    if ($LASTEXITCODE -ne 0) { throw "As bibliotecas não carregaram." }

    Set-Content -Path $marca -Value (Get-Date -Format s) -Encoding ascii
    Write-Host ""
    Write-Host "Ambiente pronto." -ForegroundColor Green
    exit 0
} catch {
    Write-Host ""
    Write-Host "ERRO: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Verifique a conexão com a internet e tente de novo. Se a rede usa proxy,"
    Write-Host "tente em outra rede ou peça ajuda à TI (o download vem de nuget.org e pypi.org)."
    exit 1
}
