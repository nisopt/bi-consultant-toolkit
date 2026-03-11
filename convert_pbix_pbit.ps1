# =============================================================================
# Converter-PBIX-para-PBIT.ps1
# Converte em lote ficheiros .pbix para .pbit usando o Power BI Desktop
# Pressuposto: o ficheiro .pbit ainda nao existe
# =============================================================================
# USO:
#   .\Converter-PBIX-para-PBIT.ps1
#   .\Converter-PBIX-para-PBIT.ps1 -PastaOrigem "D:\Relatorios" -PastaDestino "D:\Templates"
#   .\Converter-PBIX-para-PBIT.ps1 -PastaOrigem "D:\Relatorios" -MesmaPasta
# =============================================================================

param(
    [string]$PastaOrigem  = "C:\PBITemplates\Datasets PCG (PBIX)",  # Pasta com os ficheiros .pbix
    [string]$PastaDestino = "C:\PBITemplates\Datasets PCG (PBIT)",  # Pasta onde guardar os .pbit
    [switch]$MesmaPasta,                                             # Guardar .pbit na mesma pasta do .pbix
    [string]$PBIExe       = ""                                       # Caminho manual para PBIDesktop.exe (opcional)
)

# ---------------------------------------------------------------------------
# Funções auxiliares
# ---------------------------------------------------------------------------

function Write-Header {
    Write-Host ""
    Write-Host "=============================================" -ForegroundColor Cyan
    Write-Host "   Conversor PBIX -> PBIT  (Batch)" -ForegroundColor Cyan
    Write-Host "=============================================" -ForegroundColor Cyan
    Write-Host ""
}

function Find-PowerBIDesktop {
    # 1) Microsoft Store - wildcard na versao
    $storeExe = Resolve-Path "C:\Program Files\WindowsApps\Microsoft.MicrosoftPowerBIDesktop_*\bin\PBIDesktop.exe" `
                    -ErrorAction SilentlyContinue | Select-Object -Last 1
    if ($storeExe -and (Test-Path $storeExe)) { return $storeExe.Path }

    # 2) Instalacao classica
    $caminhosDiretos = @(
        "${env:ProgramFiles}\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
        "${env:ProgramFiles(x86)}\Microsoft Power BI Desktop\bin\PBIDesktop.exe"
    )
    foreach ($c in $caminhosDiretos) {
        if (Test-Path $c) { return $c }
    }

    # 3) Registo do Windows
    $regKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\PBIDesktop.exe"
    if (Test-Path $regKey) {
        $val = (Get-ItemProperty $regKey).'(default)'
        if ($val -and (Test-Path $val)) { return $val }
    }

    # 4) Alias WindowsApps no perfil do utilizador
    $alias = "${env:LOCALAPPDATA}\Microsoft\WindowsApps\PBIDesktop.exe"
    if (Test-Path $alias) { return $alias }

    # 5) Via Get-AppxPackage
    try {
        $pkg = Get-AppxPackage -Name "Microsoft.MicrosoftPowerBIDesktop" -ErrorAction SilentlyContinue |
               Select-Object -First 1
        if ($pkg) {
            $exe = Join-Path $pkg.InstallLocation "bin\PBIDesktop.exe"
            if (Test-Path $exe) { return $exe }
            $exe2 = Join-Path $pkg.InstallLocation "PBIDesktop.exe"
            if (Test-Path $exe2) { return $exe2 }
        }
    } catch {}

    # 6) Pesquisa geral
    Write-Host "    Pesquisa geral no disco (pode demorar alguns segundos)..." -ForegroundColor Gray
    $exe = Get-ChildItem -Path "C:\Program Files", "C:\Program Files (x86)", $env:LOCALAPPDATA `
               -Filter "PBIDesktop.exe" -Recurse -ErrorAction SilentlyContinue |
           Select-Object -First 1
    if ($exe) { return $exe.FullName }

    return $null
}

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms

function Wait-PBIReady {
    param([int]$TimeoutSecs = 90)

    $elapsed = 0
    while ($elapsed -lt $TimeoutSecs) {
        Start-Sleep -Seconds 2
        $elapsed += 2

        $proc = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue |
                Where-Object { $_.MainWindowTitle -ne "" } |
                Select-Object -First 1

        if ($proc) { return $proc }
    }

    return $null
}

function Invoke-UiaElement {
    param([System.Windows.Automation.AutomationElement]$Element)

    try {
        $pattern = $Element.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern)
        $pattern.Invoke()
        return $true
    } catch {
        return $false
    }
}

function Dismiss-RiskPopup {
    param([System.Windows.Automation.AutomationElement]$PBIRoot = $null)

    $riskKeywords = @(
        "Potential security risk",
        "Potential Risk",
        "Potential risk",
        "Potencial security risk",
        "Risco Potencial",
        "Risco de seguranca"
    )

    $condOK = New-Object System.Windows.Automation.OrCondition(
        (New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::NameProperty, "OK")),
        (New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::NameProperty, "Ok"))
    )

    $searchRoots = @()
    if ($PBIRoot) { $searchRoots += $PBIRoot }

    $topWins = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
        [System.Windows.Automation.TreeScope]::Children,
        [System.Windows.Automation.Condition]::TrueCondition
    )
    foreach ($w in $topWins) { $searchRoots += $w }

    foreach ($root in $searchRoots) {
        try {
            $condText = New-Object System.Windows.Automation.OrCondition(
                (New-Object System.Windows.Automation.PropertyCondition(
                    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
                    [System.Windows.Automation.ControlType]::Text)),
                (New-Object System.Windows.Automation.PropertyCondition(
                    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
                    [System.Windows.Automation.ControlType]::TitleBar))
            )

            $textEls = $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $condText)
            $found = $false

            foreach ($el in $textEls) {
                $nm = $el.Current.Name
                foreach ($kw in $riskKeywords) {
                    if ($nm -match $kw) {
                        $found = $true
                        break
                    }
                }
                if ($found) { break }
            }

            if (-not $found) { continue }

            Write-Host "    [POPUP] 'Potential security risk' detetado. A clicar OK..." -ForegroundColor Yellow

            $btnOK = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $condOK)
            if ($btnOK) {
                Invoke-UiaElement -Element $btnOK | Out-Null
                Write-Host "    [POPUP] OK clicado." -ForegroundColor Green
            } else {
                Write-Host "    [POPUP] Botao OK nao encontrado, a ignorar." -ForegroundColor Yellow
            }

            Start-Sleep -Milliseconds 800
            return $true
        } catch {}
    }

    return $false
}

function Convert-PBIXtoPBIT {
    param(
        [string]$PBIXPath,
        [string]$PBITPath,
        [string]$PBIExe
    )

    $PastaDestinoLocal = Split-Path $PBITPath -Parent

    # Fechar instancias anteriores
    Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Seconds 3

    # Abrir ficheiro PBIX maximizado
    Write-Host "    A abrir: $(Split-Path $PBIXPath -Leaf)" -ForegroundColor Gray
    $null = Start-Process -FilePath $PBIExe -ArgumentList "`"$PBIXPath`"" -WindowStyle Maximized -PassThru

    # Aguardar janela principal
    Write-Host "    A aguardar carregamento do Power BI..." -ForegroundColor Gray
    $procInfo = Wait-PBIReady -TimeoutSecs 90
    if (-not $procInfo) {
        Write-Warning "    Timeout: Power BI Desktop nao respondeu."
        return $false
    }

    Write-Host "    Janela detetada. A aguardar estabilizacao do modelo (20s)..." -ForegroundColor Gray
    Start-Sleep -Seconds 20

    # Obter elemento raiz
    $procInfo = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue |
                Where-Object { $_.MainWindowTitle -ne "" } |
                Select-Object -First 1

    if (-not $procInfo) {
        Write-Warning "    Nao foi possivel voltar a localizar a janela principal do Power BI."
        Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Stop-Process -Force
        return $false
    }

    $hwnd = $procInfo.MainWindowHandle
    $rootElement = [System.Windows.Automation.AutomationElement]::FromHandle($hwnd)

    if (-not $rootElement) {
        Write-Warning "    Nao foi possivel obter o elemento UI da janela."
        Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Stop-Process -Force
        return $false
    }

    # Fechar popups de risco
    Write-Host "    A verificar popups de risco/seguranca..." -ForegroundColor Gray
    for ($r = 0; $r -lt 5; $r++) {
        $found = Dismiss-RiskPopup -PBIRoot $rootElement
        if (-not $found) { break }
        Start-Sleep -Milliseconds 500
    }

    # Verificar popup de login
    Write-Host "    A verificar popup de login..." -ForegroundColor Gray
    $loginKeywords = @(
        "Sign in",
        "Login",
        "Microsoft account",
        "Work or school",
        "Enter password",
        "Stay signed in",
        "Authentication",
        "Credentials"
    )
    $loginDetected = $false

    $allWins = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
        [System.Windows.Automation.TreeScope]::Children,
        [System.Windows.Automation.Condition]::TrueCondition
    )

    foreach ($w in $allWins) {
        try {
            $wName = $w.Current.Name
            foreach ($kw in $loginKeywords) {
                if ($wName -match $kw) {
                    $loginDetected = $true
                    Write-Host "    [LOGIN] Popup detetado: '$wName'" -ForegroundColor Yellow
                    break
                }
            }
            if ($loginDetected) { break }
        } catch {}
    }

    if (-not $loginDetected) {
        $procRecheck = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue |
                       Where-Object { $_.MainWindowTitle -ne "" } |
                       Select-Object -First 1
        if ($procRecheck -and $procRecheck.MainWindowTitle -match "Sign in|Login|Microsoft") {
            $loginDetected = $true
            Write-Host "    [LOGIN] Titulo da janela indica login: '$($procRecheck.MainWindowTitle)'" -ForegroundColor Yellow
        }
    }

    if ($loginDetected) {
        Write-Host ""
        Write-Host "    *** LOGIN NECESSARIO — tens 30 segundos para te credenciares ***" -ForegroundColor Yellow
        Write-Host ""

        for ($s = 30; $s -gt 0; $s--) {
            Write-Host "`r    A aguardar login... $s segundos restantes   " -NoNewline -ForegroundColor Yellow
            Start-Sleep -Seconds 1

            $stillOpen = $false
            $winsNow = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
                [System.Windows.Automation.TreeScope]::Children,
                [System.Windows.Automation.Condition]::TrueCondition
            )

            foreach ($w in $winsNow) {
                try {
                    $wName = $w.Current.Name
                    foreach ($kw in $loginKeywords) {
                        if ($wName -match $kw) {
                            $stillOpen = $true
                            break
                        }
                    }
                    if ($stillOpen) { break }
                } catch {}
            }

            if (-not $stillOpen) {
                Write-Host "`r    Login concluido!                              " -ForegroundColor Green
                Start-Sleep -Seconds 3
                break
            }
        }

        if ($s -le 0) {
            Write-Warning "    Timeout de login atingido. A continuar mesmo assim..."
        }
    } else {
        Write-Host "    Sem popup de login detetado." -ForegroundColor Gray
    }

    # F12 -> Save As
    Write-Host "    A abrir Save As via F12..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("{F12}")
    Start-Sleep -Seconds 2
    Dismiss-RiskPopup -PBIRoot $rootElement | Out-Null

    # TAB TAB ENTER -> More options
    Write-Host "    More options..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("{TAB}{TAB}{ENTER}")
    Start-Sleep -Seconds 2

    # TAB x6 ENTER -> Browse this device
    Write-Host "    Browse this device..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("{TAB}{TAB}{TAB}{TAB}{TAB}{TAB}{ENTER}")
    Start-Sleep -Seconds 2

    # Navegar para a pasta destino
    Write-Host "    A navegar para '$PastaDestinoLocal'..." -ForegroundColor Gray
    [System.Windows.Forms.Clipboard]::SetText($PastaDestinoLocal)
    [System.Windows.Forms.SendKeys]::SendWait("{F4}")
    Start-Sleep -Milliseconds 500
    [System.Windows.Forms.SendKeys]::SendWait("^a")
    Start-Sleep -Milliseconds 200
    [System.Windows.Forms.SendKeys]::SendWait("^v")
    Start-Sleep -Milliseconds 200
    [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
    Start-Sleep -Milliseconds 500

    # Alt+T -> Down -> Down -> Enter  (selecionar tipo *.pbit)
    Write-Host "    A selecionar tipo *.pbit..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("%t")
    Start-Sleep -Milliseconds 500
    [System.Windows.Forms.SendKeys]::SendWait("{DOWN}{DOWN}{ENTER}")
    Start-Sleep -Milliseconds 700

    # Enter para confirmar Save As
    Write-Host "    A confirmar Save As..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
    Start-Sleep -Seconds 2

    # Popup "Export a template" -> Ok  (Tab + Enter)
    Write-Host "    A confirmar 'Export a template'..." -ForegroundColor Gray
    [System.Windows.Forms.SendKeys]::SendWait("{TAB}")
    Start-Sleep -Milliseconds 400
    [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
    Start-Sleep -Seconds 5

    Write-Host "    PBIT criado? $(Test-Path $PBITPath)" -ForegroundColor Gray

    # Fechar Power BI
    $procInfo = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue |
                Where-Object { $_.MainWindowTitle -ne "" } |
                Select-Object -First 1
    if ($procInfo) {
        $procInfo.CloseMainWindow() | Out-Null
        Start-Sleep -Seconds 3
        [System.Windows.Forms.SendKeys]::SendWait("n")
        Start-Sleep -Seconds 2
    }

    Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Seconds 1

    return (Test-Path $PBITPath)
}

# ---------------------------------------------------------------------------
# Início
# ---------------------------------------------------------------------------

Write-Header

# Pasta de origem
if (-not $PastaOrigem) {
    $PastaOrigem = Read-Host "  Pasta com os ficheiros PBIX (ex: C:\Relatorios)"
}
$PastaOrigem = $PastaOrigem.Trim('"').Trim("'")

if (-not (Test-Path $PastaOrigem)) {
    Write-Error "Pasta de origem não encontrada: $PastaOrigem"
    exit 1
}

# Pasta de destino
if ($MesmaPasta) {
    $PastaDestino = $PastaOrigem
} elseif (-not $PastaDestino) {
    $resposta = Read-Host "  Guardar os PBIT na mesma pasta? (S/N)"
    if ($resposta -match "^[Ss]") {
        $PastaDestino = $PastaOrigem
    } else {
        $PastaDestino = Read-Host "  Pasta de destino para os ficheiros PBIT"
        $PastaDestino = $PastaDestino.Trim('"').Trim("'")
    }
}

if (-not (Test-Path $PastaDestino)) {
    New-Item -ItemType Directory -Path $PastaDestino -Force | Out-Null
    Write-Host "  Pasta de destino criada: $PastaDestino" -ForegroundColor Gray
}

# Localizar Power BI Desktop
if ($PBIExe -and (Test-Path $PBIExe)) {
    Write-Host "  Power BI Desktop (manual): $PBIExe" -ForegroundColor Green
} else {
    Write-Host "  A localizar o Power BI Desktop automaticamente..." -ForegroundColor Gray
    $PBIExe = Find-PowerBIDesktop
}

if (-not $PBIExe) {
    Write-Error @"
Power BI Desktop não encontrado!
Instale-o em: https://powerbi.microsoft.com/pt-pt/desktop/
Ou especifique o caminho manualmente editando a função Find-PowerBIDesktop neste script.
"@
    exit 1
}

Write-Host "  Power BI Desktop: $PBIExe" -ForegroundColor Green

# Listar ficheiros PBIX
$ficheiros = Get-ChildItem -Path $PastaOrigem -Filter "*.pbix" -File
if ($ficheiros.Count -eq 0) {
    Write-Warning "Nenhum ficheiro .pbix encontrado em: $PastaOrigem"
    exit 0
}

Write-Host ""
Write-Host "  $($ficheiros.Count) ficheiro(s) encontrado(s):" -ForegroundColor Cyan
$ficheiros | ForEach-Object { Write-Host "    - $($_.Name)" -ForegroundColor White }
Write-Host ""

# Confirmar antes de iniciar
$confirmar = Read-Host "  Iniciar conversão? (S/N)"
if ($confirmar -notmatch "^[Ss]") {
    Write-Host "  Cancelado." -ForegroundColor Yellow
    exit 0
}

# Processar cada ficheiro
$sucesso = 0
$falhou  = 0
$log     = @()

Write-Host ""
foreach ($f in $ficheiros) {
    $nomePbit    = [System.IO.Path]::ChangeExtension($f.Name, ".pbit")
    $destinoPath = Join-Path $PastaDestino $nomePbit

    Write-Host "  [$($sucesso + $falhou + 1)/$($ficheiros.Count)] $($f.Name)" -ForegroundColor Yellow
    Write-Host "    -> $destinoPath" -ForegroundColor Gray

    $ok = Convert-PBIXtoPBIT -PBIXPath $f.FullName -PBITPath $destinoPath -PBIExe $PBIExe

    if ($ok) {
        Write-Host "    [OK]" -ForegroundColor Green
        $sucesso++
        $log += [PSCustomObject]@{
            Ficheiro = $f.Name
            Estado   = "OK"
            Destino  = $destinoPath
        }
    } else {
        Write-Host "    [FALHOU] — verifique manualmente." -ForegroundColor Red
        $falhou++
        $log += [PSCustomObject]@{
            Ficheiro = $f.Name
            Estado   = "FALHOU"
            Destino  = ""
        }
    }

    Write-Host ""
}

# Resumo
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  Concluído!  Sucesso: $sucesso  |  Falhou: $falhou" -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan

# Guardar log CSV
$logPath = Join-Path $PastaDestino "conversao_log.csv"
$log | Export-Csv -Path $logPath -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "  Log guardado em: $logPath" -ForegroundColor Gray
Write-Host ""