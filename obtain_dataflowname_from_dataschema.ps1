param(
    [string]$FolderPath = "C:\PBITemplates\DataSchemas",
    [string]$OutputFile = ""
)

$ErrorActionPreference = "Stop"

if ([string]::IsNullOrWhiteSpace($OutputFile)) {
    $OutputFile = Join-Path $FolderPath "Dataflows_Ocorrencias.xlsx"
}

$CsvOutputFile = [System.IO.Path]::ChangeExtension($OutputFile, "csv")
$LogFile = Join-Path $FolderPath "Dataflows_Ocorrencias.log"

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$timestamp] [$Level] $Message"

    Write-Host $line
    Add-Content -Path $LogFile -Value $line
}

function Read-FileContent {
    param(
        [string]$Path
    )

    $bytes = [System.IO.File]::ReadAllBytes($Path)

    # UTF-16 LE BOM
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes)
    }

    # UTF-8 BOM
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes)
    }

    # Heurística simples para Unicode
    $sampleSize = [Math]::Min($bytes.Length, 2000)
    $nullCount = 0

    for ($i = 0; $i -lt $sampleSize; $i++) {
        if ($bytes[$i] -eq 0x00) {
            $nullCount++
        }
    }

    if ($sampleSize -gt 0 -and ($nullCount / $sampleSize) -gt 0.15) {
        return [System.Text.Encoding]::Unicode.GetString($bytes)
    }

    return [System.Text.Encoding]::UTF8.GetString($bytes)
}

# Limpar log anterior
if (Test-Path $LogFile) {
    Remove-Item $LogFile -Force
}

Write-Log "Início do processamento"
Write-Log "Pasta origem: $FolderPath"
Write-Log "Ficheiro Excel: $OutputFile"
Write-Log "Ficheiro CSV: $CsvOutputFile"

if (!(Test-Path $FolderPath)) {
    Write-Log "A pasta não existe: $FolderPath" "ERROR"
    throw "A pasta não existe: $FolderPath"
}

# Verificar módulo ImportExcel
$importExcelAvailable = $false
try {
    if (Get-Module -ListAvailable -Name ImportExcel) {
        Import-Module ImportExcel -ErrorAction Stop
        $importExcelAvailable = $true
        Write-Log "Módulo ImportExcel carregado com sucesso"
    }
    else {
        Write-Log "Módulo ImportExcel não encontrado. A tentar instalar..."
        Install-Module ImportExcel -Scope CurrentUser -Force -ErrorAction Stop
        Import-Module ImportExcel -ErrorAction Stop
        $importExcelAvailable = $true
        Write-Log "Módulo ImportExcel instalado com sucesso"
    }
}
catch {
    Write-Log "Não foi possível usar ImportExcel. Será gerado apenas CSV. Erro: $($_.Exception.Message)" "WARN"
}

# Procurar ficheiros em subfolders
$files = Get-ChildItem -Path $FolderPath -File -Recurse | Where-Object { $_.Name -like "DataModelSchema*" }

Write-Log "Ficheiros encontrados: $($files.Count)"

if ($files.Count -eq 0) {
    Write-Log "Não foram encontrados ficheiros DataModelSchema*" "ERROR"
    throw "Não foram encontrados ficheiros DataModelSchema*"
}

$results = foreach ($file in $files) {
    try {
        Write-Log "A processar: $($file.FullName)"

        $content = Read-FileContent -Path $file.FullName

        if ([string]::IsNullOrWhiteSpace($content)) {
            Write-Log "Conteúdo vazio: $($file.FullName)" "WARN"
            continue
        }

        $dataset = $file.BaseName -replace '^DataModelSchema[_\-\s]*', ''
        $dataset = $dataset.Trim()

        if ([string]::IsNullOrWhiteSpace($dataset)) {
            $dataset = $file.BaseName
        }

        # Procura apenas o padrão pedido: dataflowName =
        $matches = [regex]::Matches(
            $content,
            'dataflowName\s*=\s*\\"([^\\"]+)\\"',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )

        Write-Log "Ocorrências encontradas no ficheiro: $($matches.Count)"

        if ($matches.Count -eq 0) {
            continue
        }

        $dataflows = $matches | ForEach-Object { $_.Groups[1].Value.Trim() } | Where-Object { $_ }

        $grouped = $dataflows | Group-Object | Sort-Object Name

        foreach ($g in $grouped) {
            [PSCustomObject]@{
                Dataset          = $dataset
                Dataflow         = $g.Name
                "Nº Ocorrências" = $g.Count
                Ficheiro         = $file.FullName
            }
        }
    }
    catch {
        Write-Log "Erro no ficheiro $($file.FullName): $($_.Exception.Message)" "ERROR"
    }
}

if (-not $results) {
    Write-Log "Não foram encontrados dataflows em nenhum ficheiro" "ERROR"
    throw "Não foram encontrados dataflows em nenhum ficheiro"
}

$finalResults = $results | Sort-Object Dataset, Dataflow

Write-Log "Total de linhas a exportar: $($finalResults.Count)"

# Exportar CSV sempre
$finalResults | Export-Csv -Path $CsvOutputFile -NoTypeInformation -Encoding UTF8
Write-Log "CSV exportado: $CsvOutputFile"

# Exportar Excel se possível
if ($importExcelAvailable) {
    $finalResults | Export-Excel `
        -Path $OutputFile `
        -WorksheetName "Dataflows" `
        -TableName "DataflowsOcorrencias" `
        -AutoSize `
        -FreezeTopRow `
        -BoldTopRow `
        -ClearSheet

    Write-Log "Excel exportado: $OutputFile"
}
else {
    Write-Log "Excel não gerado por indisponibilidade do módulo ImportExcel" "WARN"
}

Write-Log "Processamento concluído"