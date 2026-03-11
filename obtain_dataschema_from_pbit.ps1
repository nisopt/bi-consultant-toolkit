<#
.SYNOPSIS
Extrai o ficheiro DataModelSchema de templates Power BI (.pbit).

.DESCRIPTION
Este script percorre uma pasta contendo ficheiros Power BI Template (.pbit) e
extrai o ficheiro interno "DataModelSchema" de cada template.

Os ficheiros .pbit são, na prática, arquivos comprimidos (ZIP) que contêm vários
artefactos do modelo semântico do Power BI, incluindo metadados do modelo de dados.
Um desses artefactos é o "DataModelSchema", que contém a estrutura do modelo
(tabelas, colunas, medidas, relações, etc.).

O script executa os seguintes passos:
1. Valida se a pasta de origem existe.
2. Cria a pasta de destino caso ainda não exista.
3. Procura todos os ficheiros .pbit na pasta de origem.
4. Abre cada ficheiro .pbit como um arquivo ZIP.
5. Procura a entrada interna chamada "DataModelSchema".
6. Extrai esse ficheiro para a pasta de destino.
7. Guarda o ficheiro extraído com o nome:
   DataModelSchema_<NomeDoPBIT>.

Este processo permite inspecionar ou reutilizar o schema de datasets Power BI
sem abrir os ficheiros no Power BI Desktop.

#>
 
# =========================
# PARÂMETROS
# =========================

$SourceFolder = "C:\PBITemplates\Datasets Supply Chain (PBIT)"
$DestinationFolder = "C:\PBITemplates\DataSchemas"

# =========================

Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $SourceFolder -PathType Container)) {
    throw "A pasta de origem não existe: $SourceFolder"
}

if (-not (Test-Path -LiteralPath $DestinationFolder)) {
    New-Item -ItemType Directory -Path $DestinationFolder -Force | Out-Null
}

$pbitFiles = Get-ChildItem -LiteralPath $SourceFolder -Filter *.pbit -File

foreach ($pbit in $pbitFiles) {

    $zip = [System.IO.Compression.ZipFile]::OpenRead($pbit.FullName)

    try {
        $entry = $zip.Entries | Where-Object { $_.FullName -eq 'DataModelSchema' }

        if ($entry) {

            $outputFile = Join-Path $DestinationFolder ("DataModelSchema_{0}" -f $pbit.BaseName)

            $entryStream = $entry.Open()
            $fileStream = [System.IO.File]::Create($outputFile)

            try {
                $entryStream.CopyTo($fileStream)
            }
            finally {
                $fileStream.Dispose()
                $entryStream.Dispose()
            }

            Write-Host "Extraído: $outputFile"
        }
    }
    finally {
        $zip.Dispose()
    }

}
