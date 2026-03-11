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