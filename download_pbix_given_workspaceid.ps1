<#
Script: Download de PBIX de um Workspace do Power BI

Descrição:
Este script liga-se ao serviço Power BI, obtém todos os reports publicados
num workspace específico (identificado pelo WorkspaceId) e tenta descarregar
cada um deles como ficheiro .PBIX para uma pasta local.

Passos executados:
1. Autentica no Power BI Service através do cmdlet Connect-PowerBIServiceAccount.
2. Cria a pasta de destino caso ainda não exista.
3. Obtém a lista de reports existentes no workspace usando a API REST do Power BI.
4. Para cada report encontrado:
   - sanitiza o nome para ser válido como nome de ficheiro
   - chama o endpoint de exportação do Power BI
   - guarda o ficheiro .PBIX na pasta indicada.

Notas:
- Apenas os reports que permitem download como PBIX serão exportados.
- Reports ligados a datasets remotos, live connections ou certas features
  podem não permitir exportação.
- O script ignora a distinção entre datasets e reports e trabalha apenas
  sobre reports, que são os objetos exportáveis como PBIX via API.
#>
 
 param(
    [Parameter(Mandatory = $true)]
    [string]$WorkspaceId,

    [Parameter(Mandatory = $true)]
    [string]$OutputFolder
)

Connect-PowerBIServiceAccount | Out-Null

New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null

$reports = Invoke-PowerBIRestMethod `
    -Url "groups/$WorkspaceId/reports" `
    -Method Get | ConvertFrom-Json

foreach ($r in $reports.value) {
    $safeName = ($r.name -replace '[\\/:*?"<>|]', '_')
    $outFile = Join-Path $OutputFolder "$safeName.pbix"

    Write-Host "Downloading $($r.name)..."

    Invoke-WebRequest `
        -Uri "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/reports/$($r.id)/Export" `
        -Headers @{ Authorization = "Bearer $((Get-PowerBIAccessToken).Authorization.Split(' ')[1])" } `
        -OutFile $outFile

}
