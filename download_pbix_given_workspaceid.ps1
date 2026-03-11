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