# Garante que o módulo Active Directory está carregado
Import-Module ActiveDirectory

# Obtém todos os domínios na floresta
$dominios = (Get-ADForest).Domains

Write-Host "Domínios encontrados na floresta:" -ForegroundColor Cyan
foreach ($dominio in $dominios) {
    Write-Host $dominio -ForegroundColor Green
}