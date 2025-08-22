# --------------------------------------------
# Script: Buscar_Usuarios_Por_Company_DisplayName.ps1
# Descrição: Busca usuários no Active Directory pelos campos Company e DisplayName,
#            incluindo contas ativas e inativas, e exporta resultados em CSV.
# --------------------------------------------

Import-Module ActiveDirectory

# Solicita termos de busca para o campo Company
$entradaCompany = Read-Host "Digite as palavras-chave para Company (ex: Microsoft,Tech)"
$palavrasCompany = $entradaCompany -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }

# Solicita termos de busca para o campo DisplayName
$entradaNome = Read-Host "Digite as palavras-chave para DisplayName (ex: João,Silva)"
$palavrasNome = $entradaNome -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }

$resultados = @()

# Função auxiliar para montar o status da conta
function Get-AccountStatus {
    param($enabled)
    if ($enabled) { return 'Ativa' }
    else { return 'Desativada' }
}

# Busca usuários por Company
foreach ($palavra in $palavrasCompany) {
    Write-Host "Buscando usuários com '$palavra' em Company..." -ForegroundColor Cyan

    $usuarios = Get-ADUser -Filter "Company -like '*$palavra*'" `
        -Properties DisplayName, SamAccountName, Company, Department, EmailAddress, Enabled, whenCreated, Info, Description, Manager |
    Select-Object `
        DisplayName,
        SamAccountName,
        Company,
        Department,
        EmailAddress,
        @{Name = 'Status'; Expression = { Get-AccountStatus $_.Enabled }},
        @{Name = 'WhenCreated'; Expression = { $_.whenCreated }},
        Info,
        Description,
        @{Name = 'Manager'; Expression = {
            if ($_.Manager) {
                (Get-ADUser $_.Manager -Properties DisplayName).DisplayName
            } else {
                ''
            }
        }}

    $resultados += $usuarios
}

# Busca usuários por DisplayName
foreach ($palavra in $palavrasNome) {
    Write-Host "Buscando usuários com '$palavra' em DisplayName..." -ForegroundColor Cyan

    $usuarios = Get-ADUser -Filter "DisplayName -like '*$palavra*'" `
        -Properties DisplayName, SamAccountName, Company, Department, EmailAddress, Enabled, whenCreated, Info, Description, Manager |
    Select-Object `
        DisplayName,
        SamAccountName,
        Company,
        Department,
        EmailAddress,
        @{Name = 'Status'; Expression = { Get-AccountStatus $_.Enabled }},
        @{Name = 'WhenCreated'; Expression = { $_.whenCreated }},
        Info,
        Description,
        @{Name = 'Manager'; Expression = {
            if ($_.Manager) {
                (Get-ADUser $_.Manager -Properties DisplayName).DisplayName
            } else {
                ''
            }
        }}

    $resultados += $usuarios
}

# Remove duplicatas
$resultados = $resultados | Sort-Object SamAccountName -Unique

# Exibe ou exporta resultados
if ($resultados.Count -eq 0) {
    Write-Host "Nenhum usuário encontrado com as palavras-chave fornecidas." -ForegroundColor Yellow
} else {
    Write-Host "`nUsuários encontrados:" -ForegroundColor Green
    $resultados | Format-Table -AutoSize

    $exportar = Read-Host "`nDeseja exportar os resultados para um arquivo CSV? (S/N)"
    if ($exportar -match '^[Ss]$') {
        $caminho = Read-Host "Informe o caminho completo do CSV (ex: C:\Temp\usuarios.csv)"
        try {
            $resultados | Export-Csv -Path $caminho -NoTypeInformation -Encoding UTF8
            Write-Host "Exportação concluída: $caminho" -ForegroundColor Green
        } catch {
            Write-Host "Erro ao exportar: $_" -ForegroundColor Red
        }
    }
}