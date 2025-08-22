Import-Module ActiveDirectory

# Solicita o nome da conta (sAMAccountName ou UPN)
$usuario = Read-Host "Digite o nome de usuário (sAMAccountName ou UPN)"

try {
    # Busca no AD apenas o atributo proxyAddresses
    $conta = Get-ADUser -Identity $usuario -Properties proxyAddresses -ErrorAction Stop

    if ($conta.proxyAddresses -and $conta.proxyAddresses.Count -gt 0) {
        Write-Host ("`nEndereços de e-mail encontrados para {0}:" -f $usuario) -ForegroundColor Cyan
        
        foreach ($endereco in $conta.proxyAddresses) {
            # Remove prefixos como "SMTP:" ou "smtp:"
            $emailLimpo = $endereco -replace '^(smtp|SMTP):', ''
            Write-Host $emailLimpo -ForegroundColor Green
        }
    }
    else {
        Write-Host "`nNenhum endereço de e-mail encontrado para este usuário." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "`nErro ao localizar o usuário no AD: $($_.Exception.Message)" -ForegroundColor Red
}