Import-Module ActiveDirectory

$cacheFile = "$env:USERPROFILE\dominios_latencia.json"

function Medir-LatenciaDominios {
    param([string[]]$Dominios)
    foreach ($dom in $Dominios) {
        try {
            $dc = (Get-ADDomainController -Server $dom -Discover).HostName
            $tempo = (Measure-Command { Test-Connection -ComputerName $dc -Count 1 -Quiet }).TotalMilliseconds
            [PSCustomObject]@{ Dominio = $dom; LatenciaMs = [math]::Round($tempo,2) }
        }
        catch {
            [PSCustomObject]@{ Dominio = $dom; LatenciaMs = [int]::MaxValue }
        }
    }
}

# Entrada do usuário
$email = Read-Host "Digite o endereço de e-mail que deseja localizar"
$email = $email.Trim().ToLower()

# Domínios
$dominioLocal = (Get-ADDomain).DNSRoot
$demaisDominios = (Get-ADForest).Domains | Where-Object { $_ -ne $dominioLocal }

# Cache de latência
if (Test-Path $cacheFile) {
    $cache = Get-Content $cacheFile | ConvertFrom-Json
    Write-Host "`nLatências em cache:" -ForegroundColor Cyan
    $cache | Format-Table Dominio, LatenciaMs -AutoSize
    $atualizar = Read-Host "`nDeseja atualizar a medição de latência? (S/N)"
    if ($atualizar.ToUpper() -eq "S") {
        $cache = Medir-LatenciaDominios -Dominios $demaisDominios
        $cache | ConvertTo-Json | Set-Content $cacheFile
    }
} else {
    $cache = Medir-LatenciaDominios -Dominios $demaisDominios
    $cache | ConvertTo-Json | Set-Content $cacheFile
}

# Ordena para busca
$dominiosOrdenados = @($dominioLocal) + ($cache | Sort-Object LatenciaMs | Select-Object -ExpandProperty Dominio)

Write-Host "`nOrdem de pesquisa:" -ForegroundColor Cyan
$dominiosOrdenados | ForEach-Object { Write-Host " - $_" }

$confirmacao = Read-Host "`nConfirmar esta ordem? (S/N)"
if ($confirmacao.ToUpper() -ne "S") { exit }

# Busca
$usuarioEncontrado = $null
foreach ($dom in $dominiosOrdenados) {
    Write-Host "`nConsultando no domínio: $dom" -ForegroundColor Yellow

    try {
        # Passo 1: Atributo mail
        $usuario = Get-ADUser -Server $dom `
                              -Filter { Enabled -eq $true -and mail -eq $email } `
                              -Properties mail, proxyAddresses, userPrincipalName, Name, Enabled

        # Passo 2: proxyAddresses (smtp: minúsculo)
        if (-not $usuario) {
            $usuario = Get-ADUser -Server $dom `
                                  -Filter { Enabled -eq $true -and proxyAddresses -like "smtp:*" } `
                                  -Properties mail, proxyAddresses, userPrincipalName, Name, Enabled |
                        Where-Object { $_.proxyAddresses -contains ("smtp:" + $email) }
        }

        if ($usuario) {
            $usuarioEncontrado = $usuario
            $dominioEncontrado = $dom
            break
        }
    }
    catch {
        Write-Host "Sem acesso ou erro ao consultar $dom" -ForegroundColor DarkGray
    }
}

if ($usuarioEncontrado) {
    $enderecosFiltrados = $usuarioEncontrado.proxyAddresses | Where-Object { $_ -match '^(smtp:|SMTP:)' }
    Write-Host "`nUsuário encontrado:" -ForegroundColor Green
    [PSCustomObject]@{
        Nome                  = $usuarioEncontrado.Name
        UPN                   = $usuarioEncontrado.UserPrincipalName
        EmailPrincipal        = $usuarioEncontrado.mail
        EnderecosAlternativos = ($enderecosFiltrados -join "; ")
        DominioEncontrado     = $dominioEncontrado
    } | Format-List
} else {
    Write-Host "`nNenhum usuário localizado para $email." -ForegroundColor Red
}