# Requer o módulo ActiveDirectory
Import-Module ActiveDirectory

# Solicita as palavras-chave separadas por vírgula
$entrada = Read-Host "Digite as palavras-chave para buscar no campo 'Description' dos grupos (ex: financeiro,projeto,TI)"
$palavras = $entrada -split ',' | ForEach-Object { $_.Trim() }

# Inicializa lista de resultados
$resultados = @()

# Busca todos os grupos e filtra por descrição contendo qualquer palavra
foreach ($palavra in $palavras) {
    Write-Host "🔍 Buscando grupos com '$palavra' no campo Description..." -ForegroundColor Cyan

    $grupos = Get-ADGroup -Filter * -Properties Name, Description, mail |
        Where-Object {
            $_.Description -ne $null -and
            $_.Description -match [regex]::Escape($palavra)
        } |
        ForEach-Object {
            [PSCustomObject]@{
                Name        = $_.Name
                Description = $_.Description
                Email       = $_.mail
                OU          = ($_.DistinguishedName -replace '^CN=.*?,(.*)$','$1')
            }
        }

    $resultados += $grupos
}

# Remove duplicatas
$resultados = $resultados | Sort-Object Name -Unique

# Exibe os resultados
if ($resultados.Count -eq 0) {
    Write-Host "❌ Nenhum grupo encontrado com as palavras-chave fornecidas no campo Description." -ForegroundColor Yellow
} else {
    Write-Host "`n✅ Grupos encontrados:" -ForegroundColor Green
    $resultados | Format-Table -AutoSize

    # Pergunta se deseja exportar
    $exportar = Read-Host "`nDeseja exportar os resultados para um arquivo CSV? (S/N)"
    if ($exportar -match '^[Ss]$') {
        $caminho = Read-Host "Digite o caminho completo do arquivo CSV (ex: E:\Backup\Gestão de Acessos\Export\Grupos_Com_Palavras_Description.csv)"
        try {
            $resultados | Export-Csv -Path $caminho -NoTypeInformation -Encoding UTF8
            Write-Host "📁 Exportado com sucesso para $caminho" -ForegroundColor Green
        } catch {
            Write-Host "⚠️ Erro ao exportar: $_" -ForegroundColor Red
        }
    }
}