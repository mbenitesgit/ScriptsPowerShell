# Requer o módulo ActiveDirectory
Import-Module ActiveDirectory

# Solicita ao usuário a parte do nome do grupo
$parteNome = Read-Host "Digite parte do nome do grupo que deseja buscar"

# Busca grupos no AD que contenham a string informada (case-insensitive)
$grupos = Get-ADGroup -Filter "Name -like '*$parteNome*'" -Properties Name, Description | 
          Select-Object Name, Description

# Verifica se encontrou algum grupo
if ($grupos.Count -eq 0) {
    Write-Host "Nenhum grupo encontrado com '$parteNome'" -ForegroundColor Yellow
} else {
    Write-Host "`nGrupos encontrados:" -ForegroundColor Cyan
    $grupos | Format-Table -AutoSize

    # Pergunta se deseja exportar para CSV
    $exportar = Read-Host "`nDeseja exportar os resultados para um arquivo CSV? (S/N)"
    if ($exportar -match '^[Ss]$') {
        $caminho = Read-Host "Digite o caminho completo do arquivo CSV (ex: C:\temp\grupos.csv)"
        try {
            $grupos | Export-Csv -Path $caminho -NoTypeInformation -Encoding UTF8
            Write-Host "Exportado com sucesso para $caminho" -ForegroundColor Green
        } catch {
            Write-Host "Erro ao exportar: $_" -ForegroundColor Red
        }
    }
}