# ============================
# Configuração do Workspace
# ============================
# Edite este caminho para a pasta onde você colocará os XLS/XLSX
$Workspace = "E:\Backup\Gestão de Acessos\ATUALIZAÇÃO DE DL - AUTOMATIZADAS"

# ============================
# Preparação
# ============================
function Ensure-Folder {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Sanitize-Name {
    param([string]$Name)
    return ($Name -replace '[<>:"/\\|?*]', '_').Trim()
}

function Test-ExcelCOM {
    try {
        $app = New-Object -ComObject Excel.Application -ErrorAction Stop
        $app.Quit()
        [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
        return $true
    } catch {
        return $false
    }
}

function Get-ExcelVersion {
    param($ExcelApp)
    try { return [int]($ExcelApp.Version.Split('.')[0]) } catch { return 0 }
}

# Lista para a fase 2 (conversão)
$ItensParaConverter = New-Object System.Collections.Generic.List[object]

# ============================
# Fase 1: criar subpastas e copiar
# ============================
if (-not (Test-Path -LiteralPath $Workspace)) {
    throw "Workspace não encontrado: $Workspace"
}

Write-Host "Workspace: $Workspace"
Write-Host "Fase 1: criando subpastas e copiando arquivos..."

# Extensões suportadas
$extSuportadas = @(".xlsx", ".xls", ".xlsm")

# Somente arquivos na raiz do Workspace (sem recursão)
$arquivos = Get-ChildItem -LiteralPath $Workspace -File |
    Where-Object { $extSuportadas -contains $_.Extension.ToLower() } |
    Where-Object { -not $_.Name.StartsWith('~$') }   # ignora temporários do Excel

foreach ($file in $arquivos) {
    $baseName = [IO.Path]::GetFileNameWithoutExtension($file.Name)
    $folderName = Sanitize-Name -Name $baseName
    $destFolder = Join-Path $Workspace $folderName
    Ensure-Folder -Path $destFolder

    $destFile = Join-Path $destFolder $file.Name

    if (-not (Test-Path -LiteralPath $destFile)) {
        Copy-Item -LiteralPath $file.FullName -Destination $destFile
        Write-Host ("[COPIADO] {0} -> {1}" -f $file.Name, $destFolder)
    } else {
        Write-Host ("[SKIP] Cópia já existe: {0}" -f $destFile)
    }

    # Caminho do CSV correspondente
    $csvPath = Join-Path $destFolder ("{0}.csv" -f $baseName)

    # Guarda na lista para conversão (fase 2)
    $ItensParaConverter.Add([pscustomobject]@{
        XlPath  = $destFile
        CsvPath = $csvPath
        Ext     = $file.Extension.ToLower()
    })
}

Write-Host "Fase 1 concluída."
Write-Host ""

# ============================
# Fase 2: converter para CSV
# ============================
Write-Host "Fase 2: convertendo para CSV..."

# Tenta Excel COM primeiro (suporta .xls/.xlsx/.xlsm)
$excel = $null
$excelDisponivel = $false
$excelVersion = 0
if (Test-ExcelCOM) {
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excelDisponivel = $true
        $excelVersion = Get-ExcelVersion -ExcelApp $excel
        Write-Host ("[INFO] Excel disponível. Versão: {0}" -f $excel.Version)
    } catch {
        $excelDisponivel = $false
        Write-Warning "Excel COM não pôde ser inicializado nesta execução."
    }
} else {
    Write-Host "[INFO] Excel COM não encontrado."
}

# Se não houver Excel COM, tenta ImportExcel (apenas .xlsx/.xlsm)
$importExcelDisponivel = $false
if (-not $excelDisponivel) {
    if (Get-Module -ListAvailable -Name ImportExcel | ForEach-Object { $_ }) {
        try {
            Import-Module ImportExcel -ErrorAction Stop | Out-Null
            $importExcelDisponivel = $true
            Write-Host "[INFO] Módulo ImportExcel disponível para .xlsx/.xlsm."
        } catch {
            Write-Warning "Falha ao carregar módulo ImportExcel."
        }
    } else {
        Write-Host "[INFO] Módulo ImportExcel não está disponível."
    }
}

# Constantes de formato do Excel
$xlCSVUTF8 = 62  # Excel 2016+ suporta CSV UTF-8 nativo
$xlCSV     = 6   # CSV padrão (ANSI/code page do sistema)

foreach ($item in $ItensParaConverter) {
    $xl = $item.XlPath
    $csv = $item.CsvPath
    $ext = $item.Ext

    # Pula se CSV já existir
    if (Test-Path -LiteralPath $csv) {
        Write-Host ("[SKIP] CSV já existe: {0}" -f $csv)
        continue
    }

    if ($excelDisponivel) {
        $wb = $null
        try {
            Write-Host ("[CONVERTER] {0} -> {1}" -f (Split-Path $xl -Leaf), (Split-Path $csv -Leaf))
            $wb = $excel.Workbooks.Open($xl)
            $wb.Worksheets.Item(1).Activate() | Out-Null

            if ($excelVersion -ge 16) {
                # Salva direto em UTF-8
                $wb.SaveAs($csv, $xlCSVUTF8)
            } else {
                # Salva em CSV "ANSI" e regrava como UTF-8
                $wb.SaveAs($csv, $xlCSV)
                $conteudo = Get-Content -Path $csv -Raw -Encoding Default
                Set-Content -Path $csv -Value $conteudo -Encoding UTF8
            }

            Write-Host ("[OK] CSV gerado: {0}" -f $csv)
        } catch {
            Write-Warning ("Falha via Excel (COM) para {0}: {1}" -f $xl, $_.Exception.Message)
        } finally {
            if ($wb) {
                try { $wb.Close($false) } catch {}
                [Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
            }
        }
        continue
    }

    if ($importExcelDisponivel -and ($ext -in @(".xlsx",".xlsm"))) {
        try {
            Write-Host ("[CONVERTER] {0} -> {1}" -f (Split-Path $xl -Leaf), (Split-Path $csv -Leaf))
            $data = Import-Excel -Path $xl   # primeira planilha
            $data | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
            Write-Host ("[OK] CSV gerado: {0}" -f $csv)
        } catch {
            Write-Warning ("Falha via ImportExcel para {0}: {1}" -f $xl, $_.Exception.Message)
        }
        continue
    }

    Write-Warning ("Não foi possível converter {0} (sem Excel e, para {1}, ImportExcel indisponível)." -f $xl, $ext)
}

# Fecha Excel, se aberto
if ($excelDisponivel -and $excel) {
    try { $excel.Quit() } catch {}
    [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

Write-Host "Fase 2 concluída."
Write-Host "Processo finalizado."