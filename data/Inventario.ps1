# Inventário de computadores - lê o hardware do PC, guarda as fichas e gera o PDF para o cliente.
# Requer Windows 10 ou 11 (PowerShell 5.1). Cada cliente tem uma pasta ao lado deste arquivo, com o dados.json e as cópias dele.
param([switch]$SemJanela)

$ErrorActionPreference = 'Stop'
$Pasta        = $PSScriptRoot
$PastaPdfs    = Join-Path (Split-Path $Pasta) 'pdfs'   # fica ao lado da pasta data; é criada se não existir
$PastaPlanilhas = Join-Path (Split-Path $Pasta) 'planilhas'
$ArquivoLogo  = Join-Path $Pasta 'logo.png'   # logo branca com fundo transparente; sem o arquivo, sai só o nome da loja
$ArquivoProcessadores = Join-Path $Pasta 'processadores.csv'   # lançamento e socket de cada processador; dá para acrescentar linhas

# Listas dos menus: para incluir um nome, acrescente entre aspas simples, separado por vírgula.
$Clientes = @('CLIENTE EXEMPLO')   # o primeiro aparece quando ainda não há nenhum cliente salvo
$Tecnicos = @('Técnico 1','Técnico 2','Técnico 3')
$Empresa  = 'TECNOCHECK INFORMÁTICA'

# Campos da ficha: nome interno -> texto mostrado no documento
$Especificacoes = [ordered]@{
    Usuario       = 'Utilizado por'
    Processador   = 'Processador'
    Lancamento    = 'Lançamento do processador'
    Socket        = 'Socket da placa-mãe'
    Memoria       = 'Memória RAM'
    Video         = 'Placa de vídeo'
    Armazenamento = 'Armazenamento'
    Fonte         = 'Fonte'
    Gabinete      = 'Gabinete'
    Windows       = 'Versão do Windows'
    Tecnico       = 'Técnico'
}
# Só saem no PDF da assistência
$SoAssistencia = [ordered]@{ Modelo = 'Marca e modelo'; Serie = 'Número de série'; Clones = 'Número do clone' }
$MemoriaMinima = 8   # GB; abaixo disso o PDF marca a memória para upgrade
$Obrigatorios = [ordered]@{ OS = 'Ordem de serviço'; Computador = 'Computador'; Setor = 'Setor' }
# Lançamento e socket ficam de fora: nem todo processador está na tabela. E nem todo computador tem uma pessoa fixa.
foreach ($k in $Especificacoes.Keys) { if ($k -notin 'Usuario','Lancamento','Socket') { $Obrigatorios[$k] = $Especificacoes[$k] } }

# ---------------------------------------------------------------- dados

# Cada cliente tem a própria pasta: data\CLIENTE, com dados.json e backups.
function Pasta-Cliente([string]$nome) {
    $limpo = ($nome -replace '[\\/:*?"<>|\x00-\x1f]', ' ' -replace '\s+', ' ').Trim(' .')
    if ($limpo.Length -gt 80) { $limpo = $limpo.Substring(0, 80).Trim(' .') }
    if (-not $limpo -or $limpo -match '^(?:con|prn|aux|nul|com\d|lpt\d)(?:\.|$)') { $limpo = "_$limpo" }   # nomes que o Windows não aceita
    Join-Path $Pasta $limpo
}
function Usar-Cliente([string]$nome) {
    $script:Cliente = $nome
    $script:ArquivoDados = Join-Path (Pasta-Cliente $nome) 'dados.json'
}
Usar-Cliente $Clientes[0]

# Um computador por vez mexe no dados.json. Sem isso, dois técnicos salvando juntos pela rede perdem fichas.
# Quem chega depois espera; a trava é solta sozinha se o programa ou o PC cair.
$script:Trava = $null
function Com-Trava([scriptblock]$comTrava) {
    if ($script:Trava) { return (& $comTrava) }   # já está travado por quem chamou
    $limite = (Get-Date).AddSeconds(15)
    while (-not $script:Trava) {
        try {
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($ArquivoDados))
            $script:Trava = [IO.File]::Open("$ArquivoDados.trava", 'OpenOrCreate', 'ReadWrite', 'None')
        } catch {
            $falha = $_.Exception.GetBaseException()
            if ($falha -is [UnauthorizedAccessException]) { throw "Sem permissão para gravar em `"$Pasta`". Confira o compartilhamento da pasta na rede." }
            if (($falha.HResult -band 0xFFFF) -notin 32, 33) { throw $falha }   # 32 e 33: arquivo em uso por outro computador
            if ((Get-Date) -gt $limite) { throw 'Outro computador está usando os dados há mais de 15 segundos. Nada foi gravado; tente de novo.' }
            Start-Sleep -Milliseconds (Get-Random -Minimum 30 -Maximum 120)
        }
    }
    try { & $comTrava } finally { $script:Trava.Dispose(); $script:Trava = $null }
}

function Ler-Dados { Com-Trava {
    $pastaDele = [IO.Path]::GetDirectoryName($ArquivoDados)
    if (-not (Test-Path -LiteralPath $ArquivoDados)) {
        # "Apagar tudo" deixa um arquivo vazio. Se ele não existe e há cópia, sumiu por acidente.
        $copia = Get-ChildItem -LiteralPath (Join-Path $pastaDele 'backups') -Filter 'dados_*.json' -ErrorAction SilentlyContinue | Where-Object { $_.BaseName -match '^dados_[\d-]{10}$' } | Sort-Object Name | Select-Object -Last 1
        if (-not $copia) { return [pscustomobject]@{ Cliente = $Cliente; Computadores = @() } }
        [IO.File]::Copy($copia.FullName, $ArquivoDados)
        $script:Aviso = "O arquivo de dados de $Cliente tinha sumido. Recuperei a cópia automática de $($copia.LastWriteTime.ToString('dd/MM/yyyy HH:mm')).`n`nConfira a lista. Se a ideia era começar do zero, use `"Apagar tudo`"."
    }
    $texto = [IO.File]::ReadAllText($ArquivoDados, [Text.Encoding]::UTF8)
    $d = $texto | ConvertFrom-Json
    if ($null -eq $d) { throw "O arquivo dados.json está vazio ou danificado. Há cópias na pasta backups, ao lado dele." }
    [pscustomobject]@{
        # O nome do arquivo guarda o que a pasta não aceita, como a barra de "S/A". Se alguém renomeou a pasta, vale o nome dela.
        Cliente      = if ((Pasta-Cliente $d.Cliente) -eq $pastaDele) { [string]$d.Cliente } else { Split-Path -Leaf $pastaDele }
        # Fichas antigas com "PC8" já aparecem como "PC08" em todo lugar; o arquivo muda quando algo for salvo.
        Computadores = @($d.Computadores | Where-Object { $_ } | ForEach-Object { if ($_.Computador) { $_.Computador = Padronizar-Computador $_.Computador }; $_ })
    }
} }

function Gravar-Dados($dados) {
    $json = [pscustomobject]@{
        Cliente = $dados.Cliente; Computadores = @($dados.Computadores)
    } | ConvertTo-Json -Depth 5
    # Grava num temporário antes, para não perder tudo se o pendrive for removido no meio.
    $tmp = "$ArquivoDados.tmp"
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding $true))
    if (Test-Path -LiteralPath $ArquivoDados) { Copy-Item -LiteralPath $ArquivoDados -Destination "$ArquivoDados.bak" -Force }
    # Pela rede, o Windows às vezes ainda segura o arquivo por um instante depois do último uso.
    for ($vez = 1; ; $vez++) {
        try { Move-Item -LiteralPath $tmp -Destination $ArquivoDados -Force; break }
        catch { if ($vez -ge 10) { throw }; Start-Sleep -Milliseconds 100 }
    }
    try { Guardar-Copia } catch { $script:Aviso = "Os dados foram salvos, mas a cópia automática falhou: $($_.Exception.GetBaseException().Message)" }
}

# Uma cópia por dia, sempre com o último estado do dia. Ficam as dos últimos 30 dias em que houve mudança.
function Guardar-Copia([string]$sufixo) {
    $copias = Join-Path ([IO.Path]::GetDirectoryName($ArquivoDados)) 'backups'
    [void][IO.Directory]::CreateDirectory($copias)
    [IO.File]::Copy($ArquivoDados, (Join-Path $copias "dados_$(Get-Date -Format 'yyyy-MM-dd')$sufixo.json"), $true)
    Get-ChildItem -LiteralPath $copias -Filter 'dados_*.json' | Where-Object { ($_.BaseName -match '^dados_[\d-]{10}$') -eq (-not $sufixo) } |
        Sort-Object Name -Descending | Select-Object -Skip 30 | Remove-Item
}

function Apagar-Dados {
    # Renomeia em vez de excluir: um clique errado não pode custar o inventário do cliente.
    if (Test-Path -LiteralPath $ArquivoDados) {
        Move-Item -LiteralPath $ArquivoDados -Destination (Join-Path ([IO.Path]::GetDirectoryName($ArquivoDados)) "dados_apagados_$(Get-Date -Format 'yyyy-MM-dd_HHmmss').json")
    }
    Gravar-Dados ([pscustomobject]@{ Cliente = $Cliente; Computadores = @() })
}

function Listar-Clientes {
    foreach ($d in Get-ChildItem -LiteralPath $Pasta -Directory) {
        # Estas duas valem só dentro desta função: fazem Ler-Dados olhar a pasta da vez.
        $ArquivoDados = Join-Path $d.FullName 'dados.json'; $Cliente = $d.Name
        if (-not ((Test-Path -LiteralPath $ArquivoDados) -or (Test-Path -LiteralPath (Join-Path $d.FullName 'backups')))) { continue }
        $nome = try { (Ler-Dados).Cliente } catch { $d.Name }
        [pscustomobject]@{ Nome = $nome; Quando = [IO.File]::GetLastWriteTimeUtc($ArquivoDados) }
    }
}

# Até a versão anterior havia um dados.json só, direto em data. As fichas dele vão para a pasta do cliente; o original fica guardado lá.
function Migrar-Dados {
    $antigo = Join-Path $Pasta 'dados.json'
    if (-not (Test-Path -LiteralPath $antigo)) { return }
    $lido = [IO.File]::ReadAllText($antigo, [Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($null -eq $lido) { throw "O arquivo `"$antigo`" está vazio ou danificado, e as fichas dele não foram trazidas para a pasta do cliente." }
    Usar-Cliente $(if ([string]::IsNullOrWhiteSpace($lido.Cliente)) { $Clientes[0] } else { [string]$lido.Cliente })
    Com-Trava {
        if (-not (Test-Path -LiteralPath $antigo)) { return }   # outro computador já trouxe
        $dados = Ler-Dados
        $ids = @($dados.Computadores | ForEach-Object { $_.Id })
        $dados.Computadores = @($dados.Computadores) + @($lido.Computadores | Where-Object { $_ -and $_.Id -notin $ids })
        Gravar-Dados $dados
        Move-Item -LiteralPath $antigo -Destination (Join-Path ([IO.Path]::GetDirectoryName($ArquivoDados)) "dados_da_versao_anterior_$(Get-Date -Format 'yyyy-MM-dd_HHmmss').json")
    }
}

# PC2 vem antes de PC10
function Chave-Ordem([string]$s) { [regex]::Replace($s.ToUpper(), '\d+', { param($m) $m.Value.PadLeft(8, '0') }) }

function Ordenar-Computadores($lista) {
    @($lista | Sort-Object @{ e = { Chave-Ordem $_.Setor } }, @{ e = { Chave-Ordem $_.Computador } })
}

function Listar-Faltando($pc) {
    @($Obrigatorios.Keys | Where-Object { [string]::IsNullOrWhiteSpace($pc.$_) } | ForEach-Object { $Obrigatorios[$_] })
}

# ---------------------------------------------------------------- leitura do hardware

function Limpar-Nome([string]$nome) {
    $n = $nome -replace '\((R|TM|C)\)', '' -replace '[®™]', ' '
    $n = $n -replace '^\s*\d+th Gen\s+', '' -replace '\s*@.*$', '' -replace '\bCPU\b', ''
    $n = $n -replace '\s+with\s+Radeon.*$', '' -replace '\s+\S+-Core Processor.*$', '' -replace '\bProcessor\b', ''
    ($n -replace '\s+', ' ').Trim()
}

function Formatar-Capacidade([double]$bytes) {
    $gb = $bytes / 1e9
    $comerciais = 32,64,120,128,160,240,250,256,320,480,500,512,640,750,960,1000,1024,2000,2048,3000,4000,6000,8000
    $c = $comerciais | Sort-Object { [math]::Abs($_ - $gb) } | Select-Object -First 1
    if ([math]::Abs($c - $gb) / $gb -gt 0.03) { $c = [math]::Round($gb) }
    if ($c -ge 1000) { '{0}TB' -f [math]::Floor($c / 1000) } else { "${c}GB" }
}

function Descrever-Memoria($modulos, [string]$socket) {
    $validos = @($modulos | Where-Object { $_.Capacity -ge 256MB })
    if (-not $validos) { return '' }
    $total = [math]::Round(($validos | Measure-Object Capacity -Sum).Sum / 1GB, 1)
    $tipos = @{ 20='DDR'; 21='DDR2'; 24='DDR3'; 26='DDR4'; 27='LPDDR'; 28='LPDDR2'; 29='LPDDR3'; 30='LPDDR4'; 34='DDR5'; 35='LPDDR5' }
    $tipo = $tipos[[int]$validos[0].SMBIOSMemoryType]
    if (-not $tipo) { $tipo = $tipos[[int]$validos[0].MemoryType] }
    # Placa-mãe que não informa o tipo: estes sockets só aceitam um.
    if (-not $tipo) {
        $tipo = switch -Regex ($socket) { '^(LGA115[056]|AM3\+|FM[12]\+?)$' { 'DDR3' } '^(LGA1200|AM4)$' { 'DDR4' } '^(LGA1851|AM5)$' { 'DDR5' } }
    }
    # Pentes diferentes trabalham todos na velocidade do mais lento.
    $mhz = ($validos | ForEach-Object { if ($_.Speed) { $_.Speed } else { $_.ConfiguredClockSpeed } } | Where-Object { $_ -ge 200 -and $_ -le 12000 } | Measure-Object -Minimum).Minimum
    if ($mhz) {
        # Algumas placas informam a metade (DDR4 a 1200) ou erram por 1 (1067, 1334, 2667).
        $minimo = @{ DDR2 = 400; DDR3 = 800; DDR4 = 1600; DDR5 = 3200 }["$tipo" -replace '^LP']
        if ($minimo -and $mhz -lt $minimo) { $mhz *= 2 }
        $certo = 533,667,1066,1333,1866,2133,2666,2933,3466,3733,4266 | Where-Object { [math]::Abs($_ - $mhz) -eq 1 }
        if ($certo) { $mhz = $certo }
    }
    (@("${total}GB", $tipo, $(if ($mhz) { "${mhz}MHz" })) | Where-Object { $_ }) -join ' '
}

function Descrever-Discos($discos) {
    $itens = foreach ($d in $discos) {
        $bus = [string]$d.BusType
        if ($bus -in 'USB','SD','iSCSI','File Backed Virtual' -or $d.Size -le 0) { continue }
        $tipo = if ($bus -eq 'NVMe') { 'SSD NVMe' } elseif ($bus -eq 'MMC') { 'eMMC' }
                elseif ([string]$d.MediaType -in 'SSD','HDD') { [string]$d.MediaType } else { 'Disco' }
        "$tipo $(Formatar-Capacidade $d.Size)"
    }
    @($itens | Sort-Object { $_ -notlike 'SSD*' }) -join ' + '
}

function Descrever-Video($nomes) {
    $reais = @($nomes | Where-Object { $_ -and $_ -notmatch 'Microsoft|Remote|Virtual|Mirror|AnyDesk|DisplayLink|Parsec' })
    @($reais | ForEach-Object { Limpar-Nome $_ } | Select-Object -Unique) -join ' + '
}

# Lançamento e socket saem do processadores.csv. "i5 7400" e "Intel(R) Core(TM) i5-7400" viram a mesma chave: I57400.
function Chave-Processador([string]$nome) {
    $n = $nome.ToUpper() -replace '\b(?:INTEL|AMD|CORE|GOLD|SILVER|DUAL|QUAD)(?=2|\b)', ' ' -replace '[^A-Z0-9+]', ''
    $n -replace '^(I\d)M(\d{3})$', '$1$2M'   # notebooks de 1ª geração: o Windows diz "i5 M 520" e a Intel, "i5-520M"
}
function Buscar-Processador([string]$nome) {
    if ($null -eq $script:Processadores) {
        $script:Processadores = @{}
        if (Test-Path -LiteralPath $ArquivoProcessadores) {
            foreach ($p in (Import-Csv -LiteralPath $ArquivoProcessadores -Delimiter ';' -Encoding UTF8)) { $script:Processadores[(Chave-Processador $p.Modelo)] = $p }
        }
    }
    $script:Processadores[(Chave-Processador (Padronizar-Processador $nome))]
}
# Código do socket informado pela placa-mãe (SMBIOS, "Processor Upgrade"). Só é usado quando a tabela não traz o socket.
$CodigosSocket = @{ 0x15 = 'LGA775'; 0x17 = 'AM2'; 0x1B = 'AM3'; 0x1D = 'LGA1156'; 0x24 = 'LGA1155'; 0x26 = 'LGA2011'; 0x29 = 'FM1'; 0x2A = 'FM2'; 0x2B = 'LGA2011-3'; 0x2D = 'LGA1150'
                    0x31 = 'AM4'; 0x32 = 'LGA1151'; 0x39 = 'LGA2066'; 0x3E = 'LGA1200'; 0x40 = 'LGA1700'; 0x49 = 'AM5'; 0x55 = 'LGA1851' }

# Em PC montado, a fabricante costuma deixar um texto de enfeite no lugar do modelo e do número de série.
function Limpar-Identificacao([string]$s) {
    $s = ($s -replace '\s+', ' ').Trim()
    if ($s -match 'O\.?E\.?M\b|^(?:default string|system (?:manufacturer|product name|version|serial number)|chassis serial number|not (?:applicable|specified|available)|none|n/?a|unknown|invalid|[0\W]+|x+|123456789\d*)$') { '' } else { $s }
}
function Descrever-Modelo([string]$marca, [string]$modelo, [string]$versao, [string]$placa) {
    $marca = Limpar-Identificacao $marca; $modelo = Limpar-Identificacao $modelo; $versao = Limpar-Identificacao $versao
    if (-not $modelo) { if (Limpar-Identificacao $placa) { return "Placa-mãe $(Limpar-Identificacao $placa)" } else { return $marca } }
    foreach ($m in 'Dell','Lenovo','HP','ASUS','Acer','Samsung','Positivo','Gigabyte','MSI','LG') {
        $padrao = switch ($m) { 'HP' { '^(?:hp\b|hewlett)' } 'MSI' { '^(?:msi\b|micro-star)' } 'LG' { '^lg\b' } default { "^$m" } }
        if ($marca -match $padrao) { $marca = $m; break }
    }
    if ($marca -eq 'Lenovo' -and $versao) { $modelo = $versao }   # a Lenovo põe um código em "modelo" e o nome comercial em "versão"
    if ($modelo -match "^$([regex]::Escape($marca))\b") { $modelo } else { "$marca $modelo".Trim() }
}

function Ler-Hardware {
    $r = @{}
    # 'NV Hostname' já traz o nome novo mesmo se o PC foi renomeado e ainda não reiniciou.
    try { $r.Computador = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters' -ErrorAction Stop).'NV Hostname' } catch { }
    # Cada leitura é independente: se uma falhar, as outras continuam e o campo fica para preencher à mão.
    try {
        $cpu = @(Get-CimInstance Win32_Processor -ErrorAction Stop)[0]
        $r.Processador = Padronizar-Processador $cpu.Name
        $r.Socket = $CodigosSocket[[int]$cpu.UpgradeMethod]
    } catch { }
    try {
        $pc = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop; $placa = @(Get-CimInstance Win32_BaseBoard -ErrorAction Stop)[0]
        $r.Modelo = Descrever-Modelo $pc.Manufacturer $pc.Model (Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop).Version "$($placa.Manufacturer) $($placa.Product)"
    } catch { }
    try { $r.Serie = Limpar-Identificacao (Get-CimInstance Win32_BIOS -ErrorAction Stop).SerialNumber } catch { }
    try { $r.Windows = ((Get-CimInstance Win32_OperatingSystem -ErrorAction Stop).Caption -replace '^Microsoft\s+', '').Trim() } catch { }
    try { $r.Memoria = Descrever-Memoria (Get-CimInstance Win32_PhysicalMemory -ErrorAction Stop) $r.Socket } catch { }
    try { $r.Video = Descrever-Video @(Get-CimInstance Win32_VideoController -ErrorAction Stop | ForEach-Object { $_.Name }) } catch { }
    try { $r.Armazenamento = Descrever-Discos @(Get-PhysicalDisk -ErrorAction Stop) } catch { }
    try {
        $chassi = @(Get-CimInstance Win32_SystemEnclosure -ErrorAction Stop | ForEach-Object { $_.ChassisTypes })
        if ($chassi | Where-Object { $_ -in 8,9,10,14,31,32 }) { $r.Gabinete = 'Notebook'; $r.Fonte = 'Carregador externo' }
    } catch { }
    $r
}

# ---------------------------------------------------------------- texto digitado à mão
# "i5 7400" vira "Intel Core i5-7400". Só completa o que é inequívoco; o que não reconhece fica como foi digitado.

# a400 -> A400, kingston -> Kingston; palavras já escritas com maiúsculas e minúsculas ficam como estão.
function Ajustar-Palavras([string]$s) {
    @($s -split '\s+' | Where-Object { $_ } | ForEach-Object {
        if ($_ -match '^v\d$') { $_.ToLower() }
        elseif ($_ -match '\d' -or $_ -in 'pro','ii','iii','ai','hx','gt','gs','wd','sata') { $_.ToUpper() }
        elseif ($_ -ceq $_.ToLower() -or ($_ -ceq $_.ToUpper() -and $_.Length -gt 3)) { $_.Substring(0, 1).ToUpper() + $_.Substring(1).ToLower() }
        else { $_ }
    }) -join ' '
}

# "pc8 - civil" vira "PC08-Civil". O que não é PC + número fica como está.
function Padronizar-Computador([string]$texto) {
    if ($texto -notmatch '^\s*pc[\s_–—-]*0*(\d+)(?![a-z\d])\s*(.*?)\s*$') { return $texto }
    $nome = "PC$($Matches[1].PadLeft(2, '0'))"; $resto = $Matches[2]
    if ($resto -notmatch '^[–—-]+\s*(.*)$') { return "$nome $resto".Trim() }
    $setor = $Matches[1]
    if (-not $setor) { return $nome }
    if ($setor -ceq $setor.ToLower() -or $setor -ceq $setor.ToUpper()) {
        $setor = if ($setor.Length -le 3) { $setor.ToUpper() } else { $setor.Substring(0, 1).ToUpper() + $setor.Substring(1).ToLower() }   # RH e TI são siglas
    }
    "$nome-$setor"
}

# "PC03-Depto-Pessoal" -> "Depto Pessoal": nome de computador no Windows não aceita espaço.
function Separar-Setor([string]$computador) { if ($computador -match '^PC\d+-(.+)$') { ($Matches[1] -replace '[\s_-]+', ' ').Trim() } }

# Nome de computador no Windows costuma vir sem acento: "ESTAGIO" e "Estágio" são o mesmo setor.
function Sem-Acento([string]$s) { ($s.Normalize('FormD') -replace '\p{Mn}' -replace '[\s_-]+', ' ').Trim().ToUpper() }

# PC08 do Civil é o mesmo computador, com ou sem o setor no nome.
function Chave-Computador($pc) { Sem-Acento "$($pc.Computador -replace '^(PC\d+)-.*$', '$1')|$($pc.Setor)" }

function Padronizar-Processador([string]$texto) {
    $n = ((Limpar-Nome $texto) -replace '\s*\b\d+([.,]\d+)?\s*[GM]Hz\b', '' -replace '\s+(?:APU|Radeon)\b.*$', '').Trim()
    switch -Regex ($n -replace '^(intel|amd)\s+', '') {
        '^(?:core\s*)?(i[3579])[\s-]*(n?\d{3,5})\s*([a-z]{0,2}\d?)$' { return "Intel Core $($Matches[1].ToLower())-$(($Matches[2] + $Matches[3]).ToUpper())" }
        '^(?:core\s*)?(i[3579])\b[\s-]*(.*)$'                        { return "Intel Core $($Matches[1].ToLower()) $(Ajustar-Palavras $Matches[2])".Trim() }
        '^(?:core\s*)?ultra\s*([3579])[\s-]*(\d{3}[a-z]{0,2})$'      { return "Intel Core Ultra $($Matches[1]) $($Matches[2].ToUpper())" }
        '^core\s*([3579])[\s-]+(\d{3}[a-z]{0,2})$'                   { return "Intel Core $($Matches[1]) $($Matches[2].ToUpper())" }
        '^c(?:ore\s*)?2\s*(d|q)(?:uo|uad)?\b[\s-]*(.*)$'             { return "Intel Core 2 $(if ($Matches[1] -eq 'd') { 'Duo' } else { 'Quad' }) $(Ajustar-Palavras $Matches[2])".Trim() }
        '^xeon\s*(e[357])[\s-]*(\d{4}l?)\s*(v\d)?$'                  { return "Intel Xeon $($Matches[1].ToUpper())-$($Matches[2].ToUpper()) $("$($Matches[3])".ToLower())".Trim() }
        '^(xeon|celeron|pentium|atom)\b.*$'                          { return "Intel $(Ajustar-Palavras $Matches[0])" }
        '^n\d{2,3}$'                                                 { return "Intel $($Matches[0].ToUpper())" }
        '^(?:ryzen\s*|r)([3579])[\s-]*(pro\s+)?(\d{3,4})\s*([a-z][a-z0-9]{0,2})?$' { return "AMD Ryzen $($Matches[1]) $(if ($Matches[2]) { 'PRO ' })$($Matches[3])$("$($Matches[4])".ToUpper())" }
        '^fx[\s-]*(\d{4}[a-z]?)$'                                    { return "AMD FX-$($Matches[1].ToUpper())" }
        '^(a(?:4|6|8|9|10|12))[\s-]*(\d{4}[a-z]{0,2})$'              { return "AMD $($Matches[1].ToUpper())-$($Matches[2].ToUpper())" }
        '^(ryzen|athlon|phenom|sempron|epyc)\b.*$'                   { return "AMD $(Ajustar-Palavras $Matches[0])" }
    }
    $n -replace '^intel\b', 'Intel' -replace '^amd\b', 'AMD'
}

function Padronizar-Memoria([string]$texto) {
    $n = $texto -replace '\b(?:mem[óo]ria|ram|de)\b', '' -replace '(\d)\s*(?:gigas?|gb|g)(?=\b|(?:lp)?ddr)', '$1GB' -replace '(\d)\s*mb\b', '$1MB' -replace '(\d)\s*mhz\b', '$1MHz' -replace '(\d)\s*x\s*(?=\d)', '$1x'
    $n = [regex]::Replace($n, '(?i)(lp)?ddr[\s-]*(\d)(?:\s*(l|x)\b)?', { param($m) " $($m.Value -replace '[\s-]', '') ".ToUpper() })
    $n = ($n -replace '\s+', ' ').Trim() -replace '^((?:\d+x)?\d{1,3})(?= (?:LP)?DDR|$)', '$1GB'
    $n = $n -replace '^((?:LP)?DDR\d[LX]?) ((?:\d+x)?\d{1,3})(?:GB)?(?= \d{3,4}(?:MHz)?$|$)', '$2GB $1'
    $n -replace '(?<=DDR\d[LX]? )-?\s*(\d{3,4})$', '$1MHz'
}

function Padronizar-Armazenamento([string]$texto) {
    $itens = foreach ($parte in ($texto -split '\s*(?:\+|;|/|&|,(?!\d)|\be\b)\s*')) {
        # "ssd 240gb hd 1tb" e "240gb ssd 1tb hd": dois discos escritos sem separador
        $entre = if ($parte -match '^\s*\d+\s*[gt]b?\b') { '(?<=\b(?:ssd|hdd?|nvme))\s+(?=\d+\s*[gt]b?\b)' } else { '(?<=(?<![\w.,])(?:\d+(?:[.,]\d+)?\s?[gt]b?|\d{2,4}))\s+(?=(?:\d\s*x?\s*)?(?:ssd|hdd?|nvme)\b)' }
        $parte -split $entre
    }
    @($itens | Where-Object { "$_".Trim() } | ForEach-Object {
        $n = ($_ -replace '\s+', ' ').Trim()
        $qtd = ''
        if ($n -match '^(\d)\s*(?:x\s*(?=\d)|x?\s*(?=ssd|hdd?\b|nvme))') { $qtd = if ($Matches[1] -ne '1') { "$($Matches[1])x " }; $n = $n.Substring($Matches[0].Length) }
        $cap = ''; $resto = $n
        if ($n -match '\b(\d+(?:[.,]\d+)?)\s*(t|g)(?:b|iga|era)?s?\b') { $cap = "$($Matches[1])$($Matches[2].ToUpper())B"; $resto = $n.Replace($Matches[0], ' ') }
        elseif ($n -match '\b(32|64|120|128|160|240|250|256|320|480|500|512|640|750|960|1000)\b') { $cap = "$($Matches[1])GB"; $resto = $n.Replace($Matches[0], ' ') }
        if ($resto -match '\d\s*[gt]b\b') { "$qtd$n" }   # duas capacidades no mesmo disco: não dá para adivinhar
        else {
            $tipo = if ($n -match 'nvme') { 'SSD NVMe' } elseif ($n -match '\b(?:ssd|m\.?2)\b') { 'SSD' } elseif ($n -match '\bhdd?\b') { 'HDD' } elseif ($n -match 'emmc') { 'eMMC' }
            if ($n -match '\bm\.?2\b') { $tipo += ' M.2' }
            $resto = Ajustar-Palavras ($resto -replace '\bm\.?2\b', '' -replace '\b(?:ssd|hdd?|nvme|emmc|de)\b', '')
            "$qtd$tipo $resto $cap" -replace '\s+', ' ' -replace '^ | $', ''
        }
    }) -join ' + '
}

function Padronizar-Video([string]$texto) {
    @($texto -split '\s*\+\s*' | Where-Object { $_.Trim() } | ForEach-Object {
        $n = Limpar-Nome $_
        $mem = ''
        if ($n -match '\s+(\d{1,2})\s*gb?$') { $mem = " $($Matches[1])GB"; $n = $n.Substring(0, $n.Length - $Matches[0].Length) }
        $nome = switch -Regex ($n -replace '^(?:nvidia|amd|ati|intel)\s+', '' -replace '^(?:geforce|radeon)\s+', '') {
            '^(gtx?|gts|rtx)[\s-]*(\d{3,4})\s*(ti)?\s*(super)?$' { "NVIDIA GeForce $($Matches[1].ToUpper()) $($Matches[2])$(if ($Matches[3]) { ' Ti' })$(if ($Matches[4]) { ' SUPER' })"; break }
            '^mx\s*(\d{3})$'                    { "NVIDIA GeForce MX$($Matches[1])"; break }
            '^g?\s*210$'                        { 'NVIDIA GeForce 210'; break }
            '^quadro\s+(.+)$'                   { "NVIDIA Quadro $(Ajustar-Palavras $Matches[1])"; break }
            '^(rx|r[579])[\s-]*(\d{3,4})\s*(xtx|xt|gre|x)?$' { "AMD Radeon $($Matches[1]) $($Matches[2]) $($Matches[3])".Trim().ToUpper() -replace 'RADEON', 'Radeon'; break }
            '^vega\s*(\d{1,2})$'                { "AMD Radeon Vega $($Matches[1])"; break }
            '^(u?hd)\s*(?:graphics\s*)?(\d{3})$' { "Intel $($Matches[1].ToUpper()) Graphics $($Matches[2])"; break }
            '^hd\s*(?:graphics\s*)?(\d{4})$' {
                # "HD 4600" é Intel e "HD 5450" é Radeon; 3000 e 4200 existem nas duas marcas e só saem completas se a marca foi escrita
                $modelo = $Matches[1]
                if ($n -match '^intel' -or ($n -notmatch 'radeon|^amd|^ati' -and $modelo -in '2000','2500','4000','4400','4600','5000','5300','5500','6000')) { "Intel HD Graphics $modelo" }
                elseif ($n -match 'radeon|^amd|^ati' -or $modelo -notin '3000','4200') { "AMD Radeon HD $modelo" }
                else { "HD $modelo" }
                break
            }
            '^iris\s*(xe|plus|pro)?(?:\s*graphics)?$' { "Intel Iris $(Ajustar-Palavras "$($Matches[1])".ToLower()) Graphics" -replace '\s+', ' '; break }
            '^arc\s*([ab]\d{3})$'               { "Intel Arc $($Matches[1].ToUpper())"; break }
        }
        if (-not $nome) {
            $nome = if ($n -ceq $n.ToLower()) { Ajustar-Palavras $n } else { $n }
            $nome = $nome -replace '\bgeforce\b', 'GeForce' -replace '\bnvidia\b', 'NVIDIA' -replace '\bamd\b', 'AMD'
        }
        "$nome$mem"
    }) -join ' + '
}

function Padronizar([string]$campo, [string]$texto) {
    $t = $texto.Trim()
    if (-not $t) { return '' }
    switch ($campo) {
        'Computador'    { Padronizar-Computador $t }
        'Processador'   { Padronizar-Processador $t }
        'Memoria'       { Padronizar-Memoria $t }
        'Video'         { Padronizar-Video $t }
        'Armazenamento' { Padronizar-Armazenamento $t }
        'Fonte'         { ($t.Substring(0, 1).ToUpper() + $t.Substring(1)) -replace '\b(\d{3,4})\s*(?:w(?:atts?)?)?\b', '$1W' -replace '\batx\b', 'ATX' -replace '\bsfx\b', 'SFX' -replace '\btfx\b', 'TFX' }
        'Windows'       { $t -replace '^win(?:dows)?\s*(\d+)', 'Windows $1' -replace '\bpro\b', 'Pro' -replace '\bhome\b', 'Home' }
        'Gabinete'      { $t.Substring(0, 1).ToUpper() + $t.Substring(1) }
        default         { $t }
    }
}

# ---------------------------------------------------------------- documento

function Esc($s) { [Net.WebUtility]::HtmlEncode([string]$s) }
function V($s) { if ([string]::IsNullOrWhiteSpace($s)) { '<span class="vazio">Não informado</span>' } else { Esc $s } }
function Plural($n) { if ($n -eq 1) { '1 computador' } else { "$n computadores" } }

$Estilo = @'
@page { size: A4; margin: 15mm 0 17mm;
  @bottom-left { content: "Inventário de computadores"; padding-left: 16mm; font: 8pt "Segoe UI", sans-serif; color: #6b727a; }
  @bottom-right { content: counter(page) " de " counter(pages); padding-right: 16mm; font: 8pt "Segoe UI", sans-serif; color: #6b727a; } }
@page :first { margin-top: 0; }
* { box-sizing: border-box; }
html { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body { margin: 0; font: 10pt/1.45 "Segoe UI", "Open Sans", sans-serif; color: #16181b; }
h1, h2, h3, p, dl, dd { margin: 0; }
h1, h2, h3 { font-family: Bahnschrift, "Segoe UI", sans-serif; font-weight: 600; }
header { background: #000; color: #fff; padding: 13mm 16mm 9mm; border-bottom: 1.4mm solid #1f6ae0; }
header img { display: block; width: 58mm; margin-bottom: 12mm; }
header p { font-size: 12pt; color: #b4bac1; }
header h1 { font-size: 27pt; line-height: 1.12; margin-top: 1mm; text-wrap: balance; }
.dados { display: flex; gap: 14mm; margin-top: 7mm; }
.dados dt { font-size: 8.5pt; color: #b4bac1; } .dados dd { font-size: 11pt; font-weight: 600; }
main { padding: 0 16mm; }
h2 { font-size: 15pt; margin: 10mm 0 3mm; break-after: avoid; }
h2 small { font: 10pt "Segoe UI", sans-serif; color: #6b727a; margin-left: 2mm; }
table { width: 100%; border-collapse: collapse; font-size: 9pt; }
thead { display: table-header-group; } tr { break-inside: avoid; }
th { text-align: left; font-weight: 600; border-bottom: 1.2pt solid #000; padding: 1.6mm 2mm; }
td { border-bottom: .5pt solid #d9dce0; padding: 1.9mm 2mm; vertical-align: top; }
th:first-child, td:first-child { padding-left: 0; }
.num { white-space: nowrap; font-variant-numeric: tabular-nums; }
.setores { width: 120mm; } .setores td { vertical-align: middle; } .setores .num { text-align: right; width: 22mm; }
.barra { width: 58mm; } .barra i { display: block; height: 2.2mm; background: #1f6ae0; }
.setores tfoot td { font-weight: 600; border-bottom: 0; }
.fichas { break-before: page; } .fichas > h2:first-child { margin-top: 0; }
.grade { display: grid; grid-template-columns: 1fr 1fr; gap: 5mm 6mm; margin-bottom: 8mm; }
.ficha { border: .75pt solid #000; border-radius: 1.4mm; overflow: hidden; break-inside: avoid; }
.ficha .topo { display: flex; justify-content: space-between; align-items: baseline; gap: 4mm; background: #000; color: #fff; padding: 2.4mm 4mm; }
.ficha h3 { font-size: 14pt; overflow-wrap: anywhere; } .ficha .os { font-size: 9.5pt; white-space: nowrap; }
.ficha dl { padding: 1.4mm 4mm 2mm; }
.ficha dl div { display: grid; grid-template-columns: 31mm 1fr; padding: 1.1mm 0; }
.ficha dl div + div { border-top: .5pt solid #e4e6e9; }
.ficha dt { font-size: 9pt; color: #6b727a; } .ficha dd { font-size: 9.5pt; overflow-wrap: anywhere; }
.ficha dl .obs { display: block; } .obs dd { white-space: pre-line; }
.alerta { color: #1f6ae0; font-size: 1.3em; line-height: 1; margin-left: 1.2mm; } .legenda { font-size: 9pt; color: #6b727a; margin: -1mm 0 2mm; } .legenda .alerta { margin: 0 .6mm 0 0; }
.vazio { color: #6b727a; font-style: italic; }
@media screen { body { max-width: 210mm; margin: 0 auto; } }
'@

# Peças que o PDF marca com "!": pouca memória, só HD (sem SSD) e Windows que a Microsoft não atualiza mais.
function Precisa-Upgrade([string]$campo, [string]$valor) {
    switch ($campo) {
        'Memoria' {
            $gb = 0
            foreach ($m in [regex]::Matches($valor, '(?i)(?:(\d+)\s*x\s*)?(\d+)\s*(GB|MB)')) {
                $gb += $(if ($m.Groups[1].Success) { [int]$m.Groups[1].Value } else { 1 }) * [int]$m.Groups[2].Value / $(if ($m.Groups[3].Value -eq 'MB') { 1024 } else { 1 })
            }
            $gb -gt 0 -and $gb -lt $MemoriaMinima
        }
        'Armazenamento' { $valor -match '\bHDD?\b' -and $valor -notmatch 'SSD|NVMe|M\.2|eMMC' }
        'Windows'       { $valor -match 'Windows\s*(?:XP|Vista|7|8|10)\b' }
        default         { $false }
    }
}
$Alerta = '<b class=alerta aria-label="Upgrade recomendado">!</b>'
function Valor($pc, $campo) { "$(V $pc.$campo)$(if (Precisa-Upgrade $campo $pc.$campo) { $Alerta })" }

function Montar-Documento($dados, [switch]$Assistencia) {
    $titulo = 'Inventário de computadores'
    $campos = [ordered]@{}; foreach ($k in $Especificacoes.Keys) { $campos[$k] = $Especificacoes[$k] }
    $campos.Lancamento = 'Lançamento'   # o nome inteiro quebra em duas linhas
    if (-not $Assistencia) { $campos.Remove('Tecnico') } else {
        $titulo = 'Inventário para uso interno da assistência'
        foreach ($k in $SoAssistencia.Keys) { $campos[$k] = $SoAssistencia[$k] }
    }
    $pcs = @(Ordenar-Computadores $dados.Computadores)
    $setores = @($pcs | Group-Object { ([string]$_.Setor).Trim() } | Sort-Object { Chave-Ordem $_.Name })
    $nomeSetor = { param($n) if ($n) { Esc $n } else { 'Setor não informado' } }

    $maior = ($setores | Measure-Object Count -Maximum).Maximum
    $linhasSetor = foreach ($s in $setores) { "<tr><td>$(& $nomeSetor $s.Name)</td><td class=barra><i style=`"width:$([int](100 * $s.Count / $maior))%`"></i></td><td class=num>$($s.Count)</td></tr>" }
    $linhasGeral = foreach ($p in $pcs) {
        "<tr><td class=num>$(V $p.OS)</td><td class=num><b>$(V $p.Computador)</b></td><td>$(V $p.Setor)</td><td>$(V $p.Processador)</td><td>$(Valor $p 'Memoria')</td><td>$(Valor $p 'Armazenamento')</td></tr>"
    }
    $fichas = foreach ($s in $setores) {
        "<h2>$(& $nomeSetor $s.Name) <small>$(Plural $s.Count)</small></h2><div class=grade>"
        foreach ($p in $s.Group) {
            # Campo opcional em branco não sai para o cliente; para a assistência, sim, porque mostra o que falta levantar.
            $itens = foreach ($k in $campos.Keys) { if (-not $Assistencia -and -not $Obrigatorios.Contains($k) -and [string]::IsNullOrWhiteSpace($p.$k)) { continue }; "<div><dt>$($campos[$k])</dt><dd>$(Valor $p $k)</dd></div>" }
            if (-not [string]::IsNullOrWhiteSpace($p.Observacoes)) { $itens = @($itens) + "<div class=obs><dt>Observações e Serviços realizados</dt><dd>$(Esc $p.Observacoes)</dd></div>" }
            "<section class=ficha><div class=topo><h3>$(V $p.Computador)</h3><span class=os>OS $(V $p.OS)</span></div><dl>$($itens -join '')</dl></section>"
        }
        '</div>'
    }
    $legenda = if ("$linhasGeral$fichas".Contains($Alerta)) { "<p class=legenda>$Alerta Upgrade recomendado</p>" }
    $logo = if (Test-Path -LiteralPath $ArquivoLogo) { "<img alt=`"$(Esc $Empresa)`" src=`"data:image/png;base64,$([Convert]::ToBase64String([IO.File]::ReadAllBytes($ArquivoLogo)))`">" }
@"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>$titulo - $(Esc $dados.Cliente)</title><style>$($Estilo.Replace('content: "Inventário de computadores"', "content: `"$titulo`""))</style></head><body>
<header>$logo<p>$titulo</p><h1>$(Esc $dados.Cliente)</h1>
<dl class=dados><div><dt>Data</dt><dd>$((Get-Date).ToString('dd/MM/yyyy'))</dd></div><div><dt>Total</dt><dd>$(Plural $pcs.Count)</dd></div><div><dt>Elaborado por</dt><dd>$(Esc $Empresa)</dd></div></dl></header>
<main><h2>Computadores por setor</h2>
<table class=setores><thead><tr><th>Setor</th><th></th><th class=num>Quantidade</th></tr></thead><tbody>$($linhasSetor -join '')</tbody><tfoot><tr><td>Total</td><td></td><td class=num>$($pcs.Count)</td></tr></tfoot></table>
<h2>Relação geral</h2>$legenda
<table><thead><tr><th>OS</th><th>Computador</th><th>Setor</th><th>Processador</th><th>Memória RAM</th><th>Armazenamento</th></tr></thead><tbody>$($linhasGeral -join '')</tbody></table>
<div class=fichas>$($fichas -join '')</div></main>
</body></html>
"@
}

# Cada documento é um arquivo novo: "Inventario CLIENTE - 22-12-2026 - 1", depois "- 2"... A contagem recomeça a cada dia.
# Com a trava, dois computadores gerando juntos não pegam o mesmo número.
function Guardar-Documento($origem, $pastaDestino, $tipo, $cliente) { Com-Trava {
    [void](New-Item -ItemType Directory -Force $pastaDestino)
    $limpo   = ($cliente -replace '[^\p{L}\p{Nd} ._-]', ' ' -replace '\s+', ' ').Trim()
    $nome    = "$("$tipo $limpo".Trim()) - $(Get-Date -Format 'dd-MM-yyyy') - "
    $maior   = (Get-ChildItem -LiteralPath $pastaDestino -File | ForEach-Object { if ($_.BaseName -match "^$([regex]::Escape($nome))(\d+)$") { [int]$Matches[1] } } | Measure-Object -Maximum).Maximum
    $destino = Join-Path $pastaDestino "$nome$($maior + 1)$([IO.Path]::GetExtension($origem))"
    try { [IO.File]::Copy($origem, $destino, $false) }   # $false: nunca escreve por cima de um documento já gerado
    catch { throw "Não consegui gravar `"$destino`". Confira se há espaço e permissão na pasta $(Split-Path -Leaf $pastaDestino) e tente de novo." }
    $destino
} }

# Um .xlsx é um zip com alguns XML. Montado aqui, não precisa do Excel instalado.
function Gerar-Planilha($dados) {
    $campos = [ordered]@{ OS = 'OS'; Computador = 'Computador'; Setor = 'Setor' }
    foreach ($k in $Especificacoes.Keys) { if ($k -ne 'Tecnico') { $campos[$k] = $Especificacoes[$k] } }
    $campos.Upgrade = 'Upgrade recomendado'; $campos.Observacoes = 'Observações e Serviços realizados'
    $larguras = @{}; foreach ($k in $campos.Keys) { $larguras[$k] = $campos[$k].Length }
    $celula = { param($valor, $estilo)
        if ($valor -match '^(?:0|[1-9]\d{0,14})$') { return "<c s=`"$estilo`"><v>$valor</v></c>" }
        $texto = [Security.SecurityElement]::Escape(($valor -replace '\r\n?', "`n" -replace '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', ''))
        "<c s=`"$estilo`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$texto</t></is></c>"
    }
    $pcs = @(Ordenar-Computadores $dados.Computadores)
    $linhas = foreach ($p in $pcs) {
        $altura = 1
        $celulas = foreach ($k in $campos.Keys) {
            $valor = if ($k -eq 'Upgrade') { @('Memoria','Armazenamento','Windows' | Where-Object { Precisa-Upgrade $_ $p.$_ } | ForEach-Object { $Especificacoes[$_] }) -join ', ' } else { [string]$p.$k }
            $quebras = 0
            foreach ($trecho in $valor -split "`n") {
                if ($trecho.Length -gt $larguras[$k]) { $larguras[$k] = $trecho.Length }
                $quebras += [math]::Max(1, [math]::Ceiling($trecho.Length / 44))   # a coluna para de crescer em 48; daí em diante o texto quebra
            }
            if ($quebras -gt $altura) { $altura = $quebras }
            & $celula $valor $(if ($k -eq 'Upgrade') { 3 } else { 2 })
        }
        "<row ht=`"$([math]::Min(400, 18 * $altura + 6))`" customHeight=`"1`">$($celulas -join '')</row>"
    }
    $i = 0; $colunas = foreach ($k in $campos.Keys) { $i++; "<col min=`"$i`" max=`"$i`" width=`"$([math]::Min(48, $larguras[$k] + 5))`" customWidth=`"1`"/>" }
    $area = "A1:$([char](64 + $campos.Count))$($pcs.Count + 1)"
    $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'; $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $pac = 'http://schemas.openxmlformats.org/package/2006'
    $tipo = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
    $partes = [ordered]@{
        '[Content_Types].xml' = "<Types xmlns=`"$pac/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"$tipo.sheet.main+xml`"/><Override PartName=`"/xl/worksheets/sheet1.xml`" ContentType=`"$tipo.worksheet+xml`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"$tipo.styles+xml`"/></Types>"
        '_rels/.rels' = "<Relationships xmlns=`"$pac/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
        'xl/workbook.xml' = "<workbook xmlns=`"$ns`" xmlns:r=`"$rel`"><sheets><sheet name=`"Inventário`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels' = "<Relationships xmlns=`"$pac/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/worksheet`" Target=`"worksheets/sheet1.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
        'xl/styles.xml' = "<styleSheet xmlns=`"$ns`"><fonts count=`"3`"><font><sz val=`"11`"/><name val=`"Segoe UI`"/></font><font><b/><sz val=`"11`"/><color rgb=`"FFFFFFFF`"/><name val=`"Segoe UI`"/></font><font><b/><sz val=`"11`"/><color rgb=`"FF1F6AE0`"/><name val=`"Segoe UI`"/></font></fonts><fills count=`"3`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill><fill><patternFill patternType=`"solid`"><fgColor rgb=`"FF000000`"/></patternFill></fill></fills><borders count=`"2`"><border/><border><left/><right/><top/><bottom style=`"thin`"><color rgb=`"FFD5D9DD`"/></bottom></border></borders><cellStyleXfs count=`"1`"><xf/></cellStyleXfs><cellXfs count=`"4`"><xf/><xf fontId=`"1`" fillId=`"2`" applyFont=`"1`" applyFill=`"1`" applyAlignment=`"1`"><alignment horizontal=`"left`" vertical=`"center`"/></xf><xf borderId=`"1`" applyBorder=`"1`" applyAlignment=`"1`"><alignment horizontal=`"left`" vertical=`"center`" wrapText=`"1`"/></xf><xf fontId=`"2`" borderId=`"1`" applyFont=`"1`" applyBorder=`"1`" applyAlignment=`"1`"><alignment horizontal=`"left`" vertical=`"center`" wrapText=`"1`"/></xf></cellXfs></styleSheet>"
        'xl/worksheets/sheet1.xml' = "<worksheet xmlns=`"$ns`"><sheetViews><sheetView showGridLines=`"0`" workbookViewId=`"0`"><pane ySplit=`"1`" topLeftCell=`"A2`" activePane=`"bottomLeft`" state=`"frozen`"/></sheetView></sheetViews><cols>$($colunas -join '')</cols><sheetData><row ht=`"24`" customHeight=`"1`">$(@($campos.Values | ForEach-Object { & $celula $_ 1 }) -join '')</row>$($linhas -join '')</sheetData><autoFilter ref=`"$area`"/><pageSetup paperSize=`"9`" orientation=`"landscape`"/></worksheet>"
    }
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $temp = Join-Path ([IO.Path]::GetTempPath()) "inventario_$([guid]::NewGuid().ToString('N')).xlsx"
    try {
        $zip = [IO.Compression.ZipFile]::Open($temp, 'Create')
        try {
            foreach ($nomeParte in $partes.Keys) {
                $saida = New-Object IO.StreamWriter $zip.CreateEntry($nomeParte).Open()
                try { $saida.Write($xml + $partes[$nomeParte]) } finally { $saida.Dispose() }
            }
        } finally { $zip.Dispose() }
        Guardar-Documento $temp $PastaPlanilhas 'Inventario' $dados.Cliente
    } finally { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
}

function Gerar-Documento($dados, [switch]$Assistencia) {
    # Devolve o caminho do PDF; se não houver Edge/Chrome utilizável, devolve o do HTML.
    $temp  = Join-Path ([IO.Path]::GetTempPath()) ('inventario_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory $temp | Out-Null
    try {
        $html = Join-Path $temp 'inventario.html'
        $pdf  = Join-Path $temp 'inventario.pdf'
        [IO.File]::WriteAllText($html, (Montar-Documento $dados -Assistencia:$Assistencia), (New-Object Text.UTF8Encoding $true))
        $navegador = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
                       "$env:ProgramFiles\Google\Chrome\Application\chrome.exe") |
                     Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
        if ($navegador) {
            # Perfil próprio: sem isso, um Edge já aberto engole o comando e nenhum PDF sai.
            $argumentos = "--headless --disable-gpu --no-first-run --no-pdf-header-footer --user-data-dir=`"$temp\perfil`" --print-to-pdf=`"$pdf`" `"$(([Uri]$html).AbsoluteUri)`""
            $proc = Start-Process -FilePath $navegador -ArgumentList $argumentos -PassThru
            if (-not $proc.WaitForExit(60000)) { try { $proc.Kill() } catch { } }
            for ($i = 0; $i -lt 20 -and -not (Test-Path -LiteralPath $pdf); $i++) { Start-Sleep -Milliseconds 250 }
        }
        $origem = if (Test-Path -LiteralPath $pdf) { $pdf } else { $html }
        Guardar-Documento $origem $PastaPdfs $(if ($Assistencia) { 'Assistencia' } else { 'Inventario' }) $dados.Cliente
    } finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}

if ($SemJanela) { return }

# ---------------------------------------------------------------- janela

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Inventário de computadores" Width="1420" Height="700" MinWidth="960" MinHeight="560"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Background="#1B1D20" Foreground="#F1F3F5" UseLayoutRounding="True">
  <Window.Icon>
    <DrawingImage><DrawingImage.Drawing><DrawingGroup>
      <GeometryDrawing Brush="#1F6AE0" Geometry="M7,0 H25 A7,7 0 0 1 32,7 V25 A7,7 0 0 1 25,32 H7 A7,7 0 0 1 0,25 V7 A7,7 0 0 1 7,0 Z"/>
      <GeometryDrawing Brush="White" Geometry="M7,6 H25 A2,2 0 0 1 27,8 V20 A2,2 0 0 1 25,22 H7 A2,2 0 0 1 5,20 V8 A2,2 0 0 1 7,6 Z M13,22 H19 V24.5 H22 V27 H10 V24.5 H13 Z"/>
      <GeometryDrawing Geometry="M11,14 L14.8,17.6 L21.5,10.4"><GeometryDrawing.Pen><Pen Brush="#1F6AE0" Thickness="3" StartLineCap="Round" EndLineCap="Round" LineJoin="Round"/></GeometryDrawing.Pen></GeometryDrawing>
    </DrawingGroup></DrawingImage.Drawing></DrawingImage>
  </Window.Icon>
  <!-- Troca a barra do Windows pela nossa, mantendo arrastar, redimensionar e duplo clique para maximizar -->
  <WindowChrome.WindowChrome><WindowChrome CaptionHeight="38" ResizeBorderThickness="6" GlassFrameThickness="0,1,0,0" CornerRadius="0" UseAeroCaptionButtons="False"/></WindowChrome.WindowChrome>
  <Window.Resources>
    <SolidColorBrush x:Key="Painel" Color="#25282C"/>
    <SolidColorBrush x:Key="Campo" Color="#1B1D20"/>
    <SolidColorBrush x:Key="Linha" Color="#434950"/>
    <SolidColorBrush x:Key="Texto" Color="#F1F3F5"/>
    <SolidColorBrush x:Key="Suave" Color="#A9B0B8"/>
    <SolidColorBrush x:Key="Azul" Color="#1F6AE0"/>
    <SolidColorBrush x:Key="Foco" Color="#6AA5FF"/>

    <!-- Aviso de salvamento: sobe no canto, espera e some. A linha salva acende em azul e volta ao normal. -->
    <Storyboard x:Key="MostrarToast">
      <DoubleAnimationUsingKeyFrames Storyboard.TargetName="Toast" Storyboard.TargetProperty="Opacity"><EasingDoubleKeyFrame KeyTime="0:0:0" Value="0"/><EasingDoubleKeyFrame KeyTime="0:0:0.2" Value="1"/><EasingDoubleKeyFrame KeyTime="0:0:3" Value="1"/><EasingDoubleKeyFrame KeyTime="0:0:3.4" Value="0"/></DoubleAnimationUsingKeyFrames>
      <DoubleAnimation Storyboard.TargetName="Toast" Storyboard.TargetProperty="(UIElement.RenderTransform).(TranslateTransform.Y)" From="16" To="0" Duration="0:0:0.25"><DoubleAnimation.EasingFunction><CubicEase EasingMode="EaseOut"/></DoubleAnimation.EasingFunction></DoubleAnimation>
    </Storyboard>
    <!-- Linha clicada na lista: o azul corre da esquerda para a direita, a barra cresce e o texto encosta no lugar -->
    <Storyboard x:Key="AbrirLinha" FillBehavior="Stop">
      <DoubleAnimation Storyboard.TargetName="fundo" Storyboard.TargetProperty="(UIElement.RenderTransform).(ScaleTransform.ScaleX)" From="0" Duration="0:0:0.35"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
      <DoubleAnimation Storyboard.TargetName="barra" Storyboard.TargetProperty="(UIElement.RenderTransform).(ScaleTransform.ScaleY)" From="0" Duration="0:0:0.35"><DoubleAnimation.EasingFunction><BackEase Amplitude="0.6"/></DoubleAnimation.EasingFunction></DoubleAnimation>
      <DoubleAnimation Storyboard.TargetName="celulas" Storyboard.TargetProperty="(UIElement.RenderTransform).(TranslateTransform.X)" From="-10" Duration="0:0:0.35"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
    </Storyboard>
    <Storyboard x:Key="AcenderLinha"><ColorAnimation Storyboard.TargetProperty="(Control.Background).(SolidColorBrush.Color)" From="#1F6AE0" To="#001F6AE0" Duration="0:0:1.6" FillBehavior="Stop"/></Storyboard>

    <Style x:Key="Rotulo" TargetType="TextBlock"><Setter Property="Foreground" Value="{StaticResource Suave}"/><Setter Property="FontSize" Value="11"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Margin" Value="0,0,0,3"/>
      <Style.Triggers><DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=StackPanel}}" Value="True"><Setter Property="Foreground" Value="{StaticResource Foco}"/></DataTrigger></Style.Triggers>
    </Style>
    <Style x:Key="Titulo" TargetType="TextBlock"><Setter Property="FontFamily" Value="Bahnschrift, Segoe UI"/><Setter Property="FontSize" Value="18"/><Setter Property="VerticalAlignment" Value="Center"/></Style>

    <!-- Divisão da ficha: ícone (Tag), nome e uma linha fina até a borda -->
    <Style x:Key="Secao" TargetType="ContentControl">
      <Setter Property="Focusable" Value="False"/><Setter Property="Margin" Value="0,2,0,6"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContentControl">
        <DockPanel>
          <TextBlock Text="{TemplateBinding Tag}" FontFamily="Segoe MDL2 Assets" FontSize="13" Foreground="{StaticResource Foco}" VerticalAlignment="Center" Margin="0,0,8,0"/>
          <TextBlock Text="{TemplateBinding Content}" FontFamily="Bahnschrift, Segoe UI" FontSize="14" VerticalAlignment="Center" Margin="0,0,10,0"/>
          <Rectangle Height="1" Fill="#1CFFFFFF" VerticalAlignment="Center"/>
        </DockPanel>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <!-- Botões: ao passar o mouse, um véu da cor do texto aparece por cima do fundo -->
    <Style TargetType="Button">
      <Setter Property="Foreground" Value="{StaticResource Texto}"/>
      <Setter Property="Background" Value="#33383E"/>
      <Setter Property="BorderBrush" Value="{StaticResource Linha}"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="borda" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4">
            <Grid>
              <Border x:Name="veu" Background="{TemplateBinding Foreground}" Opacity="0" CornerRadius="3"/>
              <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Grid>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True">
              <Trigger.EnterActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="veu" Storyboard.TargetProperty="Opacity" To="0.18" Duration="0:0:0.12"/></Storyboard></BeginStoryboard></Trigger.EnterActions>
              <Trigger.ExitActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="veu" Storyboard.TargetProperty="Opacity" To="0" Duration="0:0:0.15"/></Storyboard></BeginStoryboard></Trigger.ExitActions>
            </Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="borda" Property="BorderBrush" Value="{StaticResource Foco}"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="borda" Property="Opacity" Value="0.75"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
      <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger></Style.Triggers>
    </Style>
    <Style x:Key="Principal" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="{StaticResource Azul}"/><Setter Property="BorderBrush" Value="{StaticResource Azul}"/><Setter Property="Foreground" Value="White"/><Setter Property="FontWeight" Value="SemiBold"/></Style>
    <!-- "Ler este computador" só fica desativado durante a leitura: cinza, com o arco girando -->
    <Style x:Key="Leitura" TargetType="Button" BasedOn="{StaticResource Principal}">
      <Setter Property="ContentTemplate"><Setter.Value><DataTemplate>
        <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE7F4;" FontFamily="Segoe MDL2 Assets" FontSize="16" FontWeight="Normal" VerticalAlignment="Center" Margin="0,0,10,0"/><TextBlock Text="{Binding}" VerticalAlignment="Center"/></StackPanel>
      </DataTemplate></Setter.Value></Setter>
      <Style.Triggers><Trigger Property="IsEnabled" Value="False">
        <Setter Property="Opacity" Value="1"/><Setter Property="Background" Value="#4D545C"/><Setter Property="BorderBrush" Value="#4D545C"/>
        <Setter Property="AutomationProperties.Name" Value="Lendo computador..."/>
        <Setter Property="ContentTemplate"><Setter.Value><DataTemplate>
          <StackPanel Orientation="Horizontal">
            <Path Width="16" Height="16" Margin="0,0,10,0" VerticalAlignment="Center" Data="M8,1 A7,7 0 1 1 1,8" Stroke="White" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" RenderTransformOrigin="0.5,0.5">
              <Path.RenderTransform><RotateTransform/></Path.RenderTransform>
              <Path.Triggers><EventTrigger RoutedEvent="Loaded"><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetProperty="RenderTransform.Angle" From="0" To="360" Duration="0:0:0.9" RepeatBehavior="Forever"/></Storyboard></BeginStoryboard></EventTrigger></Path.Triggers>
            </Path>
            <TextBlock Text="Lendo computador..." VerticalAlignment="Center"/>
          </StackPanel>
        </DataTemplate></Setter.Value></Setter>
      </Trigger></Style.Triggers>
    </Style>
    <Style x:Key="Claro" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="{StaticResource Texto}"/><Setter Property="BorderBrush" Value="{StaticResource Texto}"/><Setter Property="Foreground" Value="#1B1D20"/><Setter Property="FontWeight" Value="SemiBold"/></Style>
    <Style x:Key="Perigo" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Foreground" Value="#FF9A91"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="#8A4A46"/>
      <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="#FF9A91"/></Trigger></Style.Triggers>
    </Style>
    <!-- Resumo de upgrades: clicado, a lista mostra só esses -->
    <Style x:Key="Filtro" TargetType="ToggleButton">
      <Setter Property="Foreground" Value="{StaticResource Foco}"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderBrush" Value="{StaticResource Linha}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="ToolTip" Value="Mostrar só estes na lista"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="13" Padding="12,4">
            <StackPanel Orientation="Horizontal">
              <ContentPresenter VerticalAlignment="Center"/>
              <TextBlock x:Name="fechar" Text="&#xE711;" FontFamily="Segoe MDL2 Assets" FontSize="9" Margin="8,1,0,0" VerticalAlignment="Center" Visibility="Collapsed"/>
            </StackPanel>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsChecked" Value="True"><Setter TargetName="fechar" Property="Visibility" Value="Visible"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{StaticResource Foco}"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{StaticResource Foco}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{StaticResource Azul}"/><Setter Property="Foreground" Value="White"/><Setter Property="ToolTip" Value="Mostrar todos de novo"/></Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="Icone" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="FontFamily" Value="Segoe MDL2 Assets"/><Setter Property="FontSize" Value="14"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="Padding" Value="7"/><Setter Property="Margin" Value="0"/></Style>

    <Style x:Key="Barra" TargetType="Button">
      <Setter Property="WindowChrome.IsHitTestVisibleInChrome" Value="True"/>
      <Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Width" Value="48"/>
      <Setter Property="FontFamily" Value="Segoe MDL2 Assets"/>
      <Setter Property="FontSize" Value="10"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="{StaticResource Suave}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#33383E"/><Setter Property="Foreground" Value="White"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="#4D545C"/></Trigger>
      </Style.Triggers>
    </Style>

    <!-- Campo selecionado: a linha azul nasce no meio e corre pelas bordas até as pontas; ao sair, some aos poucos -->
    <Style x:Key="Anel" TargetType="Border">
      <Setter Property="BorderBrush" Value="{StaticResource Foco}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="CornerRadius" Value="4"/>
      <Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Opacity" Value="0"/>
      <Setter Property="OpacityMask"><Setter.Value><LinearGradientBrush StartPoint="0,0" EndPoint="1,0">
        <GradientStop Color="Transparent" Offset="0.5"/><GradientStop Color="Black" Offset="0.5"/><GradientStop Color="Black" Offset="0.5"/><GradientStop Color="Transparent" Offset="0.5"/>
      </LinearGradientBrush></Setter.Value></Setter>
    </Style>
    <Storyboard x:Key="Acender" Storyboard.TargetName="anel">
      <DoubleAnimation Storyboard.TargetProperty="Opacity" To="1" Duration="0:0:0.06"/>
      <DoubleAnimation Storyboard.TargetProperty="OpacityMask.GradientStops[0].Offset" From="0.5" To="-0.2" Duration="0:0:0.3"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
      <DoubleAnimation Storyboard.TargetProperty="OpacityMask.GradientStops[1].Offset" From="0.5" To="0" Duration="0:0:0.3"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
      <DoubleAnimation Storyboard.TargetProperty="OpacityMask.GradientStops[2].Offset" From="0.5" To="1" Duration="0:0:0.3"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
      <DoubleAnimation Storyboard.TargetProperty="OpacityMask.GradientStops[3].Offset" From="0.5" To="1.2" Duration="0:0:0.3"><DoubleAnimation.EasingFunction><CubicEase/></DoubleAnimation.EasingFunction></DoubleAnimation>
    </Storyboard>
    <Storyboard x:Key="Apagar" Storyboard.TargetName="anel"><DoubleAnimation Storyboard.TargetProperty="Opacity" To="0" Duration="0:0:0.2"/></Storyboard>

    <Style TargetType="TextBox">
      <Setter Property="Foreground" Value="{StaticResource Texto}"/>
      <Setter Property="Background" Value="{StaticResource Campo}"/>
      <Setter Property="BorderBrush" Value="{StaticResource Linha}"/>
      <Setter Property="CaretBrush" Value="{StaticResource Texto}"/>
      <Setter Property="SelectionBrush" Value="{StaticResource Foco}"/>
      <Setter Property="Padding" Value="7,6"/>
      <Setter Property="Margin" Value="0,0,0,7"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Grid>
            <Border x:Name="borda" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4">
              <ScrollViewer x:Name="PART_ContentHost"/>
            </Border>
            <Border x:Name="anel" Style="{StaticResource Anel}"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="borda" Property="BorderBrush" Value="#7C858F"/></Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True">
              <Trigger.EnterActions><BeginStoryboard Storyboard="{StaticResource Acender}"/></Trigger.EnterActions>
              <Trigger.ExitActions><BeginStoryboard Storyboard="{StaticResource Apagar}"/></Trigger.ExitActions>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>

    <Style TargetType="ComboBoxItem">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Foreground" Value="{StaticResource Texto}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ComboBoxItem">
          <Border x:Name="fundo" Background="Transparent" Padding="9,6" CornerRadius="3"><ContentPresenter/></Border>
          <ControlTemplate.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter TargetName="fundo" Property="Background" Value="{StaticResource Azul}"/></Trigger></ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="IsEditable" Value="True"/>
      <Setter Property="IsTextSearchEnabled" Value="False"/>
      <Setter Property="StaysOpenOnEdit" Value="True"/>
      <Setter Property="MaxDropDownHeight" Value="280"/>
      <Setter Property="Foreground" Value="{StaticResource Texto}"/>
      <Setter Property="Margin" Value="0,0,0,7"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ComboBox">
          <Grid>
            <Border x:Name="borda" Background="{StaticResource Campo}" BorderBrush="{StaticResource Linha}" BorderThickness="1" CornerRadius="4"/>
            <TextBox x:Name="PART_EditableTextBox" Margin="1,1,29,1">
              <TextBox.Template><ControlTemplate TargetType="TextBox"><Border Background="Transparent"><ScrollViewer x:Name="PART_ContentHost"/></Border></ControlTemplate></TextBox.Template>
            </TextBox>
            <ToggleButton HorizontalAlignment="Right" Width="29" Focusable="False" ClickMode="Press" Cursor="Hand" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
              <ToggleButton.Template><ControlTemplate TargetType="ToggleButton">
                <Border Background="Transparent"><Path x:Name="seta" Data="M0,0 L4.5,4.5 L9,0" Stroke="{StaticResource Suave}" StrokeThickness="1.6" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="seta" Property="Stroke" Value="{StaticResource Texto}"/></Trigger></ControlTemplate.Triggers>
              </ControlTemplate></ToggleButton.Template>
            </ToggleButton>
            <Border x:Name="anel" Style="{StaticResource Anel}"/>
            <Popup x:Name="PART_Popup" Placement="Bottom" VerticalOffset="3" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade" IsOpen="{TemplateBinding IsDropDownOpen}">
              <Border Background="#2E3237" BorderBrush="#5B636C" BorderThickness="1" CornerRadius="4" Padding="3" MinWidth="{TemplateBinding ActualWidth}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                <ScrollViewer VerticalScrollBarVisibility="Auto"><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/></ScrollViewer>
              </Border>
            </Popup>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="borda" Property="BorderBrush" Value="#7C858F"/></Trigger>
            <Trigger Property="IsKeyboardFocusWithin" Value="True">
              <Trigger.EnterActions><BeginStoryboard Storyboard="{StaticResource Acender}"/></Trigger.EnterActions>
              <Trigger.ExitActions><BeginStoryboard Storyboard="{StaticResource Apagar}"/></Trigger.ExitActions>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>

    <Style x:Key="Trilho" TargetType="RepeatButton"><Setter Property="Focusable" Value="False"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter></Style>
    <Style x:Key="Puxador" TargetType="Thumb"><Setter Property="Template"><Setter.Value>
      <ControlTemplate TargetType="Thumb">
        <Border x:Name="b" Background="#4D545C" CornerRadius="3" Margin="2"/>
        <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#7C858F"/></Trigger></ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value></Setter></Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="11"/><Setter Property="MinWidth" Value="0"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ScrollBar">
          <Track x:Name="PART_Track" IsDirectionReversed="True">
            <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Trilho}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
            <Track.Thumb><Thumb Style="{StaticResource Puxador}"/></Track.Thumb>
            <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Trilho}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
          </Track>
        </ControlTemplate>
      </Setter.Value></Setter>
      <Style.Triggers><Trigger Property="Orientation" Value="Horizontal">
        <Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="11"/><Setter Property="MinHeight" Value="0"/>
        <Setter Property="Template"><Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Track x:Name="PART_Track">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Trilho}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
              <Track.Thumb><Thumb Style="{StaticResource Puxador}"/></Track.Thumb>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Trilho}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
            </Track>
          </ControlTemplate>
        </Setter.Value></Setter>
      </Trigger></Style.Triggers>
    </Style>

    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Foreground" Value="{StaticResource Suave}"/>
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="DataGridColumnHeader">
          <Grid>
            <Border Background="Transparent" BorderBrush="#5B636C" BorderThickness="0,0,0,1" Padding="10,9">
              <StackPanel Orientation="Horizontal"><ContentPresenter/><Path x:Name="ordem" Visibility="Collapsed" Margin="6,0,0,0" VerticalAlignment="Center" Fill="{StaticResource Foco}" Data="M0,4 L3.5,0 L7,4 Z"/></StackPanel>
            </Border>
            <Thumb x:Name="PART_RightHeaderGripper" HorizontalAlignment="Right" Width="6" Cursor="SizeWE"><Thumb.Template><ControlTemplate TargetType="Thumb"><Border Background="Transparent"/></ControlTemplate></Thumb.Template></Thumb>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{StaticResource Texto}"/></Trigger>
            <Trigger Property="SortDirection" Value="Ascending"><Setter TargetName="ordem" Property="Visibility" Value="Visible"/></Trigger>
            <Trigger Property="SortDirection" Value="Descending"><Setter TargetName="ordem" Property="Visibility" Value="Visible"/><Setter TargetName="ordem" Property="Data" Value="M0,0 L3.5,4 L7,0 Z"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="DataGridRow">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="DataGridRow">
          <Grid>
            <Rectangle Height="1" Fill="#16FFFFFF" Margin="10,0" VerticalAlignment="Bottom"/>
            <Border Background="{TemplateBinding Background}" CornerRadius="5"/>
            <Border x:Name="fundo" CornerRadius="5" Visibility="Collapsed">
              <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#24529C" Offset="0"/><GradientStop Color="#223756" Offset="1"/></LinearGradientBrush></Border.Background>
              <Border.RenderTransform><ScaleTransform/></Border.RenderTransform>
            </Border>
            <Border x:Name="barra" Width="3" CornerRadius="1.5" Margin="0,9" HorizontalAlignment="Left" Background="{StaticResource Foco}" Visibility="Collapsed" RenderTransformOrigin="0.5,0.5"><Border.RenderTransform><ScaleTransform/></Border.RenderTransform></Border>
            <DataGridCellsPresenter x:Name="celulas" ItemsPanel="{TemplateBinding ItemsPanel}"><DataGridCellsPresenter.RenderTransform><TranslateTransform/></DataGridCellsPresenter.RenderTransform></DataGridCellsPresenter>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsSelected" Value="True"><Setter TargetName="fundo" Property="Visibility" Value="Visible"/><Setter TargetName="barra" Property="Visibility" Value="Visible"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
      <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#30353B"/></Trigger></Style.Triggers>
    </Style>
    <Style TargetType="DataGridCell">
      <Setter Property="Foreground" Value="{StaticResource Texto}"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="DataGridCell">
          <Border Background="Transparent">
            <Grid>
              <Rectangle x:Name="divisa" Width="1" Fill="#1CFFFFFF" Margin="0,13" HorizontalAlignment="Left"/>
              <ContentPresenter Margin="10,0" VerticalAlignment="Center"/>
            </Grid>
          </Border>
          <ControlTemplate.Triggers><DataTrigger Binding="{Binding Column.DisplayIndex, RelativeSource={RelativeSource Self}}" Value="0"><Setter TargetName="divisa" Property="Visibility" Value="Collapsed"/></DataTrigger></ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="CelulaSuave" TargetType="DataGridCell" BasedOn="{StaticResource {x:Type DataGridCell}}">
      <Setter Property="Foreground" Value="{StaticResource Suave}"/>
      <Style.Triggers><Trigger Property="IsSelected" Value="True"><Setter Property="Foreground" Value="{StaticResource Texto}"/></Trigger></Style.Triggers>
    </Style>
    <Style x:Key="Celula" TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding Text, RelativeSource={RelativeSource Self}}"/></Style>
    <Style x:Key="CelulaDupla" TargetType="TextBlock" BasedOn="{StaticResource Celula}"><Setter Property="TextWrapping" Value="WrapWithOverflow"/><Setter Property="Margin" Value="0,5"/></Style>
    <Style TargetType="ToolTip"><Setter Property="Background" Value="#2E3237"/><Setter Property="Foreground" Value="{StaticResource Texto}"/><Setter Property="BorderBrush" Value="#5B636C"/></Style>
  </Window.Resources>
  <Border>
  <!-- Maximizada, a janela passa alguns pixels da borda da tela; esta folga compensa -->
  <Border.Style><Style TargetType="Border"><Style.Triggers><DataTrigger Binding="{Binding WindowState, RelativeSource={RelativeSource AncestorType=Window}}" Value="Maximized"><Setter Property="Padding" Value="8"/></DataTrigger></Style.Triggers></Style></Border.Style>
  <DockPanel>
    <DockPanel DockPanel.Dock="Top" Height="38" Background="Black">
      <Button x:Name="BarraFechar" DockPanel.Dock="Right" Content="&#xE8BB;" ToolTip="Fechar" AutomationProperties.Name="Fechar">
        <Button.Style><Style TargetType="Button" BasedOn="{StaticResource Barra}"><Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#C42B1C"/></Trigger></Style.Triggers></Style></Button.Style>
      </Button>
      <Button x:Name="BarraMaximizar" DockPanel.Dock="Right">
        <Button.Style><Style TargetType="Button" BasedOn="{StaticResource Barra}">
          <Setter Property="Content" Value="&#xE922;"/><Setter Property="ToolTip" Value="Tela cheia"/><Setter Property="AutomationProperties.Name" Value="Tela cheia"/>
          <Style.Triggers><DataTrigger Binding="{Binding WindowState, RelativeSource={RelativeSource AncestorType=Window}}" Value="Maximized"><Setter Property="Content" Value="&#xE923;"/><Setter Property="ToolTip" Value="Restaurar tamanho"/><Setter Property="AutomationProperties.Name" Value="Restaurar tamanho"/></DataTrigger></Style.Triggers>
        </Style></Button.Style>
      </Button>
      <Button x:Name="BarraMinimizar" DockPanel.Dock="Right" Style="{StaticResource Barra}" Content="&#xE921;" ToolTip="Minimizar" AutomationProperties.Name="Minimizar"/>
      <TextBlock Text="Inventário de computadores" FontFamily="Bahnschrift, Segoe UI" FontSize="14" Margin="20,0,0,0" VerticalAlignment="Center"/>
    </DockPanel>
    <Border DockPanel.Dock="Top" Background="Black" Padding="20,4,20,14">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Margin="40,0,0,0">
          <TextBlock Text="ELABORADO POR" Style="{StaticResource Rotulo}" Margin="0,0,0,8"/>
          <Image x:Name="Logo" Height="36" HorizontalAlignment="Left" RenderOptions.BitmapScalingMode="HighQuality"/>
          <TextBlock x:Name="Empresa" Style="{StaticResource Titulo}"/>
        </StackPanel>
        <StackPanel VerticalAlignment="Center"><TextBlock Text="CLIENTE" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Cliente" Margin="0" FontSize="15"/></StackPanel>
      </DockPanel>
    </Border>
    <Border DockPanel.Dock="Bottom" Padding="20,7,8,7" Background="{StaticResource Painel}">
      <DockPanel>
        <Button x:Name="BtnApagarTudo" DockPanel.Dock="Right" Style="{StaticResource Perigo}" Content="Apagar tudo" FontSize="11" Padding="9,3" Margin="12,0,0,0" VerticalAlignment="Center"/>
        <TextBlock x:Name="Status" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Suave}"/>
      </DockPanel>
    </Border>
    <Grid Margin="20,18,20,18">
      <Grid.ColumnDefinitions><ColumnDefinition Width="400"/><ColumnDefinition Width="28"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <Border Background="{StaticResource Painel}" CornerRadius="6" Padding="18,16,10,16">
        <DockPanel>
          <Button x:Name="BtnLer" DockPanel.Dock="Top" Style="{StaticResource Leitura}" Content="Ler este computador" FontSize="14" Padding="16,9" Margin="0,0,8,8"/>
          <Border DockPanel.Dock="Bottom" BorderBrush="#1CFFFFFF" BorderThickness="0,1,0,0" Margin="0,6,8,0" Padding="0,12,0,0">
            <DockPanel>
              <Button x:Name="BtnNovo" DockPanel.Dock="Right" Content="Limpar ficha" Margin="0"/>
              <Button x:Name="BtnSalvar" Style="{StaticResource Claro}" Content="Salvar computador"/>
            </DockPanel>
          </Border>
          <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
            <StackPanel Margin="0,0,8,0">
              <DockPanel Margin="0,0,0,8">
                <Border Width="3" CornerRadius="1.5" Margin="0,1,9,1" Background="{StaticResource Foco}"/>
                <TextBlock x:Name="Modo" Text="Nova ficha" Style="{StaticResource Titulo}" TextTrimming="CharacterEllipsis"/>
              </DockPanel>
              <UniformGrid Columns="2">
                <StackPanel Margin="0,0,6,0"><TextBlock Text="ORDEM DE SERVIÇO" Style="{StaticResource Rotulo}"/><TextBox x:Name="OS"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Text="COMPUTADOR" Style="{StaticResource Rotulo}"/><TextBox x:Name="Computador"/></StackPanel>
                <StackPanel Margin="0,0,6,0"><TextBlock Text="SETOR" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Setor"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Text="TÉCNICO" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Tecnico"/></StackPanel>
              </UniformGrid>
              <StackPanel><TextBlock Style="{StaticResource Rotulo}"><Run Text="UTILIZADO POR"/><Run Text=" (opcional)" FontWeight="Normal" Foreground="#8A929B"/></TextBlock><TextBox x:Name="Usuario" ToolTip="Nome de quem usa este computador na empresa"/></StackPanel>
              <ContentControl Style="{StaticResource Secao}" Tag="&#xE950;" Content="Peças"/>
              <UniformGrid Columns="2">
                <StackPanel Margin="0,0,6,0"><TextBlock Text="PROCESSADOR" Style="{StaticResource Rotulo}"/><TextBox x:Name="Processador"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Text="MEMÓRIA RAM" Style="{StaticResource Rotulo}"/><TextBox x:Name="Memoria"/></StackPanel>
                <StackPanel Margin="0,0,6,0"><TextBlock Text="LANÇAMENTO DO PROCESSADOR" Style="{StaticResource Rotulo}"/><TextBox x:Name="Lancamento"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Text="SOCKET DA PLACA-MÃE" Style="{StaticResource Rotulo}"/><TextBox x:Name="Socket"/></StackPanel>
              </UniformGrid>
              <StackPanel><TextBlock Text="PLACA DE VÍDEO" Style="{StaticResource Rotulo}"/><TextBox x:Name="Video"/></StackPanel>
              <StackPanel><TextBlock Text="ARMAZENAMENTO" Style="{StaticResource Rotulo}"/><TextBox x:Name="Armazenamento"/></StackPanel>
              <UniformGrid Columns="2">
                <StackPanel Margin="0,0,6,0"><TextBlock Text="FONTE" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Fonte"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Text="GABINETE" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Gabinete"/></StackPanel>
              </UniformGrid>
              <ContentControl Style="{StaticResource Secao}" Tag="&#xE946;" Content="Outras informações"/>
              <UniformGrid Columns="2">
                <StackPanel Margin="0,0,6,0"><TextBlock Text="VERSÃO DO WINDOWS" Style="{StaticResource Rotulo}"/><ComboBox x:Name="Windows"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Style="{StaticResource Rotulo}"><Run Text="Nº DO CLONE"/><Run Text=" (opcional)" FontWeight="Normal" Foreground="#8A929B"/></TextBlock><TextBox x:Name="Clones" ToolTip="Mais de um clone? Separe com vírgula."/></StackPanel>
                <StackPanel Margin="0,0,6,0"><TextBlock Style="{StaticResource Rotulo}"><Run Text="MARCA E MODELO"/><Run Text=" (opcional)" FontWeight="Normal" Foreground="#8A929B"/></TextBlock><TextBox x:Name="Modelo"/></StackPanel>
                <StackPanel Margin="6,0,0,0"><TextBlock Style="{StaticResource Rotulo}"><Run Text="Nº DE SÉRIE"/><Run Text=" (opcional)" FontWeight="Normal" Foreground="#8A929B"/></TextBlock><TextBox x:Name="Serie"/></StackPanel>
              </UniformGrid>
              <StackPanel><TextBlock Style="{StaticResource Rotulo}"><Run Text="OBSERVAÇÕES E SERVIÇOS REALIZADOS"/><Run Text=" (opcional)" FontWeight="Normal" Foreground="#8A929B"/></TextBlock><TextBox x:Name="Observacoes" TextWrapping="Wrap" AcceptsReturn="True" MinLines="2" Margin="0"/></StackPanel>
            </StackPanel>
          </ScrollViewer>
        </DockPanel>
      </Border>
      <DockPanel Grid.Column="2">
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,12">
          <Button x:Name="BtnPDF" DockPanel.Dock="Right" Style="{StaticResource Claro}" Content="Gerar PDF do cliente" Margin="0" VerticalAlignment="Center"/>
          <Button x:Name="BtnPDFAssistencia" DockPanel.Dock="Right" Content="Gerar PDF da assistência" ToolTip="Inclui marca e modelo, número de série e número do clone" Margin="12,0,8,0" VerticalAlignment="Center"/>
          <WrapPanel VerticalAlignment="Center">
            <TextBlock x:Name="Total" Style="{StaticResource Titulo}" FontSize="22" TextTrimming="CharacterEllipsis" Margin="0,0,14,0"/>
            <ToggleButton x:Name="FiltroUpgrade" Style="{StaticResource Filtro}" Visibility="Collapsed"/>
          </WrapPanel>
        </DockPanel>
        <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0" LastChildFill="False">
          <Button x:Name="BtnExcluir" Style="{StaticResource Perigo}" Content="Excluir selecionado"/>
          <Button x:Name="BtnExcel" DockPanel.Dock="Right" Content="Gerar Excel do cliente" FontSize="11" Padding="9,3" Margin="0" VerticalAlignment="Bottom"/>
        </DockPanel>
        <Border Background="{StaticResource Painel}" CornerRadius="6" Padding="8,4,8,8"><Grid>
          <DataGrid x:Name="Lista" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Single" HeadersVisibility="Column" CanUserResizeRows="False"
                    GridLinesVisibility="None" Background="Transparent" BorderThickness="0" MinRowHeight="44">
            <DataGrid.Columns>
              <DataGridTextColumn Header="OS" Binding="{Binding OS}" Width="62" FontFamily="Bahnschrift, Segoe UI" FontSize="14" CellStyle="{StaticResource CelulaSuave}" ElementStyle="{StaticResource Celula}"/>
              <DataGridTemplateColumn Header="COMPUTADOR" SortMemberPath="Computador" Width="1.95*" MinWidth="104">
                <DataGridTemplateColumn.CellTemplate><DataTemplate>
                  <DockPanel Background="Transparent">
                    <DockPanel.Style><Style TargetType="DockPanel"><Setter Property="ToolTip" Value="{Binding Upgrade}"/><Style.Triggers><DataTrigger Binding="{Binding Upgrade}" Value="{x:Null}"><Setter Property="ToolTip" Value="{Binding Computador}"/></DataTrigger></Style.Triggers></Style></DockPanel.Style>
                    <Grid Width="27" Margin="0,0,9,0">
                      <TextBlock Text="{Binding Icone}" FontFamily="Segoe MDL2 Assets" FontSize="19" Opacity="0.75" VerticalAlignment="Center"/>
                      <Border Width="14" Height="14" CornerRadius="7" Background="{StaticResource Azul}" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,-3,0,0">
                        <Border.Style><Style TargetType="Border"><Style.Triggers><DataTrigger Binding="{Binding Upgrade}" Value="{x:Null}"><Setter Property="Visibility" Value="Collapsed"/></DataTrigger></Style.Triggers></Style></Border.Style>
                        <TextBlock Text="!" FontSize="10" FontWeight="Black" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                      </Border>
                    </Grid>
                    <TextBlock Text="{Binding Computador}" FontFamily="Bahnschrift, Segoe UI" FontSize="15" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                  </DockPanel>
                </DataTemplate></DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
              <DataGridTextColumn Header="SETOR" Binding="{Binding Setor}" Width="1.02*" ElementStyle="{StaticResource Celula}"/>
              <DataGridTextColumn Header="PROCESSADOR" Binding="{Binding Processador}" Width="1.37*" ElementStyle="{StaticResource Celula}"/>
              <DataGridTextColumn Header="MEMÓRIA RAM" Binding="{Binding Memoria}" Width="1*" ElementStyle="{StaticResource CelulaDupla}"/>
              <DataGridTextColumn Header="ARMAZENAMENTO" Binding="{Binding Armazenamento}" Width="1.28*" ElementStyle="{StaticResource CelulaDupla}"/>
              <DataGridTextColumn Header="TÉCNICO" Binding="{Binding Tecnico}" Width="0.78*" CellStyle="{StaticResource CelulaSuave}" ElementStyle="{StaticResource Celula}"/>
              <DataGridTemplateColumn Width="52" CanUserResize="False">
                <DataGridTemplateColumn.CellTemplate><DataTemplate>
                  <Button Style="{StaticResource Icone}" Content="&#xE70F;" ToolTip="Editar" AutomationProperties.Name="{Binding Computador, StringFormat=Editar {0}}"/>
                </DataTemplate></DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
            </DataGrid.Columns>
          </DataGrid>
          <StackPanel IsHitTestVisible="False" HorizontalAlignment="Center" VerticalAlignment="Center" MaxWidth="360">
            <StackPanel.Style><Style TargetType="StackPanel"><Style.Triggers><DataTrigger Binding="{Binding HasItems, ElementName=Lista}" Value="True"><Setter Property="Visibility" Value="Collapsed"/></DataTrigger></Style.Triggers></Style></StackPanel.Style>
            <TextBlock Text="&#xE7F4;" FontFamily="Segoe MDL2 Assets" FontSize="52" Foreground="#5B636C" HorizontalAlignment="Center"/>
            <TextBlock Text="Nenhum computador salvo ainda" Style="{StaticResource Titulo}" HorizontalAlignment="Center" Margin="0,16,0,8"/>
            <TextBlock Text="Clique em &quot;Ler este computador&quot; para preencher a ficha com as peças deste PC. Depois complete o que faltar e salve." TextWrapping="Wrap" TextAlignment="Center" LineHeight="20" Foreground="{StaticResource Suave}"/>
          </StackPanel>
        </Grid></Border>
      </DockPanel>
      <Border x:Name="Toast" Grid.ColumnSpan="3" HorizontalAlignment="Right" VerticalAlignment="Bottom" IsHitTestVisible="False" Opacity="0" MaxWidth="420" Margin="0,0,0,40"
              Background="#33383E" BorderBrush="{StaticResource Foco}" BorderThickness="1" CornerRadius="6" Padding="14,12,20,12">
        <Border.RenderTransform><TranslateTransform Y="16"/></Border.RenderTransform>
        <Border.Effect><DropShadowEffect BlurRadius="18" ShadowDepth="4" Direction="270" Opacity="0.5"/></Border.Effect>
        <DockPanel>
          <Border Width="24" Height="24" CornerRadius="12" Background="{StaticResource Azul}" Margin="0,0,12,0"><TextBlock Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="12" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
          <TextBlock x:Name="ToastTexto" FontSize="14" FontWeight="SemiBold" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
        </DockPanel>
      </Border>
    </Grid>
  </DockPanel>
  </Border>
</Window>
'@

[xml]$xamlCaixa = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Inventário" SizeToContent="WidthAndHeight" WindowStyle="None" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="13" Background="#25282C" Foreground="#F1F3F5" UseLayoutRounding="True">
  <Border BorderBrush="#5B636C" BorderThickness="1">
  <StackPanel Margin="26,24,26,22" MinWidth="300">
    <TextBlock x:Name="Texto" MaxWidth="480" TextWrapping="Wrap" LineHeight="20" HorizontalAlignment="Left"/>
    <StackPanel x:Name="Botoes" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,22,-8,0"/>
  </StackPanel>
  </Border>
</Window>
'@

# Moldura escura. Em Windows que não aceita o pedido, o contorno fica claro e o resto funciona igual.
try { Add-Type -Namespace Inventario -Name Dwm -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr janela, int atributo, ref int valor, int tamanho);
[DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string nome);' } catch { }
# Sem um nome próprio, a barra de tarefas agrupa o programa com o PowerShell e usa o ícone dele.
try { [void][Inventario.Dwm]::SetCurrentProcessExplicitAppUserModelID('Tecnocheck.Inventario') } catch { }
function Abrir-Xaml([xml]$x) {
    $j = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $x))
    $j.Add_SourceInitialized({
        try { $sim = 1; [void][Inventario.Dwm]::DwmSetWindowAttribute((New-Object Windows.Interop.WindowInteropHelper $this).Handle, 20, [ref]$sim, 4) } catch { }
    })
    $j
}

$janela = Abrir-Xaml $xaml
$janela.Height = [math]::Min(1040, [Windows.SystemParameters]::WorkArea.Height)
$janela.Width  = [math]::Min(1420, [Windows.SystemParameters]::WorkArea.Width)
$ui = @{}
foreach ($n in 'Cliente','Empresa','Logo','Status','Toast','ToastTexto','Modo','Total','FiltroUpgrade','Lista','BtnLer','BtnSalvar','BtnNovo','BtnPDF','BtnPDFAssistencia','BtnExcel','BtnExcluir','BtnApagarTudo','BarraMinimizar','BarraMaximizar','BarraFechar',
               'OS','Computador','Setor','Tecnico','Usuario','Processador','Lancamento','Socket','Memoria','Video','Armazenamento','Fonte','Gabinete','Windows','Clones','Modelo','Serie','Observacoes') {
    $ui[$n] = $janela.FindName($n)
}
$Campos = 'OS','Computador','Setor','Tecnico','Usuario','Processador','Lancamento','Socket','Memoria','Video','Armazenamento','Fonte','Gabinete','Windows','Clones','Modelo','Serie','Observacoes'
$script:IdEditando = $null
$script:Atualizando = $false

# Caixa de mensagem no tema da janela (a do Windows é sempre clara). Fechar no X ou no Esc vale o último botão.
function Perguntar([string]$texto, $botoes = @('Yes','No'), $padrao = @($botoes)[0]) {
    $rotulos = @{ OK = 'OK'; Yes = 'Sim'; No = 'Não'; Cancel = 'Cancelar' }
    $botoes = @($botoes)
    $caixa = Abrir-Xaml $xamlCaixa
    $caixa.Resources.MergedDictionaries.Add($janela.Resources)
    if ($janela.IsVisible) { $caixa.Owner = $janela; $caixa.WindowStartupLocation = 'CenterOwner' }
    $caixa.FindName('Texto').Text = $texto
    $caixa.Tag = $botoes[-1]
    $caixa.Add_MouseLeftButtonDown({ $this.DragMove() })
    foreach ($b in $botoes) {
        $botao = New-Object Windows.Controls.Button -Property @{ Name = "Resposta$b"; Content = $rotulos[$b]; Tag = $b; MinWidth = 92; IsDefault = ($b -eq $padrao); IsCancel = ($b -eq $botoes[-1]) }
        if ($b -eq $padrao) { $botao.Style = $janela.Resources['Principal']; [Windows.Input.FocusManager]::SetFocusedElement($caixa, $botao) }
        $botao.Add_Click({ $j = [Windows.Window]::GetWindow($this); $j.Tag = $this.Tag; $j.Close() })
        [void]$caixa.FindName('Botoes').Children.Add($botao)
    }
    [void]$caixa.ShowDialog()
    [string]$caixa.Tag
}
function Avisar($texto) { [void](Perguntar $texto 'OK') }
function Tentar([scriptblock]$acao) {
    try { & $acao } catch { Avisar $_.Exception.GetBaseException().Message }
    finally { $janela.Cursor = $null }
}
function Mostrar-Ocupado($texto) {
    $ui.Status.Text = $texto
    $janela.Cursor = [Windows.Input.Cursors]::Wait
    # Deixa a janela se redesenhar antes do trabalho demorado
    $janela.Dispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::Background)
}

$Linhas = New-Object 'Collections.ObjectModel.ObservableCollection[object]'   # a mesma coleção sempre, para não perder a ordenação escolhida
$ui.Lista.ItemsSource = $Linhas
$ui.FiltroUpgrade.Add_Checked({ $ui.Lista.Items.Filter = [Predicate[object]]{ [bool]$args[0].Upgrade } })
$ui.FiltroUpgrade.Add_Unchecked({ $ui.Lista.Items.Filter = $null })
function Marca-Arquivo { "$ArquivoDados|$([IO.File]::GetLastWriteTimeUtc($ArquivoDados).Ticks)" }

function Atualizar-Lista {
    $dados = Com-Trava { Ler-Dados; $script:MarcaLida = Marca-Arquivo }
    $script:Atualizando = $true
    try {
        $novas = foreach ($p in (Ordenar-Computadores $dados.Computadores)) {
            $trocar = @('Memoria','Armazenamento','Windows' | Where-Object { Precisa-Upgrade $_ $p.$_ } | ForEach-Object { "$($Especificacoes[$_]): $($p.$_)" })
            [pscustomobject]@{ Icone = [string][char]$(if ($p.Gabinete -match 'notebook') { 0xE7F8 } else { 0xE7F4 }); Upgrade = $(if ($trocar) { "Upgrade recomendado`n$($trocar -join "`n")" } else { $null }); Id = $p.Id; OS = $p.OS; Computador = $p.Computador; Setor = $p.Setor; Processador = $p.Processador; Memoria = $p.Memoria; Armazenamento = $p.Armazenamento; Tecnico = $p.Tecnico }
        }
        $Linhas.Clear(); foreach ($l in $novas) { $Linhas.Add($l) }
        if ($script:IdEditando) { $ui.Lista.SelectedItem = $Linhas | Where-Object { $_.Id -eq $script:IdEditando } | Select-Object -First 1 }
        $ui.Total.Text = "$(Plural $dados.Computadores.Count) no inventário"
        $n = @($novas | Where-Object { $_.Upgrade }).Count
        $ui.FiltroUpgrade.Content = "$n para upgrade"
        $ui.FiltroUpgrade.Visibility = if ($n) { 'Visible' } else { 'Collapsed' }
        if (-not $n) { $ui.FiltroUpgrade.IsChecked = $false }
        $sugestoes = @{ Setor = @(); Tecnico = $Tecnicos; Fonte = @('ATX 200W','ATX 350W','ATX 500W'); Gabinete = @('Básico','Notebook')
                         Windows = @('Windows 11 Pro','Windows 11 Home','Windows 10 Pro','Windows 10 Home') }
        foreach ($c in $sugestoes.Keys) {
            if ($ui[$c].IsKeyboardFocusWithin) { continue }   # não mexe no campo em que a pessoa está digitando
            $texto = $ui[$c].Text
            $ui[$c].ItemsSource = @(@($dados.Computadores | ForEach-Object { $_.$c }) + $sugestoes[$c] | Where-Object { $_ } | Sort-Object -Unique)
            $ui[$c].Text = $texto
        }
    } finally { $script:Atualizando = $false }
    if ($script:Aviso) { $texto = $script:Aviso; $script:Aviso = $null; Avisar $texto }
}

# Lançamento e socket acompanham o processador: se ele muda, os dois mudam junto (ou ficam em branco, se não estiver na tabela).
function Completar-Processador([string]$socketLido) {
    $ui.Processador.Text = Padronizar 'Processador' $ui.Processador.Text
    if ($ui.Processador.Text -eq $script:ProcessadorConsultado) { return }
    $script:ProcessadorConsultado = $ui.Processador.Text
    $achado = Buscar-Processador $ui.Processador.Text
    $ui.Lancamento.Text = [string]$achado.Lancamento
    $ui.Socket.Text = if ($achado.Socket) { $achado.Socket } else { $socketLido }
}

# O setor vem do nome do computador (PC08-Civil). Se a pessoa trocar só o setor depois, vale o que ela escreveu.
function Completar-Setor {
    $ui.Computador.Text = Padronizar 'Computador' $ui.Computador.Text
    $mudou = $ui.Computador.Text -ne $script:NomeConsultado
    $script:NomeConsultado = $ui.Computador.Text
    $setor = Separar-Setor $ui.Computador.Text
    if (-not $setor -or ($ui.Setor.Text.Trim() -and -not $mudou)) { return }
    $conhecido = $ui.Setor.Items | Where-Object { (Sem-Acento $_) -eq (Sem-Acento $setor) } | Select-Object -Last 1   # em ordem alfabética, o acentuado vem depois
    $ui.Setor.Text = if ($conhecido) { $conhecido } else { $setor }
}

function Limpar-Ficha {
    $script:IdEditando = $null
    $script:NomeConsultado = ''
    $script:ProcessadorConsultado = ''
    foreach ($c in $Campos) { $ui[$c].Text = '' }
    $ui.Modo.Text = 'Nova ficha'
    $script:Atualizando = $true; $ui.Lista.SelectedItem = $null; $script:Atualizando = $false
}

# Passa a usar o cliente escrito no campo; se for novo, cria a pasta dele. Devolve $false se a pessoa desistiu.
function Trocar-Cliente {
    if ($script:Trocando) { return $false }
    $nome = ($ui.Cliente.Text -replace '\s+', ' ').Trim()
    if (-not $nome -or (Pasta-Cliente $nome) -eq (Pasta-Cliente $Cliente)) { $ui.Cliente.Text = $Cliente; return $true }
    $script:Trocando = $true
    try {
        $arquivo = Join-Path (Pasta-Cliente $nome) 'dados.json'
        $novo = -not ((Test-Path -LiteralPath $arquivo) -or (Test-Path -LiteralPath (Join-Path (Pasta-Cliente $nome) 'backups')))
        if ($novo -and (Perguntar "Criar um inventário novo para $nome?`n`nAs fichas de $Cliente continuam guardadas.") -ne 'Yes') { $ui.Cliente.Text = $Cliente; return $false }
        if ($script:IdEditando -and (Perguntar "Você está editando $($ui.Computador.Text), de $Cliente. Trocar de cliente descarta o que não foi salvo nessa ficha. Trocar mesmo assim?") -ne 'Yes') { $ui.Cliente.Text = $Cliente; return $false }
        $anterior = $Cliente
        try {
            Usar-Cliente $nome
            Com-Trava {
                $dados = Ler-Dados
                if (-not (Test-Path -LiteralPath $ArquivoDados)) { Gravar-Dados $dados }
                [IO.File]::SetLastWriteTimeUtc($ArquivoDados, [DateTime]::UtcNow)   # o próximo computador já abre neste cliente
                $script:Cliente = $dados.Cliente
            }
        } catch { Usar-Cliente $anterior; $ui.Cliente.Text = $anterior; throw }
        $vigia.Arquivo = $ArquivoDados
        if ($script:IdEditando) { Limpar-Ficha }
        $ui.FiltroUpgrade.IsChecked = $false
        $ui.Cliente.ItemsSource = @(@($ui.Cliente.ItemsSource) + $Cliente | Sort-Object -Unique)
        $ui.Cliente.Text = $Cliente
        Atualizar-Lista
        $ui.Status.Text = "Inventário de $Cliente aberto."
        $true
    } finally { $script:Trocando = $false }
}
# Depois do evento terminar: abrir uma pergunta no meio da troca de foco confunde o Windows.
function Agendar-Troca { [void]$janela.Dispatcher.BeginInvoke([Action]{ Tentar { [void](Trocar-Cliente) } }) }
$ui.Cliente.Add_DropDownClosed({ if ($this.Items.Contains($this.Text)) { Agendar-Troca } })
$ui.Cliente.Add_LostFocus({ if (-not $this.IsDropDownOpen -and -not $this.IsKeyboardFocusWithin) { Agendar-Troca } })
$ui.Cliente.Add_PreviewKeyDown({ if ($args[1].Key -eq 'Return') { $this.IsDropDownOpen = $false; Agendar-Troca } })

# Lista sempre em dia: um olheiro em segundo plano vê se outro computador mudou o arquivo. Se a rede cair, é ele que fica esperando, não a janela.
$vigia = [hashtable]::Synchronized(@{ Arquivo = $ArquivoDados; Marca = ''; Ligado = $true })
$olheiro = [PowerShell]::Create().AddScript({
    param($vigia)
    while ($vigia.Ligado) {
        $arquivo = $vigia.Arquivo
        # Sem a pasta, é a rede que caiu, não o inventário que foi apagado.
        if ([IO.Directory]::Exists([IO.Path]::GetDirectoryName($arquivo))) { $vigia.Marca = "$arquivo|$([IO.File]::GetLastWriteTimeUtc($arquivo).Ticks)" }
        Start-Sleep -Seconds 2
    }
}).AddArgument($vigia)
$atualizador = New-Object Windows.Threading.DispatcherTimer
$atualizador.Interval = [TimeSpan]::FromSeconds(1)
$atualizador.Add_Tick({
    $marca = $vigia.Marca
    if ($marca -eq $script:MarcaVista -or $script:Trava -or $script:Trocando -or -not $marca.StartsWith("$ArquivoDados|")) { return }
    foreach ($n in 'Setor','Tecnico','Fonte','Gabinete','Windows') { if ($ui[$n].IsDropDownOpen) { return } }
    $script:MarcaVista = $marca
    if ($marca -eq $script:MarcaLida) { return }
    try { Atualizar-Lista } catch { $ui.Status.Text = "Não consegui atualizar a lista: $($_.Exception.GetBaseException().Message)" }
})

$ui.BarraMinimizar.Add_Click({ $janela.WindowState = 'Minimized' })
$ui.BarraMaximizar.Add_Click({ $janela.WindowState = if ($janela.WindowState -eq 'Maximized') { 'Normal' } else { 'Maximized' } })
$ui.BarraFechar.Add_Click({ $janela.Close() })

# Ao sair do campo, mostra como o nome digitado vai ficar na lista e no PDF.
foreach ($n in 'Memoria','Video','Armazenamento') {
    $ui[$n].Add_LostKeyboardFocus({ Tentar { $this.Text = Padronizar $this.Name $this.Text } })
}
$ui.Processador.Add_LostKeyboardFocus({ Tentar { Completar-Processador } })
$ui.Computador.Add_LostKeyboardFocus({ Tentar { Completar-Setor } })

# Clicar no texto de um campo com opções já abre a lista, sem precisar da seta.
$script:MenuFechou = $false
foreach ($n in 'Cliente','Setor','Tecnico','Fonte','Gabinete','Windows') {
    $ui[$n].Add_PreviewMouseLeftButtonUp({
        if ($this.HasItems -and $this.Template.FindName('PART_EditableTextBox', $this).IsMouseOver) { $this.IsDropDownOpen = $true }
    })
    # Marca na lista o que está escrito. Sem isso, escolher de novo o mesmo item depois de limpar a ficha não faz nada.
    $ui[$n].Add_DropDownOpened({
        $texto = $this.Text; $this.SelectedIndex = $this.Items.IndexOf($texto); $this.Text = $texto
        $this.Template.FindName('PART_EditableTextBox', $this).SelectAll()
    })
    $ui[$n].Add_PreviewMouseLeftButtonDown({ $script:MenuFechou = $this.IsDropDownOpen -and $args[1].OriginalSource -eq $this })
}
# O Windows gasta o clique que fecha uma lista aberta; aqui ele é repassado ao botão ou campo clicado.
$janela.Add_PreviewMouseLeftButtonDown({ $script:MenuFechou = $false })
$janela.Add_PreviewMouseLeftButtonUp({
    if (-not $script:MenuFechou) { return }
    $script:MenuFechou = $false
    $alvo = $args[1].OriginalSource
    while ($alvo -is [Windows.Media.Visual] -and $alvo -isnot [Windows.Controls.Button] -and $alvo -isnot [Windows.Controls.TextBox]) { $alvo = [Windows.Media.VisualTreeHelper]::GetParent($alvo) }
    if ($alvo -is [Windows.Controls.TextBox]) { [void]$alvo.Focus() }
    elseif ($alvo -is [Windows.Controls.Button]) { $alvo.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
})

# A leitura roda em segundo plano, para a janela não travar e a animação do botão aparecer.
# Enquanto isso a ficha não pode ser salva nem trocada, senão o hardware cairia na ficha de outro computador.
function Travar-Janela([bool]$travar) {
    foreach ($n in 'Cliente','BtnLer','BtnSalvar','BtnNovo','BtnPDF','BtnPDFAssistencia','BtnExcel','BtnExcluir','BtnApagarTudo','Lista') { $ui[$n].IsEnabled = -not $travar }
}

$ui.BtnLer.Add_Click({ Tentar {
    if ($script:IdEditando) {
        $r = Perguntar "Você está editando $($ui.Computador.Text).`n`nSim = atualizar essa ficha com o hardware deste computador.`nNão = começar uma ficha nova." 'Yes','No','Cancel'
        if ($r -eq 'Cancel') { return }
        if ($r -eq 'No') { Limpar-Ficha }
    }
    $script:Leitura = [PowerShell]::Create().AddScript('param($programa) . $programa -SemJanela; Ler-Hardware').AddArgument($PSCommandPath)
    $script:Andamento = $script:Leitura.BeginInvoke()
    Travar-Janela $true
    $ui.Status.Text = 'Lendo o hardware deste computador. Você já pode preencher a OS e o técnico.'
    [void]$ui.OS.Focus()
    $relogio.Start()
} })

$relogio = New-Object Windows.Threading.DispatcherTimer
$relogio.Interval = [TimeSpan]::FromMilliseconds(100)
$relogio.Add_Tick({
    if (-not $script:Andamento.IsCompleted) { return }
    $relogio.Stop()
    Travar-Janela $false
    $ui.Status.Text = ''
    Tentar {
        try { $hw = @($script:Leitura.EndInvoke($script:Andamento))[0] } finally { $script:Leitura.Dispose() }
        foreach ($k in $hw.Keys) { if ($hw[$k]) { $ui[$k].Text = $hw[$k] } }
        if ($hw.Computador) { Completar-Setor }
        if ($hw.Processador) { $script:ProcessadorConsultado = $null; Completar-Processador $hw.Socket }
        $faltou = @('Processador','Lancamento','Socket','Memoria','Video','Armazenamento','Windows' | Where-Object { -not $hw[$_] -and ($_ -notin 'Lancamento','Socket' -or -not $ui[$_].Text) } | ForEach-Object { $Especificacoes[$_] })
        if ($faltou) {
            $msg = "Não foi possível identificar: $($faltou -join ', '). Preencha à mão."
            if (-not $hw.Video) { $msg += ' O driver de vídeo pode não estar instalado.' }
            $ui.Status.Text = $msg
        } else { $ui.Status.Text = 'Hardware lido. Confira e complete OS, setor, técnico, fonte e gabinete.' }
    }
})

$ui.BtnNovo.Add_Click({ Tentar { Limpar-Ficha } })

$ui.BtnSalvar.Add_Click({ Tentar {
    $editava = $script:IdEditando
    if (-not (Trocar-Cliente) -or $editava -ne $script:IdEditando) { return }   # a troca limpou a ficha que estava sendo editada
    Completar-Setor
    Completar-Processador
    $ficha = [ordered]@{ Id = $script:IdEditando }
    foreach ($c in $Campos) { $ficha[$c] = Padronizar $c $ui[$c].Text }
    $faltando = @(Listar-Faltando $ficha)
    if ($faltando) {
        Avisar "Não dá para salvar ainda. Falta preencher:`n`n$($faltando -join "`n")"
        [void]$ui[@($Obrigatorios.Keys | Where-Object { -not $ficha[$_] })[0]].Focus()
        return
    }

    # Confere e grava de uma vez, com o arquivo travado. Se surgir uma dúvida, solta a trava, pergunta e confere tudo de novo.
    $confirmado = @()
    while ($duvida = Com-Trava {
        $dados = Ler-Dados
        if ($script:IdEditando) {
            $atual = [string]($dados.Computadores | Where-Object { $_.Id -eq $script:IdEditando } | ConvertTo-Json)
            if ($atual -cne $script:FichaAberta -and "aberta $atual" -cnotin $confirmado) {
                $oQueHouve = if ($atual) { 'alterada' } else { 'excluída' }
                return @{ Chave = "aberta $atual"; Texto = "A ficha de $($ficha.Computador) foi $oQueHouve em outro computador enquanto estava aberta aqui. Salvar a sua versão mesmo assim?" }
            }
        }
        $outros = @($dados.Computadores | Where-Object { $_.Id -ne $script:IdEditando })
        $igual = $outros | Where-Object { (Chave-Computador $_) -eq (Chave-Computador $ficha) } | Select-Object -First 1
        if ($igual) {
            if ("igual $($igual.Id)" -notin $confirmado) { return @{ Chave = "igual $($igual.Id)"; Texto = "$($ficha.Computador) do setor $($ficha.Setor) já está no inventário (OS $($igual.OS)). Substituir a ficha existente?" } }
            $outros = @($outros | Where-Object { $_.Id -ne $igual.Id })
        }
        $mesmaOS = $outros | Where-Object { $_.OS -eq $ficha.OS } | Select-Object -First 1
        if ($mesmaOS -and "os $($mesmaOS.Id)" -notin $confirmado) { return @{ Chave = "os $($mesmaOS.Id)"; Texto = "A OS $($ficha.OS) já está em $($mesmaOS.Computador) ($($mesmaOS.Setor)). Salvar assim mesmo?" } }
        if (-not $ficha.Id) { $ficha.Id = [guid]::NewGuid().ToString() }
        $dados.Computadores = @($outros) + [pscustomobject]$ficha
        Gravar-Dados $dados
    }) {
        if ((Perguntar $duvida.Texto) -ne 'Yes') { return }
        $confirmado += $duvida.Chave
    }
    Limpar-Ficha
    Atualizar-Lista
    $ui.Status.Text = "$($ficha.Computador) salvo."
    $ui.ToastTexto.Text = "$($ficha.Computador) salvo"
    $janela.Resources['MostrarToast'].Begin($janela)
    $salvo = $ui.Lista.ItemsSource | Where-Object { $_.Id -eq $ficha.Id } | Select-Object -First 1
    if ($salvo -and -not $editava -and -not $salvo.Upgrade) { $ui.FiltroUpgrade.IsChecked = $false }   # senão a ficha nova ficaria escondida
    if ($salvo -and $ui.Lista.Items.Contains($salvo)) {
        $ui.Lista.ScrollIntoView($salvo); $ui.Lista.UpdateLayout()   # a linha só existe depois de aparecer na tela
        $linha = $ui.Lista.ItemContainerGenerator.ContainerFromItem($salvo)
        if ($linha) { $janela.Resources['AcenderLinha'].Begin($linha) }
    }
} })

function Editar-Ficha($id) {
    $p = @((Ler-Dados).Computadores | Where-Object { $_.Id -eq $id })[0]
    if (-not $p) { Atualizar-Lista; return }
    $script:FichaAberta = [string]($p | ConvertTo-Json)   # para saber, ao salvar, se outro computador mexeu nela
    foreach ($c in $Campos) { $ui[$c].Text = [string]$p.$c }
    # Fichas de antes destes campos: sugere o lançamento e o socket, que só entram no arquivo se a ficha for salva.
    $script:ProcessadorConsultado = if ($p.Lancamento -or $p.Socket) { $p.Processador } else { $null }
    Completar-Processador $p.Socket
    $script:NomeConsultado = $p.Computador
    $script:IdEditando = $id
    $script:FichaLida = Texto-Ficha
    $ui.Modo.Text = "Editando $($p.Computador)"
}
function Texto-Ficha { @($Campos | ForEach-Object { $ui[$_].Text }) -join "`n" }

# Clicar de novo na linha aberta desmarca e volta para a ficha nova. O lápis continua só recarregando.
$ui.Lista.Add_PreviewMouseLeftButtonDown({
    $alvo = $args[1].OriginalSource
    while ($alvo -is [Windows.Media.Visual] -and $alvo -isnot [Windows.Controls.Button] -and $alvo -isnot [Windows.Controls.DataGridRow]) { $alvo = [Windows.Media.VisualTreeHelper]::GetParent($alvo) }
    if ($alvo -isnot [Windows.Controls.DataGridRow] -or -not $alvo.IsSelected) { return }
    $args[1].Handled = $true
    Tentar {
        if ((Texto-Ficha) -cne $script:FichaLida -and (Perguntar "Fechar a ficha de $($alvo.Item.Computador)? O que você mudou e não salvou será perdido.") -ne 'Yes') { return }
        Limpar-Ficha
    }
})

$ui.Lista.Add_SelectionChanged({ Tentar {
    if ($script:Atualizando -or -not $ui.Lista.SelectedItem) { return }
    Editar-Ficha $ui.Lista.SelectedItem.Id
    $linha = $ui.Lista.ItemContainerGenerator.ContainerFromItem($ui.Lista.SelectedItem)
    if ($linha) { $janela.Resources['AbrirLinha'].Begin($linha, $linha.Template) }
} })

# Lápis de cada linha. O título das colunas também gera Click, por isso a conferência do tipo.
$ui.Lista.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
    $lapis = $args[1].OriginalSource
    if ($lapis -isnot [Windows.Controls.Button]) { return }
    Tentar {
        $ui.Lista.SelectedItem = $lapis.DataContext
        Editar-Ficha $lapis.DataContext.Id
        [void]$ui.OS.Focus()
    }
})

$ui.BtnExcluir.Add_Click({ Tentar {
    $sel = $ui.Lista.SelectedItem
    if (-not $sel) { Avisar 'Selecione um computador na lista.'; return }
    if ((Perguntar "Excluir $($sel.Computador) ($($sel.Setor), OS $($sel.OS)) do inventário?") -ne 'Yes') { return }
    Com-Trava {
        $dados = Ler-Dados
        Guardar-Copia "_antes_de_excluir_$(Get-Date -Format 'HHmmss')"
        $dados.Computadores = @($dados.Computadores | Where-Object { $_.Id -ne $sel.Id })
        Gravar-Dados $dados
    }
    Limpar-Ficha
    Atualizar-Lista
    $ui.Status.Text = "$($sel.Computador) excluído."
} })

$ui.BtnApagarTudo.Add_Click({ Tentar {
    $texto = "Apagar TODAS as fichas de $Cliente?`n`nOs outros clientes não mudam. O arquivo atual fica guardado na pasta do cliente, com o nome dados_apagados e a data."
    # 'No' é o botão padrão: um Enter sem querer não apaga nada.
    if ((Perguntar $texto -padrao 'No') -ne 'Yes') { return }
    Com-Trava { Apagar-Dados }
    $ui.Cliente.Text = $Cliente
    Limpar-Ficha
    Atualizar-Lista
    $ui.Status.Text = "Todas as fichas de $Cliente foram apagadas."
} })

function Gerar-Saida([switch]$Assistencia, [switch]$Excel) { Tentar {
    if (-not (Trocar-Cliente)) { return }
    $dados = Ler-Dados
    if (-not $dados.Computadores.Count) { Avisar 'Nenhum computador salvo ainda.'; return }
    $incompletos = @(Ordenar-Computadores $dados.Computadores | Where-Object { @(Listar-Faltando $_).Count })
    if ($incompletos) {
        $nomes = ($incompletos | Select-Object -First 10 | ForEach-Object { "$($_.Computador) ($($_.Setor)): $(@(Listar-Faltando $_) -join ', ')" }) -join "`n"
        if ((Perguntar "Há $($incompletos.Count) ficha(s) incompleta(s), que sairão como `"Não informado`":`n`n$nomes`n`nGerar assim mesmo?") -ne 'Yes') { return }
    }
    $dados = Ler-Dados   # relê: a pergunta acima pode ter demorado
    Mostrar-Ocupado 'Gerando o documento...'
    if ($Excel) {
        $arquivo = Gerar-Planilha $dados
        $ui.Status.Text = "Planilha gerada: $arquivo"
        try { Start-Process -FilePath $arquivo } catch { Start-Process explorer.exe "/select,`"$arquivo`"" }   # sem Excel neste PC, mostra o arquivo na pasta
        return
    }
    $arquivo = Gerar-Documento $dados -Assistencia:$Assistencia
    if ($arquivo -like '*.pdf') { $ui.Status.Text = "Documento gerado: $arquivo" }
    else { $ui.Status.Text = 'Não encontrei o Edge para gerar o PDF. Abri a versão web: use Ctrl+P e "Salvar como PDF".' }
    Start-Process -FilePath $arquivo
} }
$ui.BtnPDF.Add_Click({ Gerar-Saida })
$ui.BtnPDFAssistencia.Add_Click({ Gerar-Saida -Assistencia })
$ui.BtnExcel.Add_Click({ Gerar-Saida -Excel })

$janela.Add_Closing({ $vigia.Ligado = $false; $atualizador.Stop() })

Tentar { Migrar-Dados }
Tentar {
    # Abre no último cliente usado, em qualquer computador que use esta pasta.
    $existentes = @(Listar-Clientes)
    if ($existentes) { Usar-Cliente ($existentes | Sort-Object Quando | Select-Object -Last 1).Nome }
    $ui.Cliente.ItemsSource = @($Clientes + $existentes.Nome + $Cliente | Where-Object { $_ } | Sort-Object -Unique)
    $ui.Cliente.Text = $Cliente
    $vigia.Arquivo = $ArquivoDados
    $ui.Empresa.Text = $Empresa
    if (Test-Path -LiteralPath $ArquivoLogo) {
        # Lê para a memória, para não prender o arquivo do pendrive.
        $imagem = New-Object Windows.Media.Imaging.BitmapImage
        $imagem.BeginInit(); $imagem.StreamSource = New-Object IO.MemoryStream (,[IO.File]::ReadAllBytes($ArquivoLogo)); $imagem.EndInit()
        $ui.Logo.Source = $imagem
        [Windows.Automation.AutomationProperties]::SetName($ui.Logo, $Empresa)
        $ui.Empresa.Visibility = 'Collapsed'
    }
    Atualizar-Lista
    $ui.Status.Text = 'Abra este programa em cada computador do cliente e clique em "Ler este computador".'
}
[void]$olheiro.BeginInvoke()
$atualizador.Start()
[void]$janela.ShowDialog()
