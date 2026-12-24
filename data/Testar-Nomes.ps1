# Confere os nomes de hardware digitados à mão e a busca de lançamento e socket.
# Para testar outro nome, acrescente uma linha: campo | digitado | esperado
. "$PSScriptRoot\Inventario.ps1" -SemJanela
$casos = @'
Processador | i5 7400 | Intel Core i5-7400
Processador | I5-7400 | Intel Core i5-7400
Processador | i57400 | Intel Core i5-7400
Processador | core i7 4790k | Intel Core i7-4790K
Processador | intel i5 10400f | Intel Core i5-10400F
Processador | i7 1165g7 | Intel Core i7-1165G7
Processador | i5 12450hx | Intel Core i5-12450HX
Processador | i3-n305 | Intel Core i3-N305
Processador | i5 7400 3.0ghz | Intel Core i5-7400
Processador | Intel(R) Core(TM) i5-7400 CPU @ 3.00GHz | Intel Core i5-7400
Processador | 13th Gen Intel(R) Core(TM) i5-13400 | Intel Core i5-13400
Processador | i5 | Intel Core i5
Processador | i5 3ª geração | Intel Core i5 3ª Geração
Processador | ultra 5 125h | Intel Core Ultra 5 125H
Processador | core 5 120u | Intel Core 5 120U
Processador | core 2 duo e8400 | Intel Core 2 Duo E8400
Processador | c2d e7500 | Intel Core 2 Duo E7500
Processador | Intel(R) Core(TM)2 Quad CPU Q6600 @ 2.40GHz | Intel Core 2 Quad Q6600
Processador | CELERON N4020 | Intel Celeron N4020
Processador | pentium gold g5400 | Intel Pentium Gold G5400
Processador | xeon e5 2670 v3 | Intel Xeon E5-2670 v3
Processador | n100 | Intel N100
Processador | ryzen 5 3500x | AMD Ryzen 5 3500X
Processador | r5 5600g | AMD Ryzen 5 5600G
Processador | ryzen5 5600 | AMD Ryzen 5 5600
Processador | ryzen 7 5700x3d | AMD Ryzen 7 5700X3D
Processador | ryzen 5 pro 4650u | AMD Ryzen 5 PRO 4650U
Processador | AMD Ryzen 5 3500X 6-Core Processor | AMD Ryzen 5 3500X
Processador | AMD A8-7600 Radeon R7, 10 Compute Cores 4C+6G | AMD A8-7600
Processador | AMD A8-5500 APU with Radeon(tm) HD Graphics | AMD A8-5500
Processador | athlon 3000g | AMD Athlon 3000G
Processador | phenom ii x4 955 | AMD Phenom II X4 955
Processador | fx 6300 | AMD FX-6300
Processador | a8 7600 | AMD A8-7600
Processador | intel core i5 7400 | Intel Core i5-7400
Processador | Intel(R) Core(TM) i5 CPU M 520 @ 2.40GHz | Intel Core i5 M 520
Processador | Intel(R) Core(TM) i7-8565U CPU @ 1.80GHz | Intel Core i7-8565U
Processador | AMD Ryzen 7 5700U with Radeon Graphics | AMD Ryzen 7 5700U
Processador | AMD Ryzen AI 9 HX 370 | AMD Ryzen AI 9 HX 370
Processador | Intel Pentium Dual-Core E5700 | Intel Pentium Dual-Core E5700
Processador | não sei | não sei
Processador | via c7 | via c7
Memoria | 8gb ddr4 | 8GB DDR4
Memoria | 16 gb ddr3l | 16GB DDR3L
Memoria | 8 ddr4 | 8GB DDR4
Memoria | 8 | 8GB
Memoria | ddr4 8gb | 8GB DDR4
Memoria | 8gddr4 | 8GB DDR4
Memoria | 2 x 8gb ddr4 | 2x8GB DDR4
Memoria | 8gb de ram ddr4 2666mhz | 8GB DDR4 2666MHz
Memoria | 16gb lpddr5x | 16GB LPDDR5X
Memoria | 8 gigas ddr3 | 8GB DDR3
Memoria | 512mb ddr2 | 512MB DDR2
Memoria | 24GB DDR4 | 24GB DDR4
Memoria | 8GB DDR3 1600MHz | 8GB DDR3 1600MHz
Memoria | 8 ddr3 1333 | 8GB DDR3 1333MHz
Memoria | ddr4 16gb 2666 | 16GB DDR4 2666MHz
Memoria | 8gb ddr3-1600 | 8GB DDR3 1600MHz
Memoria | ddr4 2666 | DDR4 2666MHz
Computador | PC08-Civil | PC08-Civil
Computador | PC8-Civil | PC08-Civil
Computador | pc8 - civil | PC08-Civil
Computador | PC 8 – Civil | PC08-Civil
Computador | PC008-CIVIL | PC08-Civil
Computador | PC-8-Civil | PC08-Civil
Computador | PC11-Estágio | PC11-Estágio
Computador | PC11-ESTAGIO | PC11-Estagio
Computador | PC5-RH | PC05-RH
Computador | pc05-ti | PC05-TI
Computador | PC8 | PC08
Computador | PC08- | PC08
Computador | PC8 Civil | PC08 Civil
Computador | PC100-Civil | PC100-Civil
Computador | PC10 | PC10
Computador | PC03-Depto-Pessoal | PC03-Depto-Pessoal
Computador | PC8F3K2 | PC8F3K2
Computador | SERVIDOR-1 | SERVIDOR-1
Computador | DESKTOP-8FK2J1 | DESKTOP-8FK2J1
Armazenamento | ssd 240 | SSD 240GB
Armazenamento | 240gb ssd | SSD 240GB
Armazenamento | hd 1tb | HDD 1TB
Armazenamento | 1 tb hd | HDD 1TB
Armazenamento | hd ssd 480gb | SSD 480GB
Armazenamento | nvme 512gb | SSD NVMe 512GB
Armazenamento | ssd m2 nvme 256 | SSD NVMe M.2 256GB
Armazenamento | ssd m.2 nvme 256gb | SSD NVMe M.2 256GB
Armazenamento | ssd 1.5tb hd 2tb | SSD 1.5TB + HDD 2TB
Armazenamento | 1 ssd 240gb 1 hd 1tb | SSD 240GB + HDD 1TB
Armazenamento | ssd 240 gb 2x hd 500 gb | SSD 240GB + 2x HDD 500GB
Armazenamento | SSD DE 240 GB KINGSTON | SSD Kingston 240GB
Armazenamento | hd de 1 tera | HDD 1TB
Armazenamento | hd 500, ssd 120 | HDD 500GB + SSD 120GB
Armazenamento | 240gb | 240GB
Armazenamento | ssd | SSD
Armazenamento | ssd 240gb + hd 1tb | SSD 240GB + HDD 1TB
Armazenamento | ssd 240gb e hd 500 | SSD 240GB + HDD 500GB
Armazenamento | ssd 240gb hd 1tb | SSD 240GB + HDD 1TB
Armazenamento | 240gb ssd 1tb hd | SSD 240GB + HDD 1TB
Armazenamento | ssd kingston a400 240gb | SSD Kingston A400 240GB
Armazenamento | ssd 870 evo 500 | SSD 870 Evo 500GB
Armazenamento | 2x hd 1tb | 2x HDD 1TB
Armazenamento | hd 1,5tb | HDD 1,5TB
Armazenamento | SSD NVMe 256GB + HDD 500GB + HDD 2TB | SSD NVMe 256GB + HDD 500GB + HDD 2TB
Armazenamento | SSD 128GB + Disco 1TB | SSD 128GB + Disco 1TB
Armazenamento | eMMC 64GB | eMMC 64GB
Video | gt 610 | NVIDIA GeForce GT 610
Video | gtx1050ti 4gb | NVIDIA GeForce GTX 1050 Ti 4GB
Video | rtx 4070 ti super | NVIDIA GeForce RTX 4070 Ti SUPER
Video | geforce 210 | NVIDIA GeForce 210
Video | quadro p620 | NVIDIA Quadro P620
Video | rx 580 | AMD Radeon RX 580
Video | rx 6600 xt | AMD Radeon RX 6600 XT
Video | AMD R5 220 | AMD Radeon R5 220
Video | vega 8 | AMD Radeon Vega 8
Video | uhd 630 | Intel UHD Graphics 630
Video | hd 4600 | Intel HD Graphics 4600
Video | hd 5450 | AMD Radeon HD 5450
Video | radeon hd 4200 | AMD Radeon HD 4200
Video | hd 3000 | HD 3000
Video | iris xe | Intel Iris Xe Graphics
Video | GTX 1660 | NVIDIA GeForce GTX 1660
Video | geforce 9500 gt | GeForce 9500 GT
Video | intel hd 4200 | Intel HD Graphics 4200
Video | integrada | Integrada
Video | uhd 630 + gtx 1650 | Intel UHD Graphics 630 + NVIDIA GeForce GTX 1650
Video | Intel(R) HD Graphics | Intel HD Graphics
Video | Radeon RX 570 Series | Radeon RX 570 Series
Video | NVIDIA GeForce RTX 3050 Laptop GPU | NVIDIA GeForce RTX 3050 Laptop GPU
Fonte | atx 500w | ATX 500W
Fonte | 500 watts | 500W
Fonte | carregador externo | Carregador externo
Gabinete | básico | Básico
Windows | win11 pro | Windows 11 Pro
Windows | windows 10 home | Windows 10 Home
Windows | Windows 11 Home Single Language | Windows 11 Home Single Language
Setor | civil | civil
'@ -split '\r?\n'

$erros = 0
foreach ($caso in $casos) {
    $campo, $digitado, $esperado = $caso -split '\s*\|\s*'
    $saiu  = Padronizar $campo $digitado
    $outra = Padronizar $campo $saiu   # passar duas vezes não pode mudar o resultado
    if ($saiu -cne $esperado -or $outra -cne $saiu) { $erros++; "ERRO $campo | $digitado | saiu: $saiu | esperado: $esperado | segunda vez: $outra" }
}

# Lançamento e socket (processadores.csv): digitado ou nome dado pelo Windows | lançamento | socket
$consultas = @'
i5 7400 | 1º trimestre de 2017 | LGA1151
Intel(R) Core(TM) i5-7400 CPU @ 3.00GHz | 1º trimestre de 2017 | LGA1151
12th Gen Intel(R) Core(TM) i5-12400 | 1º trimestre de 2022 | LGA1700
Intel(R) Core(TM) i3-3220 CPU @ 3.30GHz | 3º trimestre de 2012 | LGA1155
Intel(R) Core(TM)2 Duo CPU     E8400  @ 3.00GHz | 1º trimestre de 2008 | LGA775
core 2 quad q6600 | 1º trimestre de 2007 | LGA775
Pentium(R) Dual-Core  CPU      E5700  @ 3.00GHz | 3º trimestre de 2010 | LGA775
pentium g5400 | 2º trimestre de 2018 | LGA1151
Intel(R) Celeron(R) N4020 CPU @ 1.10GHz | 4º trimestre de 2019 | BGA1090 (soldado)
Intel(R) Core(TM) i5 CPU       M 520  @ 2.40GHz | 1º trimestre de 2010 |
Intel(R) Xeon(R) CPU E5-2670 v3 @ 2.30GHz | 3º trimestre de 2014 | LGA2011-3
Intel(R) N100 | 1º trimestre de 2023 | BGA1264 (soldado)
AMD Ryzen 5 3500X 6-Core Processor | 4º trimestre de 2019 | AM4
AMD Ryzen 5 PRO 4650G with Radeon Graphics | 3º trimestre de 2020 | AM4
ryzen 5 7600 | 1º trimestre de 2023 | AM5
AMD FX(tm)-6300 Six-Core Processor | 4º trimestre de 2012 | AM3+
AMD Athlon(tm) X4 860K Quad Core Processor | 3º trimestre de 2014 | FM2+
AMD A8-7600 Radeon R7, 10 Compute Cores 4C+6G | 3º trimestre de 2014 | FM2+
i5 | |
i5 7401 | |
via c7 | |
'@ -split '\r?\n'
foreach ($caso in $consultas) {
    $digitado, $lancamento, $socket = $caso -split '\s*\|\s*'
    $achado = Buscar-Processador $digitado
    if ([string]$achado.Lancamento -cne $lancamento -or [string]$achado.Socket -cne $socket) { $erros++; "ERRO $digitado | saiu: $($achado.Lancamento), $($achado.Socket) | esperado: $lancamento, $socket" }
}

# Setor tirado do nome do computador: nome | setor
$setoresDoNome = @'
PC08-Civil | Civil
PC11-Estágio | Estágio
PC03-Depto-Pessoal | Depto Pessoal
PC08 |
PC08 Civil |
DESKTOP-8FK2J1 |
SERVIDOR-1 |
'@ -split '\r?\n'
foreach ($caso in $setoresDoNome) {
    $nome, $esperado = $caso -split '\s*\|\s*'
    $saiu = "$(Separar-Setor $nome)"
    if ($saiu -cne $esperado) { $erros++; "ERRO setor de $nome | saiu: $saiu | esperado: $esperado" }
}

# O mesmo computador escrito de outro jeito: nome | setor | nome | setor | sim ou não
$iguais = @'
PC08 | Civil | PC08-Civil | Civil | sim
PC11-Estagio | Estagio | PC11-Estágio | Estágio | sim
PC08-Civil | Civil | PC08-Criminal | Criminal | não
PC08-Civil | Civil | PC09-Civil | Civil | não
SERVIDOR-1 | TI | SERVIDOR-2 | TI | não
'@ -split '\r?\n'
foreach ($caso in $iguais) {
    $n1, $s1, $n2, $s2, $esperado = $caso -split '\s*\|\s*'
    $saiu = if ((Chave-Computador @{ Computador = $n1; Setor = $s1 }) -eq (Chave-Computador @{ Computador = $n2; Setor = $s2 })) { 'sim' } else { 'não' }
    if ($saiu -ne $esperado) { $erros++; "ERRO mesmo computador $caso | saiu: $saiu" }
}

# Memória lida do Windows: GB de cada pente | código do tipo | MHz de cada pente | socket | esperado
$memorias = @'
4,4 | 24 | 1600,1600 | LGA1155 | 8GB DDR3 1600MHz
8,8,8 | 26 | 2400,2400,2400 | AM4 | 24GB DDR4 2400MHz
8,4 | 24 | 1600,1333 | LGA1155 | 12GB DDR3 1333MHz
8 | 26 | 2667 | LGA1200 | 8GB DDR4 2666MHz
8 | 26 | 1333 | LGA1200 | 8GB DDR4 2666MHz
4 | 24 | 667 | LGA1155 | 4GB DDR3 1333MHz
8 | 0 | 1600 | LGA1155 | 8GB DDR3 1600MHz
8 | 0 | 0 | AM4 | 8GB DDR4
8 | 0 | 2400 | LGA1151 | 8GB 2400MHz
8 | 0 | 0 | | 8GB
16 | 35 | 6400 | | 16GB LPDDR5 6400MHz
8 | 24 | 65535 | | 8GB DDR3
'@ -split '\r?\n'
foreach ($caso in $memorias) {
    $gbs, $codigo, $mhzs, $socket, $esperado = $caso -split '\s*\|\s*'
    $mhzs = $mhzs -split ','; $i = 0
    $saiu = Descrever-Memoria @($gbs -split ',' | ForEach-Object { [pscustomobject]@{ Capacity = [long]$_ * 1GB; SMBIOSMemoryType = [int]$codigo; MemoryType = 0; Speed = [int]$mhzs[$i]; ConfiguredClockSpeed = 0 }; $i++ }) $socket
    if ($saiu -cne $esperado -or (Padronizar-Memoria $saiu) -cne $saiu) { $erros++; "ERRO memória $caso | saiu: $saiu" }
}

# Marcas de upgrade no PDF: campo | valor | sim ou não
$upgrades = @'
Memoria | 4GB DDR3 | sim
Memoria | 2x2GB DDR3 | sim
Memoria | 512MB DDR2 | sim
Memoria | 8GB DDR4 | não
Memoria | 2x4GB DDR3 | não
Memoria | 4GB + 4GB DDR4 | não
Memoria | DDR4 | não
Armazenamento | HDD 1TB | sim
Armazenamento | 2x HDD 500GB | sim
Armazenamento | SSD 240GB + HDD 1TB | não
Armazenamento | SSD NVMe 256GB | não
Armazenamento | Disco 1TB | não
Windows | Windows 10 Pro | sim
Windows | Windows 8.1 | sim
Windows | Windows 11 Home | não
Processador | Intel Core i3-3220 | não
'@ -split '\r?\n'
foreach ($caso in $upgrades) {
    $campo, $valor, $esperado = $caso -split '\s*\|\s*'
    $saiu = if (Precisa-Upgrade $campo $valor) { 'sim' } else { 'não' }
    if ($saiu -ne $esperado) { $erros++; "ERRO upgrade $campo | $valor | saiu: $saiu" }
}

# Marca e modelo: fabricante | modelo | versão | placa-mãe | esperado
$modelos = @'
Dell Inc. | OptiPlex 3080 |  | Dell Inc. 0M5DCD | Dell OptiPlex 3080
LENOVO | 20L5S0AB00 | ThinkPad T480 | LENOVO 20L5S0AB00 | Lenovo ThinkPad T480
Hewlett-Packard | HP Compaq 6000 Pro SFF PC |  | Hewlett-Packard 3048h | HP Compaq 6000 Pro SFF PC
ASUSTeK COMPUTER INC. | X515EA | 1.0 | ASUSTeK COMPUTER INC. X515EA | ASUS X515EA
To Be Filled By O.E.M. | To Be Filled By O.E.M. | To Be Filled By O.E.M. | ASRock B450 Pro4 | Placa-mãe ASRock B450 Pro4
System manufacturer | System Product Name | System Version | ASUSTeK COMPUTER INC. H110M-C/BR | Placa-mãe ASUSTeK COMPUTER INC. H110M-C/BR
Default string | Default string | Default string | Default string |
'@ -split '\r?\n'
foreach ($caso in $modelos) {
    $marca, $modelo, $versao, $placa, $esperado = $caso -split '\s*\|\s*'
    $saiu = Descrever-Modelo $marca $modelo $versao $placa
    if ($saiu -cne $esperado) { $erros++; "ERRO modelo $marca $modelo | saiu: $saiu | esperado: $esperado" }
}
foreach ($s in 'To Be Filled By O.E.M.','System Serial Number','Default string','0','00000000','123456789','None') { if (Limpar-Identificacao $s) { $erros++; "ERRO série de enfeite passou: $s" } }
if ((Limpar-Identificacao 'BRJ1234XYZ') -ne 'BRJ1234XYZ') { $erros++; 'ERRO série real foi descartada' }

# Documento do cliente: mostra quem usa o computador (se houver) e nunca o técnico
$pc = [pscustomobject]@{ OS = '1'; Computador = 'PC01-Civil'; Setor = 'Civil'; Usuario = 'Ana & Bia'; Tecnico = 'Fulano' }
$html = Montar-Documento @{ Cliente = 'X'; Computadores = @($pc) }
if (-not $html.Contains('<dt>Utilizado por</dt><dd>Ana &amp; Bia</dd>') -or $html.Contains('Fulano')) { $erros++; 'ERRO documento do cliente: usuário ou técnico' }
$pc.Usuario = ''
if ((Montar-Documento @{ Cliente = 'X'; Computadores = @($pc) }).Contains('Utilizado por')) { $erros++; 'ERRO documento do cliente: usuário em branco apareceu' }

"$($casos.Count + $consultas.Count + $upgrades.Count + $modelos.Count + $setoresDoNome.Count + $iguais.Count + $memorias.Count + 10) casos, $erros erros"
if ($erros) { exit 1 }
