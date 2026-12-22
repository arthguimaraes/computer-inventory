# Confere os nomes de hardware digitados à mão. Para testar outro caso, acrescente uma linha: campo | digitado | esperado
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
Setor | civil | civil
'@ -split '\r?\n'

$erros = 0
foreach ($caso in $casos) {
    $campo, $digitado, $esperado = $caso -split '\s*\|\s*'
    $saiu  = Padronizar $campo $digitado
    $outra = Padronizar $campo $saiu   # passar duas vezes não pode mudar o resultado
    if ($saiu -cne $esperado -or $outra -cne $saiu) { $erros++; "ERRO $campo | $digitado | saiu: $saiu | esperado: $esperado | segunda vez: $outra" }
}
"$($casos.Count) casos, $erros erros"
if ($erros) { exit 1 }
