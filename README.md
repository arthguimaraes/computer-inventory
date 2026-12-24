# Computer Inventory

[English](#english) | [Português](#português)

![Main window with fictitious data](docs/screenshot.png)

## English

A Windows desktop app that helps a computer repair shop inventory a client's PCs. It reads the hardware of the computer it runs on, lets the technician fill in the rest, and produces a PDF to hand to the client.

It is a single PowerShell script with a WPF window. There is nothing to install on the client's PC. The interface and the PDF are in Brazilian Portuguese.

### Features

- **Hardware reading:** computer name, processor, RAM, graphics card, storage, Windows edition, brand, model and serial number come from Windows. On custom-built PCs, the motherboard is shown instead of the model, and the serial number is usually empty. RAM comes with its type and speed, such as `8GB DDR4 2666MHz`. USB drives are ignored.
- **Name and department:** computers are named like `PC08-Civil`. The app fills in the department from the text after the dash, and always writes the number with two digits, so `PC8` becomes `PC08`.
- **Who uses it:** an optional field for the name of the person who works on that computer. It is printed in the client PDF and in the spreadsheet when filled in.
- **Processor details:** release quarter and motherboard socket are filled in from a built-in table of about 2,200 Intel and AMD processors. Processors not in the table can be typed by hand.
- **Tidy names:** text typed by hand is completed when it is unambiguous. `i5 7400` becomes `Intel Core i5-7400`, and `ssd 240 e hd 1tb` becomes `SSD 240GB + HDD 1TB`. Anything not recognized stays as typed.
- **Required fields:** a computer is only saved when all the mandatory fields are filled in. The person who uses it, processor release, socket, clone number, model, serial number and notes are optional.
- **Notes and services:** free text with paragraphs, printed in the PDF.
- **PDF report:** computers grouped by department, with the shop's logo. Each report is a new file in the `pdfs` folder, with the client, the date and the number of the day, such as `Inventario CLIENTE EXEMPLO - 22-12-2026 - 1.pdf`.
- **Service PDF:** a second report for the shop only, which adds the technician, brand and model, serial number and clone number. It is saved as `Assistencia ...` in the same folder.
- **Client spreadsheet:** the same information as the client PDF in an `.xlsx` file, saved in the `planilhas` folder. Excel is not needed to create it.
- **One folder per client:** typing a new client name creates a folder for it inside `data`. The client menu switches between them, and the app opens on the last one used.
- **Upgrade marks:** a blue exclamation mark in the list and in the PDFs points out less than 8 GB of RAM, a hard drive without an SSD, and Windows 10 or older. A counter above the list filters it to show only those computers.
- **Shared folder:** several computers can use the same network folder. Saves wait for each other, the list refreshes by itself, and the app warns when a record was changed on another computer while it was open.
- **Safer data:** each client has a daily backup, kept for the last 30 days with changes. If the data file disappears, the app restores the latest backup and says so. "Apagar tudo" (delete all) renames the data file instead of erasing it. These backups live in the same folder, so copy the `data` folder somewhere else from time to time.

### Requirements

- Windows 10 or 11, with the built-in Windows PowerShell 5.1
- Microsoft Edge or Google Chrome to create the PDF. Without either, the report is saved as HTML.

### How to use

1. Download the project and extract it to a folder, a USB drive or a network share.
2. If you downloaded the ZIP, Windows blocks the scripts. Open PowerShell in the extracted folder and run:

   ```powershell
   Get-ChildItem -Recurse | Unblock-File
   ```

3. Open `ABRIR INVENTÁRIO.bat` on each computer. Keep it next to the `data` folder. A black window appears for a moment and closes when the app opens; if something goes wrong, it stays open with the error.
4. Click **Ler este computador** (read this computer), fill in the remaining fields and click **Salvar computador** (save computer).
5. When all the computers are saved, click **Gerar PDF do cliente** (client PDF) or **Gerar PDF da assistência** (service PDF).

### Customize

- **Clients, technicians and shop name:** edit `$Clientes`, `$Tecnicos` and `$Empresa` at the top of `data/Inventario.ps1`. Save the file as UTF-8 with BOM, otherwise accented letters break.
- **Logo:** replace `data/logo.png`. Use a white logo on a transparent background. Without the file, the shop name is shown instead.
- **Processors:** add lines to `data/processadores.csv` (`Modelo;Lancamento;Socket`, saved as UTF-8).

### Files

| File | Purpose |
|---|---|
| `data/Inventario.ps1` | The whole app: data, hardware reading, report and window |
| `ABRIR INVENTÁRIO.bat` | Opens the app |
| `data/logo.png` | Logo used in the window and in the PDF |
| `data/processadores.csv` | Release quarter and socket of each processor |
| `data/Testar-Nomes.ps1` | Tests the name completion, the processor lookup, the upgrade rules and the model reading |

The records are stored in `data/CLIENT/dados.json`, and the reports in the `pdfs` folder, which is created with the first report. That file and the generated reports hold client data, so `.gitignore` keeps them out of the repository.

### Tests

```powershell
powershell -ExecutionPolicy RemoteSigned -File .\data\Testar-Nomes.ps1
```

### Known limitations

- On a network share, open the folder by the server name (`\\SERVER\folder`). When opened by IP address, Windows may treat the script as coming from the internet and block it.
- Without the graphics driver installed, the graphics card must be typed by hand.
- The processor table does not cover older AMD models (Phenom, Athlon II) or AMD A and E series notebooks.

### Processor data

Release quarters and sockets are the ones published by Intel and AMD. Intel models up to 2019 come from [intel-cpu-database](https://github.com/divinity76/intel-cpu-database) (Unlicense). Newer Intel and AMD models were compiled for this project and checked against public specifications.

---

## Português

Programa para Windows que ajuda uma loja de informática a inventariar os PCs de um cliente. Ele lê o hardware do computador em que está rodando, deixa o técnico completar o resto e gera um PDF para entregar ao cliente.

É um único script em PowerShell com janela em WPF. Não é preciso instalar nada no PC do cliente. A interface e o PDF são em português do Brasil.

### Recursos

- **Leitura do hardware:** nome do computador, processador, memória RAM, placa de vídeo, armazenamento, edição do Windows, marca, modelo e número de série vêm do próprio Windows. Em PC montado, a placa-mãe aparece no lugar do modelo, e o número de série costuma ficar vazio. A memória vem com tipo e frequência, como `8GB DDR4 2666MHz`. Discos USB são ignorados.
- **Nome e setor:** os computadores seguem o padrão `PC08-Civil`. O programa preenche o setor com o que vem depois do traço e sempre escreve o número com dois dígitos: `PC8` vira `PC08`.
- **Utilizado por:** campo opcional para o nome de quem usa aquele computador na empresa. Quando preenchido, sai no PDF do cliente e na planilha.
- **Dados do processador:** o trimestre de lançamento e o socket da placa-mãe vêm de uma tabela com cerca de 2.200 processadores Intel e AMD. Os que não estão na tabela podem ser preenchidos à mão.
- **Nomes arrumados:** o texto digitado à mão é completado quando não há dúvida. `i5 7400` vira `Intel Core i5-7400`, e `ssd 240 e hd 1tb` vira `SSD 240GB + HDD 1TB`. O que não é reconhecido fica como foi digitado.
- **Campos obrigatórios:** o computador só é salvo com todos os campos obrigatórios preenchidos. Utilizado por, lançamento do processador, socket, número do clone, modelo, número de série e observações são opcionais.
- **Observações e serviços realizados:** texto livre com parágrafos, que sai no PDF.
- **Documento em PDF:** computadores agrupados por setor, com a logo da loja. Cada documento é um arquivo novo na pasta `pdfs`, com o cliente, a data e o número do dia, como `Inventario CLIENTE EXEMPLO - 22-12-2026 - 1.pdf`.
- **PDF da assistência:** um segundo documento, só para a loja, com o técnico, marca e modelo, número de série e número do clone. Ele é salvo como `Assistencia ...` na mesma pasta.
- **Planilha do cliente:** as mesmas informações do PDF do cliente em um arquivo `.xlsx`, salvo na pasta `planilhas`. Não precisa do Excel para gerar.
- **Uma pasta por cliente:** escrever um cliente novo cria a pasta dele dentro de `data`. O menu Cliente troca de um para outro, e o programa abre no último usado.
- **Marcas de upgrade:** um ponto de exclamação azul na lista e nos PDFs aponta menos de 8 GB de memória, HD sem SSD e Windows 10 ou mais antigo. Um contador acima da lista mostra só esses computadores.
- **Pasta compartilhada:** vários computadores podem usar a mesma pasta de rede. As gravações esperam umas pelas outras, a lista se atualiza sozinha, e o programa avisa quando uma ficha foi alterada em outro computador enquanto estava aberta.
- **Dados mais seguros:** cada cliente tem um backup por dia, guardado pelos últimos 30 dias com mudança. Se o arquivo de dados sumir, o programa recupera o backup mais recente e avisa. "Apagar tudo" renomeia o arquivo em vez de excluí-lo. Esses backups ficam na mesma pasta, então copie a pasta `data` para outro lugar de vez em quando.

### Requisitos

- Windows 10 ou 11, com o Windows PowerShell 5.1 que já vem nele
- Microsoft Edge ou Google Chrome para criar o PDF. Sem nenhum dos dois, o documento é salvo em HTML.

### Como usar

1. Baixe o projeto e extraia em uma pasta, em um pendrive ou em uma pasta de rede.
2. Se você baixou o ZIP, o Windows bloqueia os scripts. Abra o PowerShell na pasta extraída e rode:

   ```powershell
   Get-ChildItem -Recurse | Unblock-File
   ```

3. Abra o `ABRIR INVENTÁRIO.bat` em cada computador. Ele precisa ficar ao lado da pasta `data`. Uma janela preta aparece por um instante e se fecha quando o programa abre; se algo der errado, ela fica aberta com o erro.
4. Clique em **Ler este computador**, preencha os campos que faltam e clique em **Salvar computador**.
5. Com todos os computadores salvos, clique em **Gerar PDF do cliente** ou **Gerar PDF da assistência**.

### Personalizar

- **Clientes, técnicos e nome da loja:** edite `$Clientes`, `$Tecnicos` e `$Empresa` no início do `data/Inventario.ps1`. Salve o arquivo em UTF-8 com BOM, senão os acentos quebram.
- **Logo:** troque o `data/logo.png`. Use uma logo branca com fundo transparente. Sem o arquivo, aparece o nome da loja.
- **Processadores:** acrescente linhas no `data/processadores.csv` (`Modelo;Lancamento;Socket`, salvo em UTF-8).

### Arquivos

| Arquivo | Função |
|---|---|
| `data/Inventario.ps1` | O programa inteiro: dados, leitura do hardware, documento e janela |
| `ABRIR INVENTÁRIO.bat` | Abre o programa |
| `data/logo.png` | Logo usada na janela e no PDF |
| `data/processadores.csv` | Trimestre de lançamento e socket de cada processador |
| `data/Testar-Nomes.ps1` | Testa os nomes completados, a busca do processador, as regras de upgrade e a leitura do modelo |

As fichas ficam em `data/CLIENTE/dados.json`, e os documentos, na pasta `pdfs`, criada junto com o primeiro documento. Esse arquivo e os documentos gerados têm dados do cliente, por isso o `.gitignore` os mantém fora do repositório.

### Testes

```powershell
powershell -ExecutionPolicy RemoteSigned -File .\data\Testar-Nomes.ps1
```

### Limitações conhecidas

- Em pasta de rede, abra pelo nome do servidor (`\\SERVIDOR\pasta`). Pelo endereço IP, o Windows pode tratar o script como vindo da internet e bloquear.
- Sem o driver de vídeo instalado, a placa de vídeo precisa ser digitada à mão.
- A tabela de processadores não cobre modelos AMD mais antigos (Phenom, Athlon II) nem notebooks AMD das séries A e E.

### Dados dos processadores

Os trimestres de lançamento e os sockets são os publicados pela Intel e pela AMD. Os modelos Intel até 2019 vêm do [intel-cpu-database](https://github.com/divinity76/intel-cpu-database) (Unlicense). Os Intel mais novos e os AMD foram reunidos para este projeto e conferidos em especificações públicas.
