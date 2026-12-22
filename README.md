# Computer Inventory

[English](#english) | [Português](#português)

![Main window with fictitious data](docs/screenshot.png)

## English

A Windows desktop app that helps a computer repair shop inventory a client's PCs. It reads the hardware of the computer it runs on, lets the technician fill in the rest, and produces a PDF to hand to the client.

It is a single PowerShell script with a WPF window. There is nothing to install on the client's PC. The interface and the PDF are in Brazilian Portuguese.

### Features

- **Hardware reading:** computer name, processor, RAM, graphics card, storage and Windows edition come from Windows. USB drives are ignored.
- **Processor details:** release quarter and motherboard socket are filled in from a built-in table of about 2,200 Intel and AMD processors. Processors not in the table can be typed by hand.
- **Tidy names:** text typed by hand is completed when it is unambiguous. `i5 7400` becomes `Intel Core i5-7400`, and `ssd 240 e hd 1tb` becomes `SSD 240GB + HDD 1TB`. Anything not recognized stays as typed.
- **Required fields:** a computer is only saved when all the mandatory fields are filled in. Processor release, socket, clone number and notes are optional.
- **Notes and services:** free text with paragraphs, printed in the PDF.
- **PDF report:** computers grouped by department, with the shop's logo. Each report is a new file in the `pdfs` folder, with the client, the date and the number of the day, such as `Inventario CLIENTE EXEMPLO - 22-12-2026 - 1.pdf`.
- **Safer data:** every save keeps a backup of the previous version, and "Apagar tudo" (delete all) renames the data file instead of erasing it.

### Requirements

- Windows 10 or 11, with the built-in Windows PowerShell 5.1
- Microsoft Edge or Google Chrome to create the PDF. Without either, the report is saved as HTML.

### How to use

1. Download the project and extract it to a folder, a USB drive or a network share.
2. If you downloaded the ZIP, Windows blocks the scripts. Open PowerShell in the extracted folder and run:

   ```powershell
   Get-ChildItem -Recurse | Unblock-File
   ```

3. Open `ABRIR INVENTÁRIO.bat` on each computer. Keep it next to the `data` folder.
4. Click **Ler este computador** (read this computer), fill in the remaining fields and click **Salvar computador** (save computer).
5. When all the computers are saved, click **Gerar documento PDF** (generate PDF).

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
| `data/Testar-Nomes.ps1` | Tests the hardware name completion and the processor lookup |

The records are stored in `data/dados.json`, and the reports in the `pdfs` folder, which is created with the first report. That file and the generated reports hold client data, so `.gitignore` keeps them out of the repository.

### Tests

```powershell
powershell -ExecutionPolicy RemoteSigned -File .\data\Testar-Nomes.ps1
```

### Known limitations

- Each folder holds the inventory of one client.
- Two computers saving at the same moment on a network share can lose a record, because there is no file lock.
- Without the graphics driver installed, the graphics card must be typed by hand.
- The processor table does not cover older AMD models (Phenom, Athlon II) or AMD A and E series notebooks.

### Processor data

Release quarters and sockets are the ones published by Intel and AMD. Intel models up to 2019 come from [intel-cpu-database](https://github.com/divinity76/intel-cpu-database) (Unlicense). Newer Intel and AMD models were compiled for this project and checked against public specifications.

---

## Português

Programa para Windows que ajuda uma loja de informática a inventariar os PCs de um cliente. Ele lê o hardware do computador em que está rodando, deixa o técnico completar o resto e gera um PDF para entregar ao cliente.

É um único script em PowerShell com janela em WPF. Não é preciso instalar nada no PC do cliente. A interface e o PDF são em português do Brasil.

### Recursos

- **Leitura do hardware:** nome do computador, processador, memória RAM, placa de vídeo, armazenamento e edição do Windows vêm do próprio Windows. Discos USB são ignorados.
- **Dados do processador:** o trimestre de lançamento e o socket da placa-mãe vêm de uma tabela com cerca de 2.200 processadores Intel e AMD. Os que não estão na tabela podem ser preenchidos à mão.
- **Nomes arrumados:** o texto digitado à mão é completado quando não há dúvida. `i5 7400` vira `Intel Core i5-7400`, e `ssd 240 e hd 1tb` vira `SSD 240GB + HDD 1TB`. O que não é reconhecido fica como foi digitado.
- **Campos obrigatórios:** o computador só é salvo com todos os campos obrigatórios preenchidos. Lançamento do processador, socket, número do clone e observações são opcionais.
- **Observações e serviços realizados:** texto livre com parágrafos, que sai no PDF.
- **Documento em PDF:** computadores agrupados por setor, com a logo da loja. Cada documento é um arquivo novo na pasta `pdfs`, com o cliente, a data e o número do dia, como `Inventario CLIENTE EXEMPLO - 22-12-2026 - 1.pdf`.
- **Dados mais seguros:** cada gravação guarda uma cópia da versão anterior, e "Apagar tudo" renomeia o arquivo de dados em vez de excluí-lo.

### Requisitos

- Windows 10 ou 11, com o Windows PowerShell 5.1 que já vem nele
- Microsoft Edge ou Google Chrome para criar o PDF. Sem nenhum dos dois, o documento é salvo em HTML.

### Como usar

1. Baixe o projeto e extraia em uma pasta, em um pendrive ou em uma pasta de rede.
2. Se você baixou o ZIP, o Windows bloqueia os scripts. Abra o PowerShell na pasta extraída e rode:

   ```powershell
   Get-ChildItem -Recurse | Unblock-File
   ```

3. Abra o `ABRIR INVENTÁRIO.bat` em cada computador. Ele precisa ficar ao lado da pasta `data`.
4. Clique em **Ler este computador**, preencha os campos que faltam e clique em **Salvar computador**.
5. Com todos os computadores salvos, clique em **Gerar documento PDF**.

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
| `data/Testar-Nomes.ps1` | Testa os nomes de hardware completados e a busca do processador |

As fichas ficam no `data/dados.json`, e os documentos, na pasta `pdfs`, criada junto com o primeiro documento. Esse arquivo e os documentos gerados têm dados do cliente, por isso o `.gitignore` os mantém fora do repositório.

### Testes

```powershell
powershell -ExecutionPolicy RemoteSigned -File .\data\Testar-Nomes.ps1
```

### Limitações conhecidas

- Cada pasta guarda o inventário de um cliente só.
- Dois computadores salvando no mesmo instante em uma pasta de rede podem perder uma ficha, porque não há trava de arquivo.
- Sem o driver de vídeo instalado, a placa de vídeo precisa ser digitada à mão.
- A tabela de processadores não cobre modelos AMD mais antigos (Phenom, Athlon II) nem notebooks AMD das séries A e E.

### Dados dos processadores

Os trimestres de lançamento e os sockets são os publicados pela Intel e pela AMD. Os modelos Intel até 2019 vêm do [intel-cpu-database](https://github.com/divinity76/intel-cpu-database) (Unlicense). Os Intel mais novos e os AMD foram reunidos para este projeto e conferidos em especificações públicas.
