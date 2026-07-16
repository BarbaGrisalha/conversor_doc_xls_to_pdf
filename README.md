# Conversor Excel/Word para PDF

Aplicacao desktop em Python com interface grafica clean e suporte a drag and drop.

## O que faz

- Aceita arquivos Word e Excel (ex.: `.docx`, `.doc`, `.xlsx`, `.xls`, etc.)
- Converte para PDF usando LibreOffice em modo headless
- Permite juntar varios arquivos em um unico PDF (merge)
- Cria automaticamente a pasta de saida em Descargas/Downloads no formato:
  - `AAAA-MM-DD-Convertion`
- Salva os PDFs convertidos dentro dessa pasta

## Requisitos

- Python 3.10+
- LibreOffice instalado
- PyInstaller instalado no ambiente de build

Instalacao do LibreOffice no macOS (via Homebrew):

```bash
brew install --cask libreoffice
```

## Instalar dependencias Python

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Gerar aplicativo para Windows, macOS e Linux

O aplicativo precisa ser gerado separadamente em cada sistema operacional. Nao existe um unico build nativo que rode em Windows, macOS e Linux ao mesmo tempo.

Se o objetivo for mandar para um usuario Windows, o arquivo certo e o artefato gerado em Windows, nao o `.dmg` do macOS.

Instale as dependencias de empacotamento:

```bash
pip install -r requirements-build.txt
```

Depois gere o pacote no proprio sistema:

```bash
python build_app.py
```

O resultado vai para a pasta `release/`:

- macOS: `release/ConversorExcelWordPDF-macos.zip`
- Windows: `release/ConversorExcelWordPDF-windows.zip`
- Linux: `release/ConversorExcelWordPDF-linux.zip`

Tambem foi criado um workflow em GitHub Actions para gerar esses artefatos automaticamente em cada sistema.

Arquivo do workflow:

- [.github/workflows/build-release.yml](.github/workflows/build-release.yml)

Depois de executar o workflow, baixe o artefato correspondente ao Windows e envie esse ZIP para o testador.

Observacao importante:

- O pacote inclui a interface e as bibliotecas Python.
- A maquina de destino ainda precisa ter o LibreOffice instalado para converter Word/Excel em PDF.

## Executar

```bash
python app.py
```

## Uso

1. Arraste os arquivos para a area de drop.
2. Ou clique em "Selecionar Arquivos".
3. Para gerar um unico PDF, clique em "Juntar" e selecione os arquivos.
4. A aplicacao converte e salva os PDFs em:
   - `~/Descargas/AAAA-MM-DD-Convertion`
   - se `~/Descargas` nao existir, usa `~/Downloads/AAAA-MM-DD-Convertion`

## Arquivos para distribuicao

Para enviar para outra pessoa, compartilhe o ZIP gerado dentro de `release/` correspondente ao sistema dela.

No modo "Juntar", o arquivo final tera nome parecido com:

- `AAAA-MM-DD-merge-HHMMSS.pdf`
