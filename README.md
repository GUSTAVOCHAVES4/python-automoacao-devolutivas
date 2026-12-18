# Estúdio de Devolutivas

Aplicação desktop para Windows, desenvolvida em Python/Tkinter, para apoiar a leitura, extração, organização e conferência de devolutivas.

## Baixar e utilizar

1. Acesse a aba **Releases** deste repositório.
2. Baixe o arquivo `EstudioDeDevolutivas-Windows.zip` da versão mais recente.
3. Extraia a pasta inteira no computador.
4. Abra `EstudioDeDevolutivas.exe`.
5. Na primeira utilização, selecione a sua própria Planilha Master.

O pacote inclui o Tesseract OCR e os dados do idioma português. Não é necessário instalar Python ou Tesseract separadamente.

**Importante:** mantenha a pasta extraída completa. O executável depende dos arquivos que ficam ao lado dele, incluindo a pasta `tesseract`.

## Dados e privacidade

- A aplicação trabalha com os arquivos selecionados pelo próprio usuário.
- A Planilha Master permanece no local escolhido pelo usuário.
- Preferências, histórico local e notas são armazenados no perfil do Windows, em `%APPDATA%\EstudioDeDevolutivas`.
- O pacote não envia automaticamente a Planilha Master para este repositório.

Cada pessoa deve selecionar uma planilha à qual tenha autorização de acesso. Evite que várias pessoas editem simultaneamente a mesma planilha Excel em uma pasta compartilhada.

## Recursos

- Painel de trabalho e histórico de processamento.
- Abertura e leitura de PDFs e imagens.
- Zoom de documentos abertos.
- Seleção de áreas e extração de texto por OCR.
- Leitura de arquivos Word e PowerPoint.
- Busca na Planilha Master por ano e demais campos.
- Conferência de planilhas recebidas antes da importação.

## Desenvolvimento

O executável Windows é gerado pelo GitHub Actions com PyInstaller. O fluxo também prepara uma cópia do Tesseract OCR para acompanhar o aplicativo.

Para gerar uma versão publicada, crie uma tag no formato `v1.0.0`. O workflow `.github/workflows/build-windows.yml` compila o pacote e anexa o ZIP à Release automaticamente.

Para gerar o pacote de teste da versão atual, abra **Actions → Build Windows executable → Run workflow** e execute na branch `main`. Quando terminar, baixe `EstudioDeDevolutivas-Windows` na seção **Artifacts** da execução. Esse artefato temporário fica disponível por 30 dias.

As versões destinadas ao público devem ser publicadas por uma tag `v*`, que cria uma Release permanente com o ZIP para download.

## Requisitos para executar a versão-fonte

- Windows 10 ou 11
- Python 3.11
- Dependências listadas em `requirements.txt`
- Tesseract OCR instalado com o idioma português para utilizar OCR fora do pacote pronto
