# Estúdio de Devolutivas

Aplicação desktop para Windows, desenvolvida em Python/Tkinter, para apoiar a leitura, extração, organização e conferência de devolutivas.

## Baixar e utilizar

1. Abra a página [Downloads / versão mais recente](https://github.com/GUSTAVOCHAVES4/python-automoacao-devolutivas/releases/latest).
2. Baixe `EstudioDeDevolutivas-Windows.zip` em **Assets**. Esse link da Release é permanente e não tem o prazo de expiração dos artefatos temporários do Actions.
3. Extraia a pasta inteira no computador.
4. Abra `EstudioDeDevolutivas.exe`.
5. Na primeira utilização, configure o caminho da Planilha Master compartilhada na rede. Todos os usuários autorizados devem apontar para o mesmo arquivo.

O pacote inclui o Tesseract OCR e os dados do idioma português. Não é necessário instalar Python ou Tesseract separadamente.

**Importante:** mantenha a pasta extraída completa. O executável depende dos arquivos que ficam ao lado dele, incluindo a pasta `tesseract`.

## Dados e privacidade

- A aplicação trabalha com os arquivos selecionados pelo próprio usuário.
- A Planilha Master pode ficar em uma pasta de rede compartilhada; todos os usuários devem configurar o mesmo caminho.
- Quando possível, prefira o caminho UNC da rede (por exemplo, `\\servidor\setor\Base_Reclamacoes.xlsx`) em vez de uma letra de unidade mapeada, que pode variar entre computadores.
- Cada pessoa precisa estar conectada à rede corporativa ou à VPN e ter permissão de leitura e gravação no arquivo e na pasta.
- Preferências, histórico de processamento e notas são armazenados localmente no perfil de cada Windows, em `%APPDATA%\EstudioDeDevolutivas`. Eles não são compartilhados entre os computadores.
- O pacote não envia automaticamente a Planilha Master para este repositório.

**Atenção ao uso simultâneo:** a aplicação grava diretamente no arquivo Excel. Até existir um mecanismo de bloqueio de gravação compartilhado, evite que duas pessoas salvem ou editem a Master ao mesmo tempo. O Excel também deve estar fechado durante as gravações do Estúdio. Para uso simultâneo frequente, o mais seguro é migrar o armazenamento para um banco de dados centralizado, mantendo o Excel como formato de exportação.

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

O workflow `.github/workflows/build-windows.yml` compila o pacote e atualiza automaticamente a Release **latest** sempre que a branch `main` é atualizada ou quando o fluxo é executado manualmente.

- **Download permanente:** [Releases / versão mais recente](https://github.com/GUSTAVOCHAVES4/python-automoacao-devolutivas/releases/latest). O ZIP fica disponível até ser removido ou substituído por uma nova compilação.
- **Artefato de teste:** a seção **Actions → execução → Artifacts** continua disponível por 30 dias. Ela é temporária e não deve ser usada como link de distribuição ao público.

As Actions utilizadas pelo workflow foram atualizadas para versões compatíveis com o runtime Node 24.

## Requisitos para executar a versão-fonte

- Windows 10 ou 11
- Python 3.11
- Dependências listadas em `requirements.txt`
- Tesseract OCR instalado com o idioma português para utilizar OCR fora do pacote pronto
