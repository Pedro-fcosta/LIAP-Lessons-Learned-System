# LIAP — Sistema de Lições Aprendidas

Aplicação desktop em Python para criação, revisão e emissão de relatórios de lições aprendidas. A interface permite preencher os dados da lição, anexar figuras, visualizar a prévia do documento e gerar o PDF final com controle de numeração e revisões.

## Contexto de engenharia

O projeto demonstra a padronização de documentação técnica, o controle de revisões e a recuperação de conhecimento operacional. Trata-se de uma aplicação de portfólio; a publicação de relatórios, planilhas e anexos reais exige autorização e tratamento adequado dos dados.

## Funcionalidades

- cadastro de lições aprendidas;
- anexação e organização de imagens por tópico;
- interface corporativa, moderna e responsiva para diferentes resoluções;
- prévia paginada do relatório em tempo real;
- geração do relatório final em PDF;
- histórico de revisões editáveis;
- pesquisa textual e filtros por setor, área e ano na edição;
- registro dos relatórios em planilha Excel;
- empacotamento para Windows com PyInstaller.

## Tecnologias

- Python;
- CustomTkinter;
- ReportLab e PyMuPDF;
- Pillow;
- OpenPyXL;
- FileLock.

## Requisitos

- Python 3.10 ou superior;
- Windows para a integração com a pasta compartilhada e para o executável gerado.

## Executar localmente

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python app.py
```

## Dados locais

Durante o uso, a aplicação mantém localmente:

- os PDFs emitidos em `relatorios/`;
- os dados e anexos das revisões em `dados_relatorios/`;
- a planilha `controle_relatorios.xlsx`;
- o controle sequencial em `controle_numeracao.json`.

Esses conteúdos não são enviados ao GitHub, pois podem conter informações operacionais. As pastas de compilação, o executável e os caches do Python também ficam fora do versionamento.

## Gerar o executável

```powershell
python -m pip install pyinstaller
python -m PyInstaller LIAP.spec
```

O resultado será criado na pasta `dist/LIAP`. O empacotamento deve ser realizado no Windows.

## Verificação manual

Use somente dados fictícios: crie um registro, anexe uma figura de teste, confira a prévia, gere um PDF e abra uma nova revisão. Confira a numeração e o registro na planilha de controle. Esses passos são um roteiro de verificação, não um relatório de testes executados.

## Estrutura principal

- `app.py`: interface e fluxo principal da aplicação;
- `pdf_generator.py`: montagem dos relatórios em PDF;
- `storage.py`: numeração, revisões, persistência e planilha de controle;
- `assets/`: logotipos e ícone usados pela interface e pelos relatórios;
- `LIAP.spec`: configuração de empacotamento do PyInstaller.

## Conteúdo do repositório

O repositório mantém somente o código-fonte, os arquivos necessários para executar a aplicação, os assets visuais e esta documentação. Relatórios e planilhas gerados permanecem apenas no computador em que o sistema é executado.
