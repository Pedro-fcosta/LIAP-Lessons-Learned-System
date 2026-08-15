# LIAP — Sistema de Lições Aprendidas

Aplicação desktop para criação, revisão e emissão de relatórios de lições aprendidas. A interface permite preencher os dados da lição, anexar figuras, visualizar a prévia do documento e gerar o PDF final com controle de numeração e revisões.

## Funcionalidades

- cadastro de lições aprendidas;
- anexação e organização de imagens por tópico;
- prévia paginada do relatório em tempo real;
- geração do relatório final em PDF;
- histórico de revisões editáveis;
- registro dos relatórios em planilha Excel;
- empacotamento para Windows com PyInstaller.

## Requisitos

- Python 3.10 ou superior;
- Windows para a integração com a pasta compartilhada e para o executável gerado.

## Executar localmente

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
python app.py
```

Os relatórios, anexos, controles de numeração e planilhas são criados localmente durante o uso e não são versionados.

## Gerar o executável

```powershell
pyinstaller LIAP.spec
```

O resultado será criado na pasta `dist/LIAP`.

## Estrutura principal

- `app.py`: interface e fluxo principal da aplicação;
- `pdf_generator.py`: montagem dos relatórios em PDF;
- `storage.py`: numeração, revisões, persistência e planilha de controle;
- `assets/`: logotipos e ícone usados pela interface e pelos relatórios;
- `LIAP.spec`: configuração de empacotamento do PyInstaller.

