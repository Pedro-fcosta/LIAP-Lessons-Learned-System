import json
import os
import shutil
import stat
from datetime import datetime
from pathlib import Path

from filelock import FileLock
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


PASTA_CONSULTA_USUARIOS = r"R:\Linha de Torres\LIÇÕES APRENDIDAS - TORRES"
NOME_PLANILHA_CONSULTA = "controle_relatorios_consulta.xlsx"


def ensure_dirs(base_dir: str) -> None:
    Path(base_dir, "relatorios").mkdir(parents=True, exist_ok=True)
    Path(base_dir, "dados_relatorios").mkdir(parents=True, exist_ok=True)


def numero_pasta(numero: str) -> str:
    return numero.replace("/", "-")


def _ler_controle_numeracao(caminho: str) -> dict:
    if not os.path.exists(caminho):
        return {}
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _maior_numero_excel(base_dir: str, ano_curto: str) -> int:
    caminho = os.path.join(base_dir, "controle_relatorios.xlsx")
    if not os.path.exists(caminho):
        return 0
    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
        ws = wb.active
        maior = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            valor = row[0]
            if not valor or not isinstance(valor, str) or "/" not in valor:
                continue
            seq, ano = valor.split("/", 1)
            if ano == ano_curto and seq.isdigit():
                maior = max(maior, int(seq))
        wb.close()
        return maior
    except Exception:
        return 0


def obter_proximo_numero(base_dir: str) -> str:
    """Reserva de forma serializada o próximo número anual, ex.: 005/26."""
    caminho = os.path.join(base_dir, "controle_numeracao.json")
    lock = FileLock(caminho + ".lock", timeout=20)
    ano = datetime.now().strftime("%y")

    with lock:
        dados = _ler_controle_numeracao(caminho)
        ultimo_json = int(dados.get(ano, 0) or 0)
        ultimo_excel = _maior_numero_excel(base_dir, ano)
        novo = max(ultimo_json, ultimo_excel) + 1
        dados[ano] = novo
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=4, ensure_ascii=False)

    return f"{novo:03d}/{ano}"


def _caminho_index(base_dir: str, numero: str) -> str:
    return os.path.join(base_dir, "dados_relatorios", numero_pasta(numero), "index.json")


def obter_revisao_atual(base_dir: str, numero: str) -> int:
    caminho = _caminho_index(base_dir, numero)
    if not os.path.exists(caminho):
        return -1
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            return int(json.load(f).get("revisao_atual", -1))
    except Exception:
        return -1


def _copiar_figuras_para_revisao(base_dir: str, numero: str, revisao: int, dados: dict) -> dict:
    pasta_rel = os.path.join(base_dir, "dados_relatorios", numero_pasta(numero))
    pasta_anexos = os.path.join(pasta_rel, f"rev_{revisao}_anexos")
    os.makedirs(pasta_anexos, exist_ok=True)

    saida = json.loads(json.dumps(dados, ensure_ascii=False))
    contador = 1
    for topico in range(1, 6):
        chave = str(topico)
        figuras = saida.get("figuras", {}).get(chave, [])
        for fig in figuras:
            origem = fig.get("path", "")
            if not origem or not os.path.exists(origem):
                continue
            ext = os.path.splitext(origem)[1].lower() or ".png"
            destino = os.path.join(pasta_anexos, f"fig_{contador:03d}{ext}")
            shutil.copy2(origem, destino)
            fig["path"] = destino
            contador += 1
    return saida


def salvar_revisao(base_dir: str, numero: str, revisao: int, dados: dict, pdf_path: str) -> dict:
    """Salva o estado-fonte editável de uma revisão e preserva suas imagens."""
    ensure_dirs(base_dir)
    pasta = os.path.join(base_dir, "dados_relatorios", numero_pasta(numero))
    os.makedirs(pasta, exist_ok=True)
    lock = FileLock(os.path.join(pasta, ".revision.lock"), timeout=20)

    with lock:
        revisao_atual = obter_revisao_atual(base_dir, numero)
        if revisao <= revisao_atual:
            raise RuntimeError(
                f"A revisão {revisao} já foi emitida por outro usuário. "
                "Recarregue o relatório e tente novamente."
            )

        dados_salvos = _copiar_figuras_para_revisao(base_dir, numero, revisao, dados)
        dados_salvos["numero_relatorio"] = numero
        dados_salvos["revisao"] = revisao
        dados_salvos["pdf_path"] = pdf_path
        dados_salvos["emitido_em"] = datetime.now().isoformat(timespec="seconds")

        caminho_rev = os.path.join(pasta, f"rev_{revisao}.json")
        with open(caminho_rev, "w", encoding="utf-8") as f:
            json.dump(dados_salvos, f, indent=4, ensure_ascii=False)

        index = {
            "numero_relatorio": numero,
            "titulo": dados_salvos.get("titulo", ""),
            "revisao_atual": revisao,
            "pdf_path": pdf_path,
            "atualizado_em": datetime.now().isoformat(timespec="seconds"),
        }
        with open(os.path.join(pasta, "index.json"), "w", encoding="utf-8") as f:
            json.dump(index, f, indent=4, ensure_ascii=False)

    return dados_salvos


def listar_relatorios_editaveis(base_dir: str) -> list[dict]:
    raiz = os.path.join(base_dir, "dados_relatorios")
    if not os.path.isdir(raiz):
        return []
    itens = []
    for nome in os.listdir(raiz):
        caminho = os.path.join(raiz, nome, "index.json")
        if not os.path.exists(caminho):
            continue
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                item = json.load(f)
            itens.append(item)
        except Exception:
            pass
    itens.sort(key=lambda x: x.get("numero_relatorio", ""), reverse=True)
    return itens


def carregar_revisao_atual(base_dir: str, numero: str) -> dict | None:
    pasta = os.path.join(base_dir, "dados_relatorios", numero_pasta(numero))
    idx = os.path.join(pasta, "index.json")
    if not os.path.exists(idx):
        return None
    try:
        with open(idx, "r", encoding="utf-8") as f:
            meta = json.load(f)
        rev = int(meta["revisao_atual"])
        with open(os.path.join(pasta, f"rev_{rev}.json"), "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _ensure_excel_schema(ws) -> dict[str, int]:
    headers = [cell.value for cell in ws[1]] if ws.max_row >= 1 else []
    desejados = [
        "Nº do Relatório",
        "Revisão",
        "Título",
        "Setor",
        "Frente/Área",
        "Elaborado por",
        "Período",
        "Data do Relatório",
        "Data/Hora de Emissão",
        "Nome do Arquivo",
        "Caminho do Arquivo",
    ]

    if not headers or headers[0] is None:
        for col, h in enumerate(desejados, start=1):
            ws.cell(1, col, h)
        headers = desejados[:]
    else:
        # Migração suave do Excel legado: mantém colunas existentes e acrescenta as novas.
        if "Data/Hora de Geração" in headers and "Data/Hora de Emissão" not in headers:
            idx = headers.index("Data/Hora de Geração") + 1
            ws.cell(1, idx, "Data/Hora de Emissão")
            headers[idx - 1] = "Data/Hora de Emissão"
        if "Revisão" not in headers:
            ws.insert_cols(2)
            ws.cell(1, 2, "Revisão")
            for r in range(2, ws.max_row + 1):
                ws.cell(r, 2, 0)
            headers = [cell.value for cell in ws[1]]
        for h in desejados:
            if h not in headers:
                ws.cell(1, len(headers) + 1, h)
                headers.append(h)

    return {str(h): i + 1 for i, h in enumerate(headers)}


def registrar_relatorio_excel(base_dir: str, dados: dict, numero: str, revisao: int, nome_arquivo: str, caminho_pdf: str) -> None:
    caminho_excel = os.path.join(base_dir, "controle_relatorios.xlsx")
    lock = FileLock(caminho_excel + ".lock", timeout=20)

    with lock:
        if os.path.exists(caminho_excel):
            wb = load_workbook(caminho_excel)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Relatórios"

        cols = _ensure_excel_schema(ws)
        linha = 2
        while ws.cell(linha, cols["Nº do Relatório"]).value not in (None, ""):
            linha += 1
        valores = {
            "Nº do Relatório": numero,
            "Revisão": revisao,
            "Título": dados.get("titulo", ""),
            "Setor": dados.get("setor", ""),
            "Frente/Área": dados.get("frente_area", ""),
            "Elaborado por": dados.get("responsavel", ""),
            "Período": dados.get("periodo", ""),
            "Data do Relatório": dados.get("data", ""),
            "Data/Hora de Emissão": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            "Nome do Arquivo": nome_arquivo,
            "Caminho do Arquivo": caminho_pdf,
        }
        for h, v in valores.items():
            ws.cell(linha, cols[h], v)

        c = ws.cell(linha, cols["Caminho do Arquivo"])
        c.hyperlink = caminho_pdf
        c.style = "Hyperlink"

        fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        fonte = Font(color="FFFFFF", bold=True)
        borda = Border(
            left=Side(style="thin", color="D9E2EC"),
            right=Side(style="thin", color="D9E2EC"),
            top=Side(style="thin", color="D9E2EC"),
            bottom=Side(style="thin", color="D9E2EC"),
        )
        for cell in ws[1]:
            cell.fill = fill
            cell.font = fonte
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            for cell in row:
                cell.border = borda
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        widths = [16, 10, 42, 18, 22, 22, 18, 18, 23, 55, 70]
        for i, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(caminho_excel)


def atualizar_planilha_consulta(base_dir: str) -> tuple[bool, str]:
    origem = os.path.join(base_dir, "controle_relatorios.xlsx")
    destino = os.path.join(PASTA_CONSULTA_USUARIOS, NOME_PLANILHA_CONSULTA)
    if not os.path.exists(origem):
        return False, "Planilha oficial não encontrada."
    if not os.path.exists(PASTA_CONSULTA_USUARIOS):
        return False, f"Pasta de consulta não encontrada: {PASTA_CONSULTA_USUARIOS}"
    try:
        if os.path.exists(destino):
            os.chmod(destino, stat.S_IWRITE)
        shutil.copy2(origem, destino)
        os.chmod(destino, stat.S_IREAD)
        return True, destino
    except PermissionError:
        return False, "A planilha de consulta está aberta ou sem permissão para sobrescrita."
    except Exception as exc:
        return False, str(exc)
