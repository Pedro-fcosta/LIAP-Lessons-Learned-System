import hashlib
import json
import os
import sys
import tempfile
import unicodedata
from datetime import datetime

import customtkinter as ctk
import pymupdf as fitz
from PIL import Image
from tkinter import filedialog, messagebox

from pdf_generator import build_pdf
from storage import (
    atualizar_planilha_consulta,
    carregar_revisao_atual,
    ensure_dirs,
    listar_relatorios_editaveis,
    obter_proximo_numero,
    obter_revisao_atual,
    registrar_relatorio_excel,
    salvar_revisao,
)


ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


def caminho_base():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def caminho_recurso(nome):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, "assets", nome)
    return os.path.join(BASE_DIR, "assets", nome)


BASE_DIR = caminho_base()
ASSETS_DIR = caminho_recurso("")
ensure_dirs(BASE_DIR)

imagens_anexadas = {1: [], 2: [], 3: [], 4: [], 5: []}
status_labels = {}
modo_edicao = False
numero_atual = None
revisao_atual = -1
preview_job = None
preview_pdf = os.path.join(tempfile.gettempdir(), f"liap_preview_{os.getpid()}.pdf")
preview_page = 0
preview_page_count = 0
preview_image_ref = None
preview_visivel = True
layout_compacto = None
label_logo_top = None


def aplicar_icone_janela(win):
    ico = caminho_recurso("logo_nuclep_icon.ico")
    if os.path.exists(ico):
        try:
            win.iconbitmap(ico)
            win.after(500, lambda: win.iconbitmap(ico))
        except Exception:
            pass


def limpar_nome_arquivo(nome):
    for c in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
        nome = nome.replace(c, "-")
    return "_".join(nome.strip().split())


def coletar_dados():
    return {
        "titulo": entrada_titulo.get().strip(),
        "setor": entrada_setor.get().strip(),
        "frente_area": entrada_frente_area.get().strip(),
        "responsavel": entrada_responsavel.get().strip(),
        "periodo": entrada_periodo.get().strip(),
        "data": entrada_data.get().strip(),
        "contexto": texto_contexto.get("1.0", "end").strip(),
        "situacao": texto_situacao.get("1.0", "end").strip(),
        "impacto": texto_impacto.get("1.0", "end").strip(),
        "aprendizado": texto_aprendizado.get("1.0", "end").strip(),
        "acao": texto_acao.get("1.0", "end").strip(),
        "responsavel_acao": entrada_responsavel_acao.get().strip(),
        "observacoes": texto_observacoes.get("1.0", "end").strip(),
        "figuras": {str(k): [dict(x) for x in v] for k, v in imagens_anexadas.items()},
    }


def validar_emissao(dados):
    campos = [
        ("Título", "titulo"), ("Setor", "setor"), ("Frente/Área", "frente_area"),
        ("Elaborado por", "responsavel"), ("Período", "periodo"), ("Data", "data"),
        ("Contexto", "contexto"), ("Situação observada", "situacao"),
        ("Impacto no processo", "impacto"), ("Lição aprendida", "aprendizado"),
        ("Ação recomendada", "acao"), ("Responsável pela ação", "responsavel_acao"),
    ]
    faltando = [nome for nome, chave in campos if not dados.get(chave)]
    if faltando:
        messagebox.showwarning("Campos pendentes", "Antes de emitir, preencha:\n\n- " + "\n- ".join(faltando))
        return False
    return True


def atualizar_status_imagens(topico):
    n = len(imagens_anexadas[topico])
    if n:
        status_labels[topico].configure(
            text=f"●  {n} imagem" if n == 1 else f"●  {n} imagens",
            fg_color="#E6F3FA",
            text_color="#185A85",
        )
    else:
        status_labels[topico].configure(
            text="○  Sem imagem",
            fg_color="#EEF3F6",
            text_color="#607586",
        )


def selecionar_imagens(topico):
    arquivos = filedialog.askopenfilenames(
        title=f"Selecionar imagens - tópico {topico}",
        filetypes=[("Imagens", "*.png *.jpg *.jpeg *.bmp *.webp"), ("Todos os arquivos", "*.*")],
    )
    for path in arquivos:
        default = os.path.splitext(os.path.basename(path))[0].replace("_", " ")
        dialog = ctk.CTkInputDialog(text="Título da figura:", title="Título da imagem")
        titulo = dialog.get_input()
        if titulo is None:
            titulo = default
        imagens_anexadas[topico].append({"path": path, "titulo": titulo.strip() or default})
    atualizar_status_imagens(topico)
    agendar_preview()


def gerenciar_imagens(topico):
    popup = ctk.CTkToplevel(janela)
    popup.title(f"Figuras do tópico {topico}")
    popup.geometry("720x460")
    popup.configure(fg_color="#EDF2F6")
    popup.transient(janela)
    popup.grab_set()
    aplicar_icone_janela(popup)

    cabecalho = ctk.CTkFrame(popup, fg_color="#0B2A40", corner_radius=0)
    cabecalho.pack(fill="x")
    ctk.CTkLabel(
        cabecalho,
        text=f"EVIDÊNCIAS DO TÓPICO {topico:02d}",
        text_color="#83B8D8",
        font=("Segoe UI", 10, "bold"),
    ).pack(anchor="w", padx=20, pady=(15, 1))
    ctk.CTkLabel(
        cabecalho,
        text="Organizar imagens",
        text_color="white",
        font=("Segoe UI", 21, "bold"),
    ).pack(anchor="w", padx=20)
    ctk.CTkLabel(
        cabecalho,
        text="Revise os títulos ou remova imagens antes de emitir o relatório.",
        text_color="#B8D0E0",
        font=("Segoe UI", 11),
    ).pack(anchor="w", padx=20, pady=(2, 14))

    area = ctk.CTkScrollableFrame(
        popup,
        fg_color="#E5ECF1",
        corner_radius=14,
        scrollbar_button_color="#AFC0CC",
        scrollbar_button_hover_color="#91A7B7",
    )
    area.pack(fill="both", expand=True, padx=14, pady=(14, 10))
    entradas = []

    def reconstruir():
        for w in area.winfo_children():
            w.destroy()
        entradas.clear()
        if not imagens_anexadas[topico]:
            ctk.CTkLabel(
                area,
                text="Nenhuma imagem anexada a este tópico.",
                text_color="#607586",
                font=("Segoe UI", 13),
            ).pack(pady=45)
            return
        for i, fig in enumerate(imagens_anexadas[topico]):
            row = ctk.CTkFrame(
                area,
                fg_color="white",
                corner_radius=14,
                border_width=1,
                border_color="#D4E0E8",
            )
            row.pack(fill="x", pady=6)
            nome = os.path.basename(fig["path"])
            ctk.CTkLabel(
                row,
                text=f"IMAGEM {i + 1:02d}  •  {nome}",
                text_color="#102A3A",
                font=("Segoe UI", 13, "bold"),
                anchor="w",
            ).pack(fill="x", padx=14, pady=(12, 5))
            ent = ctk.CTkEntry(
                row,
                height=40,
                corner_radius=9,
                border_color="#C7D5DF",
                fg_color="#F7FAFC",
            )
            ent.insert(0, fig.get("titulo", ""))
            ent.pack(fill="x", padx=14, pady=(0, 8))
            entradas.append((i, ent))
            ctk.CTkButton(
                row,
                text="Remover imagem",
                width=120,
                height=34,
                corner_radius=9,
                fg_color="#FBEAEA",
                hover_color="#F5D6D6",
                text_color="#A43D3D",
                command=lambda idx=i: remover(idx),
            ).pack(anchor="e", padx=14, pady=(0, 12))

    def salvar_titulos():
        for idx, ent in entradas:
            if idx < len(imagens_anexadas[topico]):
                imagens_anexadas[topico][idx]["titulo"] = ent.get().strip() or "Sem título"
        atualizar_status_imagens(topico)
        agendar_preview()
        popup.destroy()

    def remover(idx):
        imagens_anexadas[topico].pop(idx)
        reconstruir()
        atualizar_status_imagens(topico)
        agendar_preview()

    reconstruir()
    ctk.CTkButton(
        popup,
        text="✓  Salvar alterações",
        command=salvar_titulos,
        height=46,
        corner_radius=11,
        fg_color="#185A85",
        hover_color="#124667",
        font=("Segoe UI", 13, "bold"),
    ).pack(fill="x", padx=14, pady=(0, 14))


def agendar_preview(event=None):
    global preview_job
    if preview_job is not None:
        try:
            janela.after_cancel(preview_job)
        except Exception:
            pass
    preview_job = janela.after(1200, gerar_preview)


def gerar_preview():
    global preview_job, preview_page, preview_page_count
    preview_job = None
    dados = coletar_dados()
    try:
        if modo_edicao and numero_atual:
            numero = numero_atual
            rev_preview = revisao_atual + 1
        else:
            numero = "PRÉVIA"
            rev_preview = 0
        build_pdf(preview_pdf, dados, ASSETS_DIR, numero, rev_preview, draft=True)
        with fitz.open(preview_pdf) as doc:
            preview_page_count = doc.page_count
        if preview_page >= preview_page_count:
            preview_page = max(0, preview_page_count - 1)
        render_preview_page()
        label_preview_status.configure(
            text="REV 00  •  NÃO EMITIDO" if not modo_edicao else f"PRÉVIA  •  REV {revisao_atual + 1}"
        )
    except Exception as exc:
        label_preview.configure(image=None, text=f"Não foi possível gerar a prévia.\n{exc}")


def render_preview_page():
    global preview_image_ref
    if not os.path.exists(preview_pdf):
        return
    try:
        with fitz.open(preview_pdf) as doc:
            if doc.page_count == 0:
                return
            page = doc.load_page(preview_page)
            pix = page.get_pixmap(matrix=fitz.Matrix(1.10, 1.10), alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img.thumbnail((500, 640))
            preview_image_ref = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
            label_preview.configure(image=preview_image_ref, text="")
            label_pagina.configure(text=f"Página {preview_page + 1} de {doc.page_count}")
    except Exception as exc:
        label_preview.configure(image=None, text=str(exc))


def pagina_anterior():
    global preview_page
    if preview_page > 0:
        preview_page -= 1
        render_preview_page()


def proxima_pagina():
    global preview_page
    if preview_page + 1 < preview_page_count:
        preview_page += 1
        render_preview_page()


def mostrar_popup_sucesso(caminho_pdf, revisao):
    popup = ctk.CTkToplevel(janela)
    popup.title("Relatório emitido")
    popup.geometry("570x315")
    popup.resizable(False, False)
    popup.configure(fg_color="#EDF2F6")
    popup.grab_set()
    popup.transient(janela)
    aplicar_icone_janela(popup)
    popup.update_idletasks()
    x = janela.winfo_x() + janela.winfo_width() // 2 - 285
    y = janela.winfo_y() + janela.winfo_height() // 2 - 158
    popup.geometry(f"570x315+{x}+{y}")

    frame = ctk.CTkFrame(
        popup,
        fg_color="white",
        corner_radius=18,
        border_width=1,
        border_color="#D4E0E8",
    )
    frame.pack(fill="both", expand=True, padx=15, pady=15)
    topo = ctk.CTkFrame(frame, fg_color="white")
    topo.pack(fill="x", padx=20, pady=(20, 10))
    ctk.CTkLabel(topo, text="✓", width=44, height=44, corner_radius=22, fg_color="#16815D", text_color="white", font=("Segoe UI", 24, "bold")).pack(side="left", padx=(0, 12))
    texts = ctk.CTkFrame(topo, fg_color="white")
    texts.pack(side="left", fill="x", expand=True)
    ctk.CTkLabel(texts, text=f"Revisão {revisao} emitida com sucesso!", text_color="#102A3A", font=("Segoe UI", 21, "bold")).pack(anchor="w")
    ctk.CTkLabel(texts, text="O PDF oficial foi salvo e registrado no controle.", text_color="#607586", font=("Segoe UI", 14)).pack(anchor="w")
    box = ctk.CTkTextbox(frame, height=70, corner_radius=10, border_width=1, border_color="#C7D5DF", fg_color="#F7FAFC", text_color="#102A3A", font=("Consolas", 12))
    box.pack(fill="x", padx=22, pady=(6, 12))
    box.insert("1.0", caminho_pdf)
    box.configure(state="disabled")

    def abrir_pdf():
        if os.path.exists(caminho_pdf):
            os.startfile(caminho_pdf)

    def abrir_pasta():
        os.startfile(os.path.dirname(caminho_pdf))

    botoes = ctk.CTkFrame(frame, fg_color="white")
    botoes.pack(fill="x", padx=22, pady=(4, 18))
    ctk.CTkButton(botoes, text="Abrir PDF", height=38, corner_radius=9, command=abrir_pdf, fg_color="#185A85", hover_color="#124667").pack(side="left")
    ctk.CTkButton(botoes, text="Abrir pasta", height=38, corner_radius=9, command=abrir_pasta, fg_color="#E7EDF2", hover_color="#D9E3EA", text_color="#102A3A").pack(side="left", padx=8)
    ctk.CTkButton(botoes, text="Concluir", height=38, corner_radius=9, command=popup.destroy, width=96, fg_color="#16815D", hover_color="#106C4D").pack(side="right")


def emitir_relatorio():
    global modo_edicao, numero_atual, revisao_atual
    dados = coletar_dados()
    if not validar_emissao(dados):
        return

    try:
        if modo_edicao and numero_atual:
            numero = numero_atual
            revisao = obter_revisao_atual(BASE_DIR, numero) + 1
        else:
            numero = obter_proximo_numero(BASE_DIR)
            revisao = 0

        pasta_numero = os.path.join(BASE_DIR, "relatorios", numero.replace("/", "-"))
        os.makedirs(pasta_numero, exist_ok=True)
        carimbo = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome = f"{numero.replace('/', '-')}_REV{revisao}_Licoes_Aprendidas_{limpar_nome_arquivo(dados['titulo'])}_{carimbo}.pdf"
        caminho_pdf = os.path.join(pasta_numero, nome)

        build_pdf(caminho_pdf, dados, ASSETS_DIR, numero, revisao, draft=False)
        try:
            dados_salvos = salvar_revisao(BASE_DIR, numero, revisao, dados, caminho_pdf)
        except Exception:
            try:
                if os.path.exists(caminho_pdf):
                    os.remove(caminho_pdf)
            except Exception:
                pass
            raise
        revisao = dados_salvos["revisao"]
        registrar_relatorio_excel(BASE_DIR, dados_salvos, numero, revisao, nome, caminho_pdf)
        ok, msg = atualizar_planilha_consulta(BASE_DIR)
        if not ok:
            messagebox.showwarning("Planilha de consulta", f"O PDF foi emitido, mas a cópia de consulta não foi atualizada:\n\n{msg}")

        modo_edicao = True
        numero_atual = numero
        revisao_atual = revisao
        atualizar_modo_interface()
        mostrar_popup_sucesso(caminho_pdf, revisao)
        agendar_preview()
    except Exception as exc:
        messagebox.showerror("Erro ao emitir", f"Não foi possível emitir o relatório em PDF:\n\n{exc}")


def preencher_entry(widget, valor):
    widget.delete(0, "end")
    widget.insert(0, valor or "")


def preencher_texto(widget, valor):
    widget.delete("1.0", "end")
    widget.insert("1.0", valor or "")


def carregar_no_formulario(dados):
    global imagens_anexadas
    preencher_entry(entrada_titulo, dados.get("titulo"))
    preencher_entry(entrada_setor, dados.get("setor"))
    preencher_entry(entrada_frente_area, dados.get("frente_area"))
    preencher_entry(entrada_responsavel, dados.get("responsavel"))
    preencher_entry(entrada_periodo, dados.get("periodo"))
    preencher_entry(entrada_data, dados.get("data"))
    preencher_texto(texto_contexto, dados.get("contexto"))
    preencher_texto(texto_situacao, dados.get("situacao"))
    preencher_texto(texto_impacto, dados.get("impacto"))
    preencher_texto(texto_aprendizado, dados.get("aprendizado"))
    preencher_texto(texto_acao, dados.get("acao"))
    preencher_entry(entrada_responsavel_acao, dados.get("responsavel_acao"))
    preencher_texto(texto_observacoes, dados.get("observacoes"))
    imagens_anexadas = {i: [dict(x) for x in dados.get("figuras", {}).get(str(i), [])] for i in range(1, 6)}
    for i in range(1, 6):
        atualizar_status_imagens(i)
    agendar_preview()


def atualizar_modo_interface():
    if modo_edicao:
        proxima_rev = revisao_atual + 1
        label_status_topo.configure(
            text=f"{numero_atual}  •  REV {revisao_atual}",
            fg_color=COR_STATUS_EMITIDO,
            text_color="white",
        )
        label_contexto_relatorio.configure(
            text=f"Editando {numero_atual}  •  próxima emissão: REV {proxima_rev}"
        )
        label_preview_status.configure(
            text=f"PRÉVIA  •  REV {proxima_rev}",
            fg_color=COR_STATUS_PREVIA_BG,
            text_color=COR_STATUS_PREVIA_TEXTO,
        )
        botao_emitir.configure(text=f"✓  Emitir REV {proxima_rev}")
        configurar_botao_sidebar(botao_nova, ativo=False)
        configurar_botao_sidebar(botao_editar, ativo=True)
    else:
        label_status_topo.configure(
            text="REV 00  •  PRÉVIA",
            fg_color=COR_STATUS_PREVIA_BG,
            text_color=COR_STATUS_PREVIA_TEXTO,
        )
        label_contexto_relatorio.configure(text="Nova lição  •  documento ainda não emitido")
        label_preview_status.configure(
            text="REV 00  •  NÃO EMITIDO",
            fg_color=COR_STATUS_PREVIA_BG,
            text_color=COR_STATUS_PREVIA_TEXTO,
        )
        botao_emitir.configure(text="✓  Concluir e emitir REV 0")
        configurar_botao_sidebar(botao_nova, ativo=True)
        configurar_botao_sidebar(botao_editar, ativo=False)


def nova_licao():
    global modo_edicao, numero_atual, revisao_atual, imagens_anexadas
    modo_edicao = False
    numero_atual = None
    revisao_atual = -1
    for ent in [entrada_titulo, entrada_setor, entrada_frente_area, entrada_responsavel, entrada_periodo, entrada_data, entrada_responsavel_acao]:
        ent.delete(0, "end")
    entrada_data.insert(0, datetime.now().strftime("%d/%m/%Y"))
    for txt in [texto_contexto, texto_situacao, texto_impacto, texto_aprendizado, texto_acao, texto_observacoes]:
        txt.delete("1.0", "end")
    imagens_anexadas = {1: [], 2: [], 3: [], 4: [], 5: []}
    for i in range(1, 6):
        atualizar_status_imagens(i)
    atualizar_modo_interface()
    agendar_preview()


def normalizar_busca(valor):
    texto = unicodedata.normalize("NFD", str(valor or "").casefold())
    return "".join(caractere for caractere in texto if not unicodedata.combining(caractere))


def ano_do_relatorio(item):
    data = str(item.get("data", "")).strip()
    if len(data) >= 4 and data[-4:].isdigit():
        return data[-4:]

    numero = str(item.get("numero_relatorio", "")).strip()
    if "/" in numero:
        ano_curto = numero.rsplit("/", 1)[-1]
        if len(ano_curto) == 2 and ano_curto.isdigit():
            return f"20{ano_curto}"

    emitido_em = str(item.get("emitido_em", "")).strip()
    if len(emitido_em) >= 4 and emitido_em[:4].isdigit():
        return emitido_em[:4]
    return ""


CAMPOS_PESQUISA_RELATORIO = (
    "numero_relatorio", "titulo", "setor", "frente_area", "responsavel",
    "periodo", "data", "contexto", "situacao", "impacto", "aprendizado",
    "acao", "responsavel_acao", "observacoes",
)


def filtrar_relatorios(itens, consulta="", setor="", area="", ano=""):
    termos_busca = normalizar_busca(consulta).split()
    filtrados = []
    for item in itens:
        conteudo_busca = normalizar_busca(
            " ".join(str(item.get(campo, "")) for campo in CAMPOS_PESQUISA_RELATORIO)
        )
        if termos_busca and not all(termo in conteudo_busca for termo in termos_busca):
            continue
        if setor and item.get("setor") != setor:
            continue
        if area and item.get("frente_area") != area:
            continue
        if ano and ano_do_relatorio(item) != ano:
            continue
        filtrados.append(item)
    return filtrados


def abrir_modulo_edicao():
    itens_resumidos = listar_relatorios_editaveis(BASE_DIR)
    popup = ctk.CTkToplevel(janela)
    popup.title("Editar Lições Aprendidas anteriores")
    largura_popup = min(1040, max(720, popup.winfo_screenwidth() - 100))
    altura_popup = min(720, max(520, popup.winfo_screenheight() - 140))
    pos_x = max(0, (popup.winfo_screenwidth() - largura_popup) // 2)
    pos_y = max(0, (popup.winfo_screenheight() - altura_popup) // 2)
    popup.geometry(f"{largura_popup}x{altura_popup}+{pos_x}+{pos_y}")
    popup.minsize(min(720, largura_popup), min(520, altura_popup))
    popup.configure(fg_color="#EDF2F6")
    popup.transient(janela)
    popup.grab_set()
    aplicar_icone_janela(popup)

    cabecalho_popup = ctk.CTkFrame(popup, fg_color="#0B2A40", corner_radius=0)
    cabecalho_popup.pack(fill="x")
    ctk.CTkLabel(
        cabecalho_popup,
        text="BIBLIOTECA DE CONHECIMENTO",
        font=("Segoe UI", 10, "bold"),
        text_color="#83B8D8",
    ).pack(anchor="w", padx=22, pady=(17, 1))
    ctk.CTkLabel(
        cabecalho_popup,
        text="Relatórios editáveis",
        font=("Segoe UI", 23, "bold"),
        text_color="white",
    ).pack(anchor="w", padx=22)
    ctk.CTkLabel(
        cabecalho_popup,
        text="Pesquise uma lição e selecione o relatório. A edição cria uma nova revisão e preserva o PDF anterior.",
        text_color="#B8D0E0",
        font=("Segoe UI", 12),
    ).pack(anchor="w", padx=22, pady=(3, 17))

    painel_busca = ctk.CTkFrame(
        popup,
        fg_color="white",
        corner_radius=16,
        border_width=1,
        border_color="#D4E0E8",
    )
    painel_busca.pack(fill="x", padx=18, pady=(14, 10))

    entrada_busca = ctk.CTkEntry(
        painel_busca,
        height=46,
        corner_radius=11,
        placeholder_text="Pesquisar por número, título, setor, lição aprendida ou ação...",
        border_color="#C7D5DF",
        fg_color="#F7FAFC",
        font=("Segoe UI", 13),
    )
    entrada_busca.pack(fill="x", padx=14, pady=(14, 10))

    linha_filtros = ctk.CTkFrame(painel_busca, fg_color="transparent")
    linha_filtros.pack(fill="x", padx=14, pady=(0, 14))
    for coluna in range(3):
        linha_filtros.grid_columnconfigure(coluna, weight=1)

    itens = []
    for item in itens_resumidos:
        completo = dict(item)
        dados = carregar_revisao_atual(BASE_DIR, item.get("numero_relatorio"))
        if dados:
            completo.update(dados)
        itens.append(completo)

    todos_setores = "Todos os setores"
    todas_areas = "Todas as áreas"
    todos_anos = "Todos os anos"
    setores = [todos_setores] + sorted(
        {str(item.get("setor", "")).strip() for item in itens if str(item.get("setor", "")).strip()},
        key=normalizar_busca,
    )
    areas = [todas_areas] + sorted(
        {str(item.get("frente_area", "")).strip() for item in itens if str(item.get("frente_area", "")).strip()},
        key=normalizar_busca,
    )
    anos = [todos_anos] + sorted(
        {ano_do_relatorio(item) for item in itens if ano_do_relatorio(item)},
        reverse=True,
    )

    def criar_filtro(coluna, rotulo, valores):
        bloco = ctk.CTkFrame(linha_filtros, fg_color="transparent")
        bloco.grid(
            row=0,
            column=coluna,
            sticky="ew",
            padx=(0 if coluna == 0 else 6, 0 if coluna == 2 else 6),
        )
        ctk.CTkLabel(
            bloco,
            text=rotulo,
            text_color="#607586",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", pady=(0, 5))
        combo = ctk.CTkComboBox(
            bloco,
            values=valores,
            state="readonly",
            height=40,
            corner_radius=9,
            border_color="#C7D5DF",
            fg_color="#F7FAFC",
            button_color="#185A85",
            button_hover_color="#124667",
            font=("Segoe UI", 12),
            dropdown_font=("Segoe UI", 12),
        )
        combo.pack(fill="x")
        return combo

    combo_setor = criar_filtro(0, "SETOR", setores)
    combo_setor.set(todos_setores)

    combo_area = criar_filtro(1, "FRENTE / ÁREA", areas)
    combo_area.set(todas_areas)

    combo_ano = criar_filtro(2, "ANO", anos)
    combo_ano.set(todos_anos)

    rodape_filtros = ctk.CTkFrame(popup, fg_color="transparent")
    rodape_filtros.pack(fill="x", padx=20, pady=(0, 5))
    label_resultados = ctk.CTkLabel(
        rodape_filtros,
        text="",
        text_color="#607586",
        font=("Segoe UI", 12, "bold"),
    )
    label_resultados.pack(side="left")

    area = ctk.CTkScrollableFrame(
        popup,
        fg_color="#E5ECF1",
        corner_radius=14,
        scrollbar_button_color="#AFC0CC",
        scrollbar_button_hover_color="#91A7B7",
    )
    area.pack(fill="both", expand=True, padx=18, pady=(0, 18))

    if not itens:
        label_resultados.configure(text="Nenhuma lição disponível")
        ctk.CTkLabel(
            area,
            text="Ainda não há relatórios emitidos pela versão com controle de revisão.\nOs DOCX antigos permanecem como legado e não possuem fonte editável.",
            justify="center",
        ).pack(pady=80)
        return

    def carregar(numero):
        global modo_edicao, numero_atual, revisao_atual
        dados = carregar_revisao_atual(BASE_DIR, numero)
        if not dados:
            messagebox.showerror("Erro", "Não foi possível carregar os dados desta lição aprendida.")
            return
        modo_edicao = True
        numero_atual = numero
        revisao_atual = int(dados.get("revisao", 0))
        carregar_no_formulario(dados)
        atualizar_modo_interface()
        popup.destroy()

    def atualizar_resultados(*_):
        setor_escolhido = combo_setor.get()
        area_escolhida = combo_area.get()
        ano_escolhido = combo_ano.get()
        filtrados = filtrar_relatorios(
            itens,
            consulta=entrada_busca.get().strip(),
            setor="" if setor_escolhido == todos_setores else setor_escolhido,
            area="" if area_escolhida == todas_areas else area_escolhida,
            ano="" if ano_escolhido == todos_anos else ano_escolhido,
        )

        for widget in area.winfo_children():
            widget.destroy()

        quantidade = len(filtrados)
        label_resultados.configure(
            text=f"{quantidade} lição encontrada" if quantidade == 1 else f"{quantidade} lições encontradas"
        )

        if not filtrados:
            ctk.CTkLabel(
                area,
                text="Nenhuma lição corresponde à pesquisa e aos filtros selecionados.",
                text_color="#607586",
                font=("Segoe UI", 13),
            ).pack(pady=70)
            return

        largura_texto = max(360, largura_popup - 300)
        for item in filtrados:
            card = ctk.CTkFrame(
                area,
                fg_color="white",
                corner_radius=14,
                border_width=1,
                border_color="#D4E0E8",
            )
            card.pack(fill="x", pady=6)

            numero = item.get("numero_relatorio", "")
            revisao = item.get("revisao_atual", item.get("revisao", 0))
            botao = ctk.CTkButton(
                card,
                text="Editar lição  →",
                width=112,
                height=38,
                corner_radius=10,
                command=lambda n=numero: carregar(n),
                fg_color="#185A85",
                hover_color="#124667",
            )
            botao.pack(side="right", padx=14, pady=16)

            informacoes = ctk.CTkFrame(card, fg_color="transparent")
            informacoes.pack(side="left", fill="x", expand=True, padx=(14, 8), pady=11)
            ctk.CTkLabel(
                informacoes,
                text=f"{numero}  |  REV {revisao}  —  {item.get('titulo', '')}",
                justify="left",
                anchor="w",
                wraplength=largura_texto,
                text_color="#102A3A",
                font=("Segoe UI", 14, "bold"),
            ).pack(fill="x", anchor="w")

            metadados = [
                str(item.get("setor", "")).strip(),
                str(item.get("frente_area", "")).strip(),
                ano_do_relatorio(item),
            ]
            ctk.CTkLabel(
                informacoes,
                text="  •  ".join(valor for valor in metadados if valor),
                justify="left",
                anchor="w",
                text_color="#607586",
                font=("Segoe UI", 11),
            ).pack(fill="x", anchor="w", pady=(3, 0))

            resumo = " ".join(str(item.get("aprendizado", "")).split())
            if resumo:
                if len(resumo) > 220:
                    resumo = resumo[:217].rstrip() + "..."
                ctk.CTkLabel(
                    informacoes,
                    text=resumo,
                    justify="left",
                    anchor="w",
                    wraplength=largura_texto,
                    text_color="#526B7C",
                    font=("Segoe UI", 11),
                ).pack(fill="x", anchor="w", pady=(5, 0))

    def limpar_filtros():
        entrada_busca.delete(0, "end")
        combo_setor.set(todos_setores)
        combo_area.set(todas_areas)
        combo_ano.set(todos_anos)
        atualizar_resultados()

    ctk.CTkButton(
        rodape_filtros,
        text="Limpar pesquisa",
        width=120,
        height=30,
        fg_color="transparent",
        hover_color="#DDE7ED",
        text_color="#185A85",
        font=("Segoe UI", 11, "bold"),
        command=limpar_filtros,
    ).pack(side="right")

    entrada_busca.bind("<KeyRelease>", atualizar_resultados)
    combo_setor.configure(command=atualizar_resultados)
    combo_area.configure(command=atualizar_resultados)
    combo_ano.configure(command=atualizar_resultados)
    atualizar_resultados()


# ============================================================
# INTERFACE — LIAP / Lições Aprendidas
# ============================================================

# Paleta principal
COR_AZUL_ESCURO = "#0B2A40"
COR_AZUL = "#185A85"
COR_AZUL_HOVER = "#124667"
COR_AZUL_VIVO = "#2A78A6"
COR_AZUL_CLARO = "#E7F2F9"
COR_FUNDO = "#EDF2F6"
COR_CARD = "#FFFFFF"
COR_BORDA = "#D4E0E8"
COR_TEXTO = "#102A3A"
COR_TEXTO_2 = "#607586"
COR_INPUT = "#F7FAFC"
COR_VERDE = "#16815D"
COR_VERDE_HOVER = "#106C4D"
COR_STATUS_EMITIDO = "#16815D"
COR_STATUS_PREVIA_BG = "#FFF1C7"
COR_STATUS_PREVIA_TEXTO = "#775600"
COR_VIEWER = "#E2E9EF"

FONTE = "Segoe UI"


def configurar_botao_sidebar(botao, ativo=False):
    if ativo:
        botao.configure(
            fg_color="#1E6796",
            hover_color="#2779AA",
            text_color="white",
            border_width=0,
        )
    else:
        botao.configure(
            fg_color="transparent",
            hover_color="#143E59",
            text_color="#D5E4EE",
            border_width=0,
        )


def atualizar_preview_agora():
    global preview_job
    if preview_job is not None:
        try:
            janela.after_cancel(preview_job)
        except Exception:
            pass
        preview_job = None
    gerar_preview()


def definir_preview_visivel(visivel):
    global preview_visivel
    preview_visivel = visivel
    if visivel:
        if not preview_col.winfo_manager():
            preview_col.pack(side="right", fill="y", padx=(4, 10), pady=8)
        botao_preview.configure(text="◫   Ocultar prévia")
    else:
        if preview_col.winfo_manager():
            preview_col.pack_forget()
        botao_preview.configure(text="◫   Mostrar prévia")


def alternar_preview():
    definir_preview_visivel(not preview_visivel)


def ajustar_layout_responsivo(event=None):
    global layout_compacto
    if event is not None and event.widget is not janela:
        return

    largura = janela.winfo_width()
    compacto = largura < 1180
    if layout_compacto is None or compacto != layout_compacto:
        layout_compacto = compacto
        definir_preview_visivel(not compacto)
        if label_logo_top is not None:
            if compacto and label_logo_top.winfo_manager():
                label_logo_top.pack_forget()
            elif not compacto and not label_logo_top.winfo_manager():
                label_logo_top.pack(side="right", padx=(16, 0), pady=31)

    if preview_visivel:
        largura_corpo = max(body.winfo_width(), 1)
        largura_preview = max(340, min(505, int(largura_corpo * 0.43)))
        preview_col.configure(width=largura_preview)


def criar_campo_grid(pai, rotulo, linha, coluna=0, colspan=1, placeholder=""):
    bloco = ctk.CTkFrame(pai, fg_color="transparent")
    bloco.grid(
        row=linha,
        column=coluna,
        columnspan=colspan,
        sticky="ew",
        padx=(0 if coluna == 0 else 8, 8 if coluna == 0 else 0),
        pady=(0, 14),
    )
    ctk.CTkLabel(
        bloco,
        text=rotulo,
        text_color=COR_TEXTO,
        font=(FONTE, 14, "bold"),
    ).pack(anchor="w", pady=(0, 6))

    entrada = ctk.CTkEntry(
        bloco,
        height=46,
        corner_radius=10,
        border_width=1,
        border_color="#C7D5DF",
        fg_color=COR_INPUT,
        text_color=COR_TEXTO,
        placeholder_text=placeholder,
        placeholder_text_color="#8A97A4",
        font=(FONTE, 14),
    )
    entrada.pack(fill="x")
    entrada.bind("<KeyRelease>", agendar_preview)
    return entrada


def criar_card_secao(pai, titulo, subtitulo=None):
    card = ctk.CTkFrame(
        pai,
        fg_color=COR_CARD,
        corner_radius=18,
        border_width=1,
        border_color=COR_BORDA,
    )
    card.pack(fill="x", padx=16, pady=(14, 0))

    cab = ctk.CTkFrame(card, fg_color="transparent")
    cab.pack(fill="x", padx=22, pady=(20, 14))
    destaque = ctk.CTkFrame(cab, width=5, height=46, fg_color=COR_AZUL_VIVO, corner_radius=3)
    destaque.pack(side="left", fill="y", padx=(0, 12))
    destaque.pack_propagate(False)

    textos_cab = ctk.CTkFrame(cab, fg_color="transparent")
    textos_cab.pack(side="left", fill="x", expand=True)
    ctk.CTkLabel(
        textos_cab,
        text=titulo,
        text_color=COR_TEXTO,
        font=(FONTE, 19, "bold"),
    ).pack(anchor="w")
    if subtitulo:
        label_subtitulo = ctk.CTkLabel(
            textos_cab,
            text=subtitulo,
            text_color=COR_TEXTO_2,
            font=(FONTE, 12),
            justify="left",
            anchor="w",
            wraplength=620,
        )
        label_subtitulo.pack(fill="x", anchor="w", pady=(4, 0))
        textos_cab.bind(
            "<Configure>",
            lambda event: label_subtitulo.configure(wraplength=max(180, event.width - 4)),
        )

    return card


def criar_topico_card(pai, numero, titulo, topico, dica, altura=118):
    card = ctk.CTkFrame(
        pai,
        fg_color=COR_CARD,
        corner_radius=16,
        border_width=1,
        border_color=COR_BORDA,
    )
    card.pack(fill="x", padx=16, pady=7)

    topo = ctk.CTkFrame(card, fg_color="transparent")
    topo.pack(fill="x", padx=20, pady=(17, 10))

    numero_badge = ctk.CTkLabel(
        topo,
        text=f"{numero:02d}",
        width=42,
        height=38,
        corner_radius=11,
        fg_color=COR_AZUL,
        text_color="white",
        font=(FONTE, 14, "bold"),
    )
    numero_badge.pack(side="left", padx=(0, 11))

    textos = ctk.CTkFrame(topo, fg_color="transparent")
    textos.pack(side="left", fill="x", expand=True)
    ctk.CTkLabel(
        textos,
        text=titulo,
        text_color=COR_TEXTO,
        font=(FONTE, 16, "bold"),
    ).pack(anchor="w")
    label_dica = ctk.CTkLabel(
        textos,
        text=dica,
        text_color=COR_TEXTO_2,
        font=(FONTE, 12),
        justify="left",
        anchor="w",
        wraplength=520,
    )
    label_dica.pack(fill="x", anchor="w", pady=(2, 0))

    def ajustar_quebra_dica(event):
        label_dica.configure(wraplength=max(180, event.width - 4))

    textos.bind("<Configure>", ajustar_quebra_dica)

    acoes = ctk.CTkFrame(card, fg_color="#F5F8FA", corner_radius=10)
    acoes.pack(fill="x", padx=18, pady=(0, 11))

    status = ctk.CTkLabel(
        acoes,
        text="○  Sem imagem",
        height=34,
        corner_radius=8,
        fg_color="#EEF3F6",
        text_color=COR_TEXTO_2,
        font=(FONTE, 12, "bold"),
        padx=10,
    )
    status.pack(side="left", padx=7, pady=7)
    status_labels[topico] = status

    ctk.CTkButton(
        acoes,
        text="Organizar",
        width=92,
        height=36,
        corner_radius=8,
        fg_color="#E7EDF2",
        hover_color="#D9E3EA",
        text_color=COR_TEXTO,
        font=(FONTE, 12, "bold"),
        command=lambda: gerenciar_imagens(topico),
    ).pack(side="right", padx=(8, 7), pady=6)

    ctk.CTkButton(
        acoes,
        text="＋  Adicionar imagem",
        width=142,
        height=36,
        corner_radius=8,
        fg_color=COR_AZUL,
        hover_color=COR_AZUL_HOVER,
        text_color="white",
        font=(FONTE, 12, "bold"),
        command=lambda: selecionar_imagens(topico),
    ).pack(side="right", pady=6)

    texto = ctk.CTkTextbox(
        card,
        height=altura,
        corner_radius=10,
        border_width=1,
        border_color="#C8D6E0",
        fg_color=COR_INPUT,
        text_color=COR_TEXTO,
        font=(FONTE, 14),
        wrap="word",
    )
    texto.pack(fill="x", padx=18, pady=(0, 18))
    texto.bind("<KeyRelease>", agendar_preview)
    return texto


def criar_campo_vertical(pai, rotulo, placeholder=""):
    bloco = ctk.CTkFrame(pai, fg_color="transparent")
    bloco.pack(fill="x", padx=20, pady=(0, 14))
    ctk.CTkLabel(
        bloco,
        text=rotulo,
        text_color=COR_TEXTO,
        font=(FONTE, 14, "bold"),
    ).pack(anchor="w", pady=(0, 6))
    entrada = ctk.CTkEntry(
        bloco,
        height=46,
        corner_radius=10,
        border_width=1,
        border_color="#C7D5DF",
        fg_color=COR_INPUT,
        text_color=COR_TEXTO,
        placeholder_text=placeholder,
        placeholder_text_color="#8A97A4",
        font=(FONTE, 14),
    )
    entrada.pack(fill="x")
    entrada.bind("<KeyRelease>", agendar_preview)
    return entrada


def criar_texto_vertical(pai, rotulo, altura=88):
    bloco = ctk.CTkFrame(pai, fg_color="transparent")
    bloco.pack(fill="x", padx=20, pady=(0, 16))
    ctk.CTkLabel(
        bloco,
        text=rotulo,
        text_color=COR_TEXTO,
        font=(FONTE, 14, "bold"),
    ).pack(anchor="w", pady=(0, 6))
    texto = ctk.CTkTextbox(
        bloco,
        height=altura,
        corner_radius=10,
        border_width=1,
        border_color="#C7D5DF",
        fg_color=COR_INPUT,
        text_color=COR_TEXTO,
        font=(FONTE, 14),
        wrap="word",
    )
    texto.pack(fill="x")
    texto.bind("<KeyRelease>", agendar_preview)
    return texto


# ------------------------------------------------------------
# Janela principal
# ------------------------------------------------------------
janela = ctk.CTk()
janela.title("LIAP | Sistema de Lições Aprendidas")
tela_largura = janela.winfo_screenwidth()
tela_altura = janela.winfo_screenheight()
largura_inicial = min(1520, max(720, tela_largura - 80))
altura_inicial = min(900, max(560, tela_altura - 100))
posicao_x = max(0, (tela_largura - largura_inicial) // 2)
posicao_y = max(0, (tela_altura - altura_inicial) // 2)
janela.geometry(f"{largura_inicial}x{altura_inicial}+{posicao_x}+{posicao_y}")
janela.minsize(min(960, largura_inicial), min(650, altura_inicial))
janela.configure(fg_color=COR_FUNDO)
aplicar_icone_janela(janela)

# ------------------------------------------------------------
# Sidebar
# ------------------------------------------------------------
sidebar = ctk.CTkFrame(
    janela,
    width=232,
    fg_color=COR_AZUL_ESCURO,
    corner_radius=0,
)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

brand = ctk.CTkFrame(sidebar, fg_color="#123A55", corner_radius=16)
brand.pack(fill="x", padx=14, pady=(16, 20))

logo_side_path = caminho_recurso("logo_nuclep_2.png")
if os.path.exists(logo_side_path):
    img_side = Image.open(logo_side_path)
    logo_side = ctk.CTkImage(light_image=img_side, dark_image=img_side, size=(48, 48))
    ctk.CTkLabel(brand, image=logo_side, text="").pack(side="left", padx=(14, 10), pady=15)

brand_textos = ctk.CTkFrame(brand, fg_color="transparent")
brand_textos.pack(side="left", fill="x", expand=True, pady=14)
ctk.CTkLabel(
    brand_textos,
    text="LIAP",
    text_color="white",
    font=(FONTE, 23, "bold"),
).pack(anchor="w")
ctk.CTkLabel(
    brand_textos,
    text="Lições Aprendidas",
    text_color="#B8D0E0",
    font=(FONTE, 11),
).pack(anchor="w", pady=(1, 0))

ctk.CTkLabel(
    sidebar,
    text="MENU PRINCIPAL",
    text_color="#7799AF",
    font=(FONTE, 10, "bold"),
).pack(anchor="w", padx=22, pady=(0, 8))

botao_nova = ctk.CTkButton(
    sidebar,
    text="＋   Nova lição",
    anchor="w",
    height=48,
    corner_radius=11,
    font=(FONTE, 14, "bold"),
    command=nova_licao,
)
botao_nova.pack(fill="x", padx=14, pady=4)

botao_editar = ctk.CTkButton(
    sidebar,
    text="⌕   Pesquisar e editar",
    anchor="w",
    height=48,
    corner_radius=11,
    font=(FONTE, 14, "bold"),
    command=abrir_modulo_edicao,
)
botao_editar.pack(fill="x", padx=14, pady=4)

botao_preview = ctk.CTkButton(
    sidebar,
    text="◫   Ocultar prévia",
    anchor="w",
    height=48,
    corner_radius=11,
    font=(FONTE, 14, "bold"),
    command=alternar_preview,
)
botao_preview.pack(fill="x", padx=14, pady=4)

configurar_botao_sidebar(botao_nova, ativo=True)
configurar_botao_sidebar(botao_editar, ativo=False)
configurar_botao_sidebar(botao_preview, ativo=False)

sidebar_rodape = ctk.CTkFrame(sidebar, fg_color="#102F45", corner_radius=12)
sidebar_rodape.pack(side="bottom", fill="x", padx=14, pady=16)
ctk.CTkLabel(
    sidebar_rodape,
    text="AMBIENTE INTERNO",
    text_color="#8FB0C5",
    font=(FONTE, 10, "bold"),
).pack(anchor="w", padx=13, pady=(11, 2))
ctk.CTkLabel(
    sidebar_rodape,
    text="Gestão de conhecimento",
    text_color="#D7E5EE",
    font=(FONTE, 12, "bold"),
).pack(anchor="w", padx=13)
ctk.CTkLabel(
    sidebar_rodape,
    text="Revisões  •  PDF  •  Evidências",
    text_color="#7898AD",
    font=(FONTE, 11),
).pack(anchor="w", padx=13, pady=(2, 11))

# ------------------------------------------------------------
# Área principal / Topbar
# ------------------------------------------------------------
conteudo = ctk.CTkFrame(janela, fg_color=COR_FUNDO, corner_radius=0)
conteudo.pack(side="left", fill="both", expand=True)

topbar = ctk.CTkFrame(conteudo, height=96, fg_color="white", corner_radius=0)
topbar.pack(fill="x")
topbar.pack_propagate(False)

texto_topo = ctk.CTkFrame(topbar, fg_color="transparent")
texto_topo.pack(side="left", fill="y", padx=24)
ctk.CTkLabel(
    texto_topo,
    text="GESTÃO DO CONHECIMENTO",
    text_color=COR_AZUL_VIVO,
    font=(FONTE, 10, "bold"),
).pack(anchor="w", pady=(12, 0))
ctk.CTkLabel(
    texto_topo,
    text="Sistema de Lições Aprendidas",
    text_color=COR_TEXTO,
    font=(FONTE, 22, "bold"),
).pack(anchor="w", pady=(1, 0))
label_contexto_relatorio = ctk.CTkLabel(
    texto_topo,
    text="Nova lição  •  documento ainda não emitido",
    text_color=COR_TEXTO_2,
    font=(FONTE, 12),
)
label_contexto_relatorio.pack(anchor="w", pady=(1, 0))

acoes_topo = ctk.CTkFrame(topbar, fg_color="transparent")
acoes_topo.pack(side="right", fill="y", padx=20)

logo_top_path = caminho_recurso("logo_nuclep.png")
if os.path.exists(logo_top_path):
    img_top = Image.open(logo_top_path)
    ratio = img_top.width / max(img_top.height, 1)
    logo_h = 36
    logo_w = min(135, int(logo_h * ratio))
    logo_top = ctk.CTkImage(light_image=img_top, dark_image=img_top, size=(logo_w, logo_h))
    label_logo_top = ctk.CTkLabel(acoes_topo, image=logo_top, text="")
    label_logo_top.pack(side="right", padx=(16, 0), pady=31)

label_status_topo = ctk.CTkLabel(
    acoes_topo,
    text="REV 00  •  PRÉVIA",
    height=34,
    corner_radius=9,
    fg_color=COR_STATUS_PREVIA_BG,
    text_color=COR_STATUS_PREVIA_TEXTO,
    font=(FONTE, 12, "bold"),
    padx=12,
)
label_status_topo.pack(side="right", pady=31)

ctk.CTkFrame(conteudo, height=1, fg_color="#E1E7ED", corner_radius=0).pack(fill="x")

# ------------------------------------------------------------
# Corpo
# ------------------------------------------------------------
body = ctk.CTkFrame(conteudo, fg_color=COR_FUNDO, corner_radius=0)
body.pack(fill="both", expand=True)

formulario = ctk.CTkScrollableFrame(
    body,
    fg_color=COR_FUNDO,
    corner_radius=0,
    scrollbar_button_color="#B8C5D0",
    scrollbar_button_hover_color="#9EAFBD",
)
formulario.pack(side="left", fill="both", expand=True, padx=(8, 4), pady=8)

preview_col = ctk.CTkFrame(body, fg_color=COR_FUNDO, width=505, corner_radius=0)
preview_col.pack(side="right", fill="y", padx=(4, 10), pady=8)
preview_col.pack_propagate(False)

preview = ctk.CTkFrame(
    preview_col,
    fg_color="white",
    corner_radius=18,
    border_width=1,
    border_color=COR_BORDA,
)
preview.pack(fill="both", expand=True)

# Fluxo visual do preenchimento
etapas = ctk.CTkFrame(formulario, fg_color="transparent")
etapas.pack(fill="x", padx=16, pady=(8, 0))
for coluna in range(3):
    etapas.grid_columnconfigure(coluna, weight=1)

for coluna, (texto_etapa, cor_fundo, cor_texto) in enumerate((
    ("01  IDENTIFICAR", COR_AZUL, "white"),
    ("02  DESCREVER", "#DFEAF1", COR_AZUL),
    ("03  REVISAR E EMITIR", "#E5F2ED", COR_VERDE),
)):
    ctk.CTkLabel(
        etapas,
        text=texto_etapa,
        height=36,
        corner_radius=10,
        fg_color=cor_fundo,
        text_color=cor_texto,
        font=(FONTE, 10, "bold"),
    ).grid(
        row=0,
        column=coluna,
        sticky="ew",
        padx=(0 if coluna == 0 else 4, 0 if coluna == 2 else 4),
    )

# ------------------------------------------------------------
# Identificação
# ------------------------------------------------------------
card_id = criar_card_secao(
    formulario,
    "Identificação do relatório",
    "Informações básicas que aparecem na capa e no controle de emissão.",
)

id_grid = ctk.CTkFrame(card_id, fg_color="transparent")
id_grid.pack(fill="x", padx=22, pady=(0, 8))
id_grid.grid_columnconfigure(0, weight=1)
id_grid.grid_columnconfigure(1, weight=1)

entrada_titulo = criar_campo_grid(
    id_grid,
    "Título",
    0,
    0,
    2,
    "Ex: Melhoria do processo de corte em cantoneiras espessas",
)
entrada_setor = criar_campo_grid(id_grid, "Setor", 1, 0, 1, "Ex: IT, Produção, Qualidade...")
entrada_frente_area = criar_campo_grid(id_grid, "Frente/Área", 1, 1, 1, "Ex: Corte, PCP, Manutenção...")
entrada_responsavel = criar_campo_grid(id_grid, "Elaborado por", 2, 0, 1, "Nome de quem elaborou")
entrada_periodo = criar_campo_grid(id_grid, "Período", 2, 1, 1, "Ex: Agosto de 2026")
entrada_data = criar_campo_grid(id_grid, "Data", 3, 0, 1, "dd/mm/aaaa")
entrada_data.insert(0, datetime.now().strftime("%d/%m/%Y"))

# ------------------------------------------------------------
# Conteúdo da lição
# ------------------------------------------------------------
secao_desc = ctk.CTkFrame(formulario, fg_color="transparent")
secao_desc.pack(fill="x", padx=20, pady=(22, 5))
ctk.CTkLabel(
    secao_desc,
    text="CONTEÚDO DA LIÇÃO",
    text_color=COR_AZUL_VIVO,
    font=(FONTE, 10, "bold"),
).pack(anchor="w")
ctk.CTkLabel(
    secao_desc,
    text="Descrição da lição aprendida",
    text_color=COR_TEXTO,
    font=(FONTE, 20, "bold"),
).pack(anchor="w", pady=(2, 0))
label_descricao_secao = ctk.CTkLabel(
    secao_desc,
    text="Registre o fato, o impacto, o aprendizado e a ação de forma objetiva. Anexe evidências quando necessário.",
    text_color=COR_TEXTO_2,
    font=(FONTE, 12),
    justify="left",
    anchor="w",
    wraplength=600,
)
label_descricao_secao.pack(fill="x", anchor="w", pady=(4, 0))
secao_desc.bind(
    "<Configure>",
    lambda event: label_descricao_secao.configure(wraplength=max(220, event.width - 4)),
)

texto_contexto = criar_topico_card(
    formulario, 1, "Contexto", 1,
    "Qual era o cenário, necessidade ou condição que originou a situação?",
    124,
)
texto_situacao = criar_topico_card(
    formulario, 2, "Situação observada", 2,
    "O que aconteceu na prática? Descreva a condição observada.",
    124,
)
texto_impacto = criar_topico_card(
    formulario, 3, "Impacto no processo", 3,
    "Quais efeitos ocorreram em tempo, qualidade, custo, segurança ou produtividade?",
    124,
)
texto_aprendizado = criar_topico_card(
    formulario, 4, "Lição aprendida", 4,
    "Qual conhecimento deve ser levado para situações futuras semelhantes?",
    124,
)
texto_acao = criar_topico_card(
    formulario, 5, "Ação recomendada", 5,
    "O que deve ser padronizado, alterado ou acompanhado a partir desta lição?",
    124,
)

card_final = criar_card_secao(
    formulario,
    "Encerramento e responsabilidade",
    "Defina quem deve conduzir a ação e registre observações complementares.",
)
entrada_responsavel_acao = criar_campo_vertical(
    card_final,
    "Responsável pela ação",
    "Nome da pessoa, equipe ou setor responsável",
)
texto_observacoes = criar_texto_vertical(card_final, "Observações gerais", altura=100)

# Rodapé de ação
acoes_form = ctk.CTkFrame(
    formulario,
    fg_color="white",
    corner_radius=16,
    border_width=1,
    border_color=COR_BORDA,
)
acoes_form.pack(fill="x", padx=16, pady=(18, 26))

ctk.CTkButton(
    acoes_form,
    text="↻  Atualizar prévia",
    command=atualizar_preview_agora,
    height=50,
    width=184,
    corner_radius=11,
    fg_color="white",
    hover_color="#EEF3F6",
    text_color=COR_AZUL,
    border_width=1,
    border_color="#C8D7E1",
    font=(FONTE, 14, "bold"),
).pack(side="left", padx=(12, 0), pady=12)

botao_emitir = ctk.CTkButton(
    acoes_form,
    text="✓  Concluir e emitir REV 0",
    command=emitir_relatorio,
    height=50,
    corner_radius=11,
    fg_color=COR_VERDE,
    hover_color=COR_VERDE_HOVER,
    font=(FONTE, 15, "bold"),
)
botao_emitir.pack(side="right", fill="x", expand=True, padx=12, pady=12)

# ------------------------------------------------------------
# Preview
# ------------------------------------------------------------
preview_header = ctk.CTkFrame(preview, fg_color="transparent")
preview_header.pack(fill="x", padx=20, pady=(18, 10))

preview_title_box = ctk.CTkFrame(preview_header, fg_color="transparent")
preview_title_box.pack(fill="x")
ctk.CTkLabel(
    preview_title_box,
    text="DOCUMENTO",
    text_color=COR_AZUL_VIVO,
    font=(FONTE, 9, "bold"),
).pack(anchor="w")
ctk.CTkLabel(
    preview_title_box,
    text="Prévia do documento",
    text_color=COR_TEXTO,
    font=(FONTE, 18, "bold"),
).pack(anchor="w", pady=(2, 0))
ctk.CTkLabel(
    preview_title_box,
    text="Visualização automática do PDF",
    text_color=COR_TEXTO_2,
    font=(FONTE, 11),
).pack(anchor="w", pady=(2, 0))

label_preview_status = ctk.CTkLabel(
    preview_header,
    text="REV 00  •  NÃO EMITIDO",
    height=32,
    corner_radius=8,
    fg_color=COR_STATUS_PREVIA_BG,
    text_color=COR_STATUS_PREVIA_TEXTO,
    font=(FONTE, 11, "bold"),
    padx=10,
)
label_preview_status.pack(anchor="w", pady=(8, 0))

nav = ctk.CTkFrame(preview, fg_color="#F3F7F9", corner_radius=11)
nav.pack(fill="x", padx=18, pady=(4, 12))

ctk.CTkButton(
    nav,
    text="‹",
    width=36,
    height=36,
    corner_radius=9,
    command=pagina_anterior,
    fg_color="white",
    hover_color="#E1EAF0",
    text_color=COR_TEXTO,
    font=(FONTE, 21, "bold"),
).pack(side="left", padx=5, pady=5)

label_pagina = ctk.CTkLabel(
    nav,
    text="Página -",
    text_color=COR_TEXTO_2,
    font=(FONTE, 12, "bold"),
)
label_pagina.pack(side="left", expand=True)

ctk.CTkButton(
    nav,
    text="›",
    width=36,
    height=36,
    corner_radius=9,
    command=proxima_pagina,
    fg_color="white",
    hover_color="#E1EAF0",
    text_color=COR_TEXTO,
    font=(FONTE, 21, "bold"),
).pack(side="right", padx=5, pady=5)

viewer = ctk.CTkFrame(
    preview,
    fg_color=COR_VIEWER,
    corner_radius=12,
    border_width=1,
    border_color="#D4DEE6",
)
viewer.pack(fill="both", expand=True, padx=18, pady=(0, 18))

label_preview = ctk.CTkLabel(
    viewer,
    text="Gerando prévia...",
    text_color=COR_TEXTO_2,
    fg_color=COR_VIEWER,
    corner_radius=8,
    font=(FONTE, 13),
)
label_preview.pack(fill="both", expand=True, padx=10, pady=10)

atualizar_modo_interface()
janela.bind("<Configure>", ajustar_layout_responsivo, add="+")
janela.after(100, ajustar_layout_responsivo)
janela.after(500, agendar_preview)
janela.mainloop()
