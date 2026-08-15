import hashlib
import json
import os
import sys
import tempfile
from datetime import datetime

import customtkinter as ctk
import fitz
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
            text=f"{n} evidência" if n == 1 else f"{n} evidências",
            fg_color="#EAF2F8",
            text_color="#1F4E79",
        )
    else:
        status_labels[topico].configure(
            text="Sem evidência",
            fg_color="#F1F4F7",
            text_color="#667482",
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
    popup.transient(janela)
    popup.grab_set()
    aplicar_icone_janela(popup)

    area = ctk.CTkScrollableFrame(popup, fg_color="#f4f6f8")
    area.pack(fill="both", expand=True, padx=14, pady=14)
    entradas = []

    def reconstruir():
        for w in area.winfo_children():
            w.destroy()
        entradas.clear()
        if not imagens_anexadas[topico]:
            ctk.CTkLabel(area, text="Nenhuma figura anexada.").pack(pady=30)
            return
        for i, fig in enumerate(imagens_anexadas[topico]):
            row = ctk.CTkFrame(area, fg_color="white", corner_radius=10)
            row.pack(fill="x", pady=6)
            nome = os.path.basename(fig["path"])
            ctk.CTkLabel(row, text=f"Figura {i+1} do tópico - {nome}", font=("Segoe UI", 14, "bold"), anchor="w").pack(fill="x", padx=12, pady=(10, 2))
            ent = ctk.CTkEntry(row, height=34)
            ent.insert(0, fig.get("titulo", ""))
            ent.pack(fill="x", padx=12, pady=(0, 8))
            entradas.append((i, ent))
            ctk.CTkButton(row, text="Remover", width=90, fg_color="#b84a4a", hover_color="#993d3d", command=lambda idx=i: remover(idx)).pack(anchor="e", padx=12, pady=(0, 10))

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
    ctk.CTkButton(popup, text="Salvar títulos", command=salvar_titulos, height=40, fg_color="#1F4E79", hover_color="#163A5A").pack(fill="x", padx=14, pady=(0, 14))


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
    popup.grab_set()
    popup.transient(janela)
    aplicar_icone_janela(popup)
    popup.update_idletasks()
    x = janela.winfo_x() + janela.winfo_width() // 2 - 285
    y = janela.winfo_y() + janela.winfo_height() // 2 - 158
    popup.geometry(f"570x315+{x}+{y}")

    frame = ctk.CTkFrame(popup, fg_color="white", corner_radius=14)
    frame.pack(fill="both", expand=True, padx=15, pady=15)
    topo = ctk.CTkFrame(frame, fg_color="white")
    topo.pack(fill="x", padx=20, pady=(20, 10))
    ctk.CTkLabel(topo, text="✓", width=42, height=42, corner_radius=21, fg_color="#22c55e", text_color="white", font=("Segoe UI", 24, "bold")).pack(side="left", padx=(0, 12))
    texts = ctk.CTkFrame(topo, fg_color="white")
    texts.pack(side="left", fill="x", expand=True)
    ctk.CTkLabel(texts, text=f"Revisão {revisao} emitida com sucesso!", text_color="#111827", font=("Segoe UI", 21, "bold")).pack(anchor="w")
    ctk.CTkLabel(texts, text="O PDF oficial foi salvo e registrado no controle.", text_color="#6b7280", font=("Segoe UI", 14)).pack(anchor="w")
    box = ctk.CTkTextbox(frame, height=70, corner_radius=8, border_width=1, border_color="#d1d5db", fg_color="#f9fafb", text_color="#111827", font=("Consolas", 12))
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
    ctk.CTkButton(botoes, text="Abrir PDF", command=abrir_pdf, fg_color="#1F4E79", hover_color="#163A5A").pack(side="left")
    ctk.CTkButton(botoes, text="Abrir pasta", command=abrir_pasta, fg_color="#e5e7eb", hover_color="#d1d5db", text_color="#111827").pack(side="left", padx=8)
    ctk.CTkButton(botoes, text="OK", command=popup.destroy, width=90, fg_color="#22c55e", hover_color="#16a34a").pack(side="right")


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


def abrir_modulo_edicao():
    itens = listar_relatorios_editaveis(BASE_DIR)
    popup = ctk.CTkToplevel(janela)
    popup.title("Editar Lições Aprendidas anteriores")
    popup.geometry("850x600")
    popup.transient(janela)
    popup.grab_set()
    aplicar_icone_janela(popup)

    ctk.CTkLabel(popup, text="Relatórios editáveis", font=("Segoe UI", 23, "bold"), text_color="#1F4E79").pack(anchor="w", padx=20, pady=(18, 2))
    ctk.CTkLabel(popup, text="A edição sempre cria uma nova revisão e preserva o PDF anterior.", text_color="#6b7280").pack(anchor="w", padx=20, pady=(0, 12))
    area = ctk.CTkScrollableFrame(popup, fg_color="#eef2f5")
    area.pack(fill="both", expand=True, padx=18, pady=(0, 18))

    if not itens:
        ctk.CTkLabel(area, text="Ainda não há relatórios emitidos pela versão com controle de revisão.\nOs DOCX antigos permanecem como legado e não possuem fonte editável.", justify="center").pack(pady=80)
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

    for item in itens:
        card = ctk.CTkFrame(area, fg_color="white", corner_radius=10)
        card.pack(fill="x", pady=6)
        texto = f"{item.get('numero_relatorio')}  |  REV {item.get('revisao_atual')}\n{item.get('titulo', '')}"
        ctk.CTkLabel(card, text=texto, justify="left", anchor="w", font=("Segoe UI", 14, "bold")).pack(side="left", fill="x", expand=True, padx=14, pady=12)
        ctk.CTkButton(card, text="Editar", width=90, command=lambda n=item.get('numero_relatorio'): carregar(n), fg_color="#1F4E79", hover_color="#163A5A").pack(side="right", padx=12)


# ============================================================
# INTERFACE — LIAP / Lições Aprendidas
# ============================================================

# Paleta principal
COR_AZUL_ESCURO = "#0F2E46"
COR_AZUL = "#1F4E79"
COR_AZUL_HOVER = "#173B5C"
COR_AZUL_CLARO = "#EAF2F8"
COR_FUNDO = "#F3F6F9"
COR_CARD = "#FFFFFF"
COR_BORDA = "#DCE4EC"
COR_TEXTO = "#17212B"
COR_TEXTO_2 = "#667482"
COR_INPUT = "#F8FAFC"
COR_VERDE = "#198754"
COR_VERDE_HOVER = "#146C43"
COR_STATUS_EMITIDO = "#198754"
COR_STATUS_PREVIA_BG = "#FFF3CD"
COR_STATUS_PREVIA_TEXTO = "#7A5B00"
COR_VIEWER = "#E7EBEF"

FONTE = "Segoe UI"


def configurar_botao_sidebar(botao, ativo=False):
    if ativo:
        botao.configure(
            fg_color="#1F5A88",
            hover_color="#25699D",
            text_color="white",
            border_width=0,
        )
    else:
        botao.configure(
            fg_color="transparent",
            hover_color="#173D5B",
            text_color="#DDE8F2",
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
        height=44,
        corner_radius=9,
        border_width=1,
        border_color="#C9D4DE",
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
        corner_radius=14,
        border_width=1,
        border_color=COR_BORDA,
    )
    card.pack(fill="x", padx=16, pady=(16, 0))

    cab = ctk.CTkFrame(card, fg_color="transparent")
    cab.pack(fill="x", padx=22, pady=(18, 12))
    ctk.CTkLabel(
        cab,
        text=titulo,
        text_color=COR_AZUL,
        font=(FONTE, 20, "bold"),
    ).pack(anchor="w")
    if subtitulo:
        ctk.CTkLabel(
            cab,
            text=subtitulo,
            text_color=COR_TEXTO_2,
            font=(FONTE, 13),
        ).pack(anchor="w", pady=(3, 0))

    return card


def criar_topico_card(pai, numero, titulo, topico, dica, altura=118):
    card = ctk.CTkFrame(
        pai,
        fg_color=COR_CARD,
        corner_radius=14,
        border_width=1,
        border_color=COR_BORDA,
    )
    card.pack(fill="x", padx=16, pady=7)

    topo = ctk.CTkFrame(card, fg_color="transparent")
    topo.pack(fill="x", padx=18, pady=(15, 8))

    numero_badge = ctk.CTkLabel(
        topo,
        text=f"{numero:02d}",
        width=38,
        height=34,
        corner_radius=9,
        fg_color=COR_AZUL_CLARO,
        text_color=COR_AZUL,
        font=(FONTE, 14, "bold"),
    )
    numero_badge.pack(side="left", padx=(0, 11))

    textos = ctk.CTkFrame(topo, fg_color="transparent")
    textos.pack(side="left", fill="x", expand=True)
    ctk.CTkLabel(
        textos,
        text=titulo,
        text_color=COR_TEXTO,
        font=(FONTE, 15, "bold"),
    ).pack(anchor="w")
    ctk.CTkLabel(
        textos,
        text=dica,
        text_color=COR_TEXTO_2,
        font=(FONTE, 12),
    ).pack(anchor="w", pady=(2, 0))

    status = ctk.CTkLabel(
        topo,
        text="Nenhuma figura",
        height=32,
        corner_radius=8,
        fg_color="#F1F4F7",
        text_color=COR_TEXTO_2,
        font=(FONTE, 12, "bold"),
        padx=10,
    )
    status.pack(side="right", padx=(8, 0))
    status_labels[topico] = status

    ctk.CTkButton(
        topo,
        text="Gerenciar",
        width=88,
        height=34,
        corner_radius=8,
        fg_color="#F1F4F7",
        hover_color="#E4E9EE",
        text_color=COR_TEXTO,
        font=(FONTE, 12, "bold"),
        command=lambda: gerenciar_imagens(topico),
    ).pack(side="right", padx=(8, 0))

    ctk.CTkButton(
        topo,
        text="＋ Evidência",
        width=102,
        height=34,
        corner_radius=8,
        fg_color=COR_AZUL_CLARO,
        hover_color="#DCEAF5",
        text_color=COR_AZUL,
        font=(FONTE, 12, "bold"),
        command=lambda: selecionar_imagens(topico),
    ).pack(side="right", padx=(8, 0))

    texto = ctk.CTkTextbox(
        card,
        height=altura,
        corner_radius=9,
        border_width=1,
        border_color="#CAD5DF",
        fg_color=COR_INPUT,
        text_color=COR_TEXTO,
        font=(FONTE, 14),
        wrap="word",
    )
    texto.pack(fill="x", padx=18, pady=(0, 16))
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
        height=44,
        corner_radius=9,
        border_width=1,
        border_color="#CAD5DF",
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
        corner_radius=9,
        border_width=1,
        border_color="#CAD5DF",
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
janela.geometry("1520x900")
janela.minsize(1240, 740)
janela.configure(fg_color=COR_FUNDO)
aplicar_icone_janela(janela)

# ------------------------------------------------------------
# Sidebar
# ------------------------------------------------------------
sidebar = ctk.CTkFrame(
    janela,
    width=225,
    fg_color=COR_AZUL_ESCURO,
    corner_radius=0,
)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

brand = ctk.CTkFrame(sidebar, fg_color="transparent")
brand.pack(fill="x", padx=18, pady=(22, 22))

logo_side_path = caminho_recurso("logo_nuclep_2.png")
if os.path.exists(logo_side_path):
    img_side = Image.open(logo_side_path)
    logo_side = ctk.CTkImage(light_image=img_side, dark_image=img_side, size=(58, 58))
    ctk.CTkLabel(brand, image=logo_side, text="").pack(anchor="w")

ctk.CTkLabel(
    brand,
    text="LIAP",
    text_color="white",
    font=(FONTE, 28, "bold"),
).pack(anchor="w", pady=(8, 0))
ctk.CTkLabel(
    brand,
    text="Lições Aprendidas",
    text_color="#BFD2E3",
    font=(FONTE, 13),
).pack(anchor="w")

ctk.CTkFrame(sidebar, height=1, fg_color="#2C4C63", corner_radius=0).pack(fill="x", padx=18, pady=(0, 14))

ctk.CTkLabel(
    sidebar,
    text="NAVEGAÇÃO",
    text_color="#7FA0B8",
    font=(FONTE, 11, "bold"),
).pack(anchor="w", padx=22, pady=(0, 8))

botao_nova = ctk.CTkButton(
    sidebar,
    text="＋   Nova lição",
    anchor="w",
    height=46,
    corner_radius=9,
    font=(FONTE, 14, "bold"),
    command=nova_licao,
)
botao_nova.pack(fill="x", padx=14, pady=4)

botao_editar = ctk.CTkButton(
    sidebar,
    text="▣   Editar anteriores",
    anchor="w",
    height=46,
    corner_radius=9,
    font=(FONTE, 14, "bold"),
    command=abrir_modulo_edicao,
)
botao_editar.pack(fill="x", padx=14, pady=4)

configurar_botao_sidebar(botao_nova, ativo=True)
configurar_botao_sidebar(botao_editar, ativo=False)

sidebar_rodape = ctk.CTkFrame(sidebar, fg_color="transparent")
sidebar_rodape.pack(side="bottom", fill="x", padx=18, pady=18)
ctk.CTkFrame(sidebar_rodape, height=1, fg_color="#2C4C63", corner_radius=0).pack(fill="x", pady=(0, 12))
ctk.CTkLabel(
    sidebar_rodape,
    text="Sistema interno",
    text_color="#A7BDCE",
    font=(FONTE, 12, "bold"),
).pack(anchor="w")
ctk.CTkLabel(
    sidebar_rodape,
    text="Controle de revisões • PDF",
    text_color="#708FA7",
    font=(FONTE, 11),
).pack(anchor="w", pady=(2, 0))

# ------------------------------------------------------------
# Área principal / Topbar
# ------------------------------------------------------------
conteudo = ctk.CTkFrame(janela, fg_color=COR_FUNDO, corner_radius=0)
conteudo.pack(side="left", fill="both", expand=True)

topbar = ctk.CTkFrame(conteudo, height=86, fg_color="white", corner_radius=0)
topbar.pack(fill="x")
topbar.pack_propagate(False)

texto_topo = ctk.CTkFrame(topbar, fg_color="transparent")
texto_topo.pack(side="left", fill="y", padx=24)
ctk.CTkLabel(
    texto_topo,
    text="Sistema de Lições Aprendidas",
    text_color=COR_TEXTO,
    font=(FONTE, 23, "bold"),
).pack(anchor="w", pady=(16, 0))
label_contexto_relatorio = ctk.CTkLabel(
    texto_topo,
    text="Nova lição  •  documento ainda não emitido",
    text_color=COR_TEXTO_2,
    font=(FONTE, 12),
)
label_contexto_relatorio.pack(anchor="w", pady=(2, 0))

acoes_topo = ctk.CTkFrame(topbar, fg_color="transparent")
acoes_topo.pack(side="right", fill="y", padx=20)

logo_top_path = caminho_recurso("logo_nuclep.png")
if os.path.exists(logo_top_path):
    img_top = Image.open(logo_top_path)
    ratio = img_top.width / max(img_top.height, 1)
    logo_h = 36
    logo_w = min(135, int(logo_h * ratio))
    logo_top = ctk.CTkImage(light_image=img_top, dark_image=img_top, size=(logo_w, logo_h))
    ctk.CTkLabel(acoes_topo, image=logo_top, text="").pack(side="right", padx=(16, 0), pady=28)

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
label_status_topo.pack(side="right", pady=28)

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
    corner_radius=14,
    border_width=1,
    border_color=COR_BORDA,
)
preview.pack(fill="both", expand=True)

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
secao_desc.pack(fill="x", padx=18, pady=(20, 3))
ctk.CTkLabel(
    secao_desc,
    text="Descrição da lição aprendida",
    text_color=COR_TEXTO,
    font=(FONTE, 20, "bold"),
).pack(anchor="w")
ctk.CTkLabel(
    secao_desc,
    text="Registre o fato, o impacto, o aprendizado e a ação de forma objetiva. Anexe evidências quando necessário.",
    text_color=COR_TEXTO_2,
    font=(FONTE, 12),
).pack(anchor="w", pady=(3, 0))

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
acoes_form = ctk.CTkFrame(formulario, fg_color="transparent")
acoes_form.pack(fill="x", padx=16, pady=(18, 26))

ctk.CTkButton(
    acoes_form,
    text="↻  Atualizar prévia",
    command=atualizar_preview_agora,
    height=52,
    width=170,
    corner_radius=10,
    fg_color="#E8EDF2",
    hover_color="#DCE3E9",
    text_color=COR_TEXTO,
    font=(FONTE, 14, "bold"),
).pack(side="left")

botao_emitir = ctk.CTkButton(
    acoes_form,
    text="✓  Concluir e emitir REV 0",
    command=emitir_relatorio,
    height=52,
    corner_radius=10,
    fg_color=COR_VERDE,
    hover_color=COR_VERDE_HOVER,
    font=(FONTE, 15, "bold"),
)
botao_emitir.pack(side="right", fill="x", expand=True, padx=(10, 0))

# ------------------------------------------------------------
# Preview
# ------------------------------------------------------------
preview_header = ctk.CTkFrame(preview, fg_color="transparent")
preview_header.pack(fill="x", padx=18, pady=(16, 8))

preview_title_box = ctk.CTkFrame(preview_header, fg_color="transparent")
preview_title_box.pack(side="left", fill="x", expand=True)
ctk.CTkLabel(
    preview_title_box,
    text="Prévia do documento",
    text_color=COR_TEXTO,
    font=(FONTE, 18, "bold"),
).pack(anchor="w")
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
label_preview_status.pack(side="right")

nav = ctk.CTkFrame(preview, fg_color="#F8FAFC", corner_radius=9)
nav.pack(fill="x", padx=16, pady=(4, 10))

ctk.CTkButton(
    nav,
    text="‹",
    width=36,
    height=36,
    corner_radius=7,
    command=pagina_anterior,
    fg_color="#E9EEF3",
    hover_color="#DCE4EB",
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
    corner_radius=7,
    command=proxima_pagina,
    fg_color="#E9EEF3",
    hover_color="#DCE4EB",
    text_color=COR_TEXTO,
    font=(FONTE, 21, "bold"),
).pack(side="right", padx=5, pady=5)

viewer = ctk.CTkFrame(preview, fg_color=COR_VIEWER, corner_radius=10)
viewer.pack(fill="both", expand=True, padx=16, pady=(0, 16))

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
janela.after(500, agendar_preview)
janela.mainloop()
