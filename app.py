import os
import sys
import subprocess
import argparse
import tempfile
from typing import Optional, List, Dict, Any, Tuple

# Adiciona o diretório atual ao path para importar core
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

from core.viagem_parser import (
    calcular_dia_e_nome_arquivo,
    extrair_dados_documento,
    reaplicar_dados_viagem,
)
from core.word_generator import (
    gerar_documento_word,
    converter_docx_para_pdf,
    DEFAULT_CARRO_NOME,
    DEFAULT_CARRO_LUGARES,
    DEFAULT_VAN_NOME,
    DEFAULT_VAN_LUGARES,
    DEFAULT_ONIBUS_NOME,
    DEFAULT_ONIBUS_LUGARES,
    VEICULOS_PADRAO,
)
from core.version import VERSION

def get_resource_path(relative_path: str) -> str:
    """
    Retorna o caminho absoluto para recursos, funcionando tanto em desenvolvimento
    quanto quando empacotado como executável (.exe) pelo PyInstaller.
    """
    if hasattr(sys, "_MEIPASS"):
        # Executável gerado pelo PyInstaller
        base_path = getattr(sys, "_MEIPASS")
    else:
        base_path = CURRENT_DIR
    return os.path.join(base_path, relative_path)

def distribuir_passageiros_excedentes(
    passageiros_todos: List[Dict[str, Any]],
    vagas_principal: int,
    alvo_total: int,
    viagens_extras: List[Dict[str, Any]],
) -> Tuple[int, List[Dict[str, Any]], int]:
    """
    Distribui os passageiros além de `vagas_principal` (até `alvo_total`) sequencialmente
    entre os veículos em `viagens_extras`.
    Retorna `(qtd_principal, extras_atualizados, qtd_de_fora)`.
    """
    qtd_principal = min(vagas_principal, alvo_total, len(passageiros_todos))
    excedentes = list(passageiros_todos[qtd_principal:alvo_total])
    cursor = 0
    extras_atualizados: List[Dict[str, Any]] = []
    for ext in viagens_extras:
        novo_ext = dict(ext)
        cap = int(novo_ext.get("lugares", 0))
        alocados = excedentes[cursor:cursor + cap] if cap > 0 else []
        novo_ext["passageiros"] = alocados
        cursor += len(alocados)
        extras_atualizados.append(novo_ext)
    sobra = max(0, len(excedentes) - cursor)
    return qtd_principal, extras_atualizados, sobra


def processar_arquivo(
    file_path: str,
    output_dir: Optional[str] = None,
    template_path: Optional[str] = None,
    viagens_extras: Optional[List[Dict[str, Any]]] = None,
    dados_override: Optional[Dict[str, Any]] = None,
    formato: str = "docx",
) -> str:
    """
    Função principal de processamento de um documento (PDF, Word, Excel, CSV ou XPS)
    para gerar a lista de viagem em Word (.docx) ou PDF (.pdf).
    """
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Arquivo não encontrado: {file_path}")

    if not template_path:
        template_path = get_resource_path("modelo_base.docx")

    if not os.path.isfile(template_path):
        # Tenta procurar na pasta do script
        alt_path = os.path.join(CURRENT_DIR, "modelo_base.docx")
        if os.path.isfile(alt_path):
            template_path = alt_path
        else:
            raise FileNotFoundError(f"Arquivo modelo base não encontrado: {template_path}")

    # Extrai os dados do documento (ou usa os dados já ajustados na interface)
    dados = dados_override if dados_override is not None else extrair_dados_documento(file_path)

    # Determina o diretório de saída
    if not output_dir:
        output_dir = os.path.dirname(os.path.abspath(file_path))

    output_filename = dados["filename_sugerido"]
    formato_norm = (formato or "docx").strip().lower()

    if formato_norm == "pdf":
        base_nome = os.path.splitext(output_filename)[0]
        pdf_output_path = os.path.join(output_dir, f"{base_nome}.pdf")
        fd, temp_docx = tempfile.mkstemp(suffix=".docx", prefix="viagem_tmp_")
        os.close(fd)
        try:
            gerar_documento_word(dados, template_path, temp_docx, viagens_extras=viagens_extras)
            converter_docx_para_pdf(temp_docx, pdf_output_path)
            return pdf_output_path
        finally:
            if os.path.exists(temp_docx):
                try:
                    os.remove(temp_docx)
                except Exception:
                    pass

    output_path = os.path.join(output_dir, output_filename)
    gerar_documento_word(dados, template_path, output_path, viagens_extras=viagens_extras)
    return output_path

def limpar_residuos_atualizacao():
    """Remove arquivos residuais de atualizações (.old e .new) se existirem."""
    try:
        if getattr(sys, "frozen", False):
            exe_path = os.path.abspath(sys.executable)
            for ext in (".old", ".new"):
                res_file = exe_path + ext
                if os.path.exists(res_file):
                    try:
                        os.remove(res_file)
                    except Exception:
                        pass
    except Exception:
        pass

# ==========================================
# INTERFACE GRÁFICA (DESKTOP GUI PARA WINDOWS)
# ==========================================
def iniciar_gui():
    limpar_residuos_atualizacao()
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title(f"Gerador de Listas de Viagens - Word (v{VERSION})")
    root.geometry("790x740")
    root.minsize(700, 680)

    # Cores e Estilo
    bg_color = "#f4f6f9"
    card_bg = "#ffffff"
    primary_color = "#1e3a8a"
    accent_color = "#0284c7"
    text_color = "#1f2937"
    muted_color = "#6b7280"

    root.configure(bg=bg_color)

    style = ttk.Style()
    style.theme_use("clam")

    # Configuração de estilos TTK
    style.configure("TLabel", background=bg_color, foreground=text_color, font=("Segoe UI", 10))
    style.configure("Card.TFrame", background=card_bg, relief="flat")
    style.configure("Title.TLabel", background=bg_color, foreground=primary_color, font=("Segoe UI", 16, "bold"))
    style.configure("Subtitle.TLabel", background=bg_color, foreground=muted_color, font=("Segoe UI", 10))
    style.configure("CardTitle.TLabel", background=card_bg, foreground=primary_color, font=("Segoe UI", 11, "bold"))
    style.configure("CardBody.TLabel", background=card_bg, foreground=text_color, font=("Segoe UI", 10))
    style.configure("InfoVal.TLabel", background=card_bg, foreground="#0369a1", font=("Segoe UI", 10, "bold"))

    style.configure("Action.TButton", font=("Segoe UI", 11, "bold"), background=primary_color, foreground="white", borderwidth=0, padding=10)
    style.map("Action.TButton", background=[("active", "#1e40af"), ("disabled", "#9ca3af")])

    style.configure("PdfAction.TButton", font=("Segoe UI", 11, "bold"), background="#b91c1c", foreground="white", borderwidth=0, padding=10)
    style.map("PdfAction.TButton", background=[("active", "#991b1b"), ("disabled", "#9ca3af")])

    style.configure("Secondary.TButton", font=("Segoe UI", 9), background="#e2e8f0", foreground=text_color, padding=5)
    style.map("Secondary.TButton", background=[("active", "#cbd5e1")])

    style.configure("Update.TButton", font=("Segoe UI", 9, "bold"), background="#0284c7", foreground="white", borderwidth=0, padding=6)
    style.map("Update.TButton", background=[("active", "#0369a1"), ("disabled", "#9ca3af")])

    # Variáveis da interface
    pdf_path_var = tk.StringVar(value="")
    output_dir_var = tk.StringVar(value="")
    status_var = tk.StringVar(value="Selecione um documento (PDF, Word, Excel ou XPS) para começar.")
    extracted_data = {}
    last_generated_file = {"path": ""}

    # Layout Principal
    main_frame = tk.Frame(root, bg=bg_color, padx=18, pady=14)
    main_frame.pack(fill="both", expand=True)

    # Cabeçalho do App
    header_frame = tk.Frame(main_frame, bg=bg_color)
    header_frame.pack(fill="x", pady=(0, 10))

    header_text_frame = tk.Frame(header_frame, bg=bg_color)
    header_text_frame.pack(side="left", fill="x", expand=True)

    lbl_title = ttk.Label(header_text_frame, text="Gerador de Listas de Viagens", style="Title.TLabel")
    lbl_title.pack(anchor="w")

    def abrir_janela_atualizacao():
        import threading
        from core.updater import executar_atualizacao, is_frozen, GITHUB_REPO, obter_versao_local

        modal = tk.Toplevel(root)
        modal.title("Atualização")
        modal.geometry("480x230")
        modal.resizable(False, False)
        modal.configure(bg=bg_color)
        modal.transient(root)
        modal.grab_set()

        try:
            root_x = root.winfo_rootx()
            root_y = root.winfo_rooty()
            root_w = root.winfo_width()
            root_h = root.winfo_height()
            modal.geometry(f"+{root_x + max(0, (root_w - 480) // 2)}+{root_y + max(0, (root_h - 230) // 2)}")
        except Exception:
            pass

        frame_m = tk.Frame(modal, bg=bg_color, padx=20, pady=20)
        frame_m.pack(fill="both", expand=True)

        lbl_m_title = ttk.Label(frame_m, text="Atualização do Aplicativo", style="Title.TLabel", font=("Segoe UI", 12, "bold"))
        lbl_m_title.pack(anchor="w", pady=(0, 4))

        tipo_str = "Executável (.exe)" if is_frozen() else "Código-Fonte / Script"
        versao_local = obter_versao_local()
        lbl_m_info = ttk.Label(
            frame_m,
            text=f"Versão Atual: v{versao_local} ({tipo_str}) | GitHub: {GITHUB_REPO}",
            style="Subtitle.TLabel",
            font=("Segoe UI", 9)
        )
        lbl_m_info.pack(anchor="w", pady=(0, 12))

        lbl_m_status = ttk.Label(
            frame_m,
            text="Clique em 'Procurar Atualização' para verificar se há uma nova versão no GitHub.",
            style="CardBody.TLabel",
            wraplength=430
        )
        lbl_m_status.pack(anchor="w", pady=(0, 10))

        prog_bar = ttk.Progressbar(frame_m, mode="indeterminate", length=430)
        prog_bar.pack(fill="x", pady=(0, 15))

        btn_modal_box = tk.Frame(frame_m, bg=bg_color)
        btn_modal_box.pack(fill="x")

        def atualizar_ui(msg, pct):
            def _apply():
                lbl_m_status.config(text=msg)
                if pct >= 0:
                    prog_bar.config(mode="determinate", value=pct)
                else:
                    prog_bar.config(mode="indeterminate")
                    prog_bar.start(10)
            modal.after(0, _apply)

        def iniciar_atualizacao():
            btn_iniciar.config(state="disabled")
            btn_fechar.config(state="disabled")
            prog_bar.config(mode="indeterminate")
            prog_bar.start(10)
            lbl_m_status.config(text="Procurando atualizações no GitHub...")

            def worker_verificacao():
                from core.updater import (
                    verificar_se_tem_atualizacao,
                    aplicar_atualizacao_executavel,
                    atualizar_codigo_fonte,
                    reiniciar_programa,
                    is_frozen
                )
                tem_atualizacao, msg_verif, url_down = verificar_se_tem_atualizacao(atualizar_ui)

                def _apos_verificacao():
                    prog_bar.stop()
                    if not tem_atualizacao:
                        lbl_m_status.config(text=msg_verif)
                        btn_fechar.config(state="normal")
                        btn_iniciar.config(state="normal", text="Procurar Novamente")
                        messagebox.showinfo("Atualização", msg_verif, parent=modal)
                    else:
                        lbl_m_status.config(text=f"{msg_verif}\nAguardando início...")

                        # Mensagem informativa solicitada pelo usuário
                        messagebox.showinfo(
                            "Atualização Encontrada",
                            f"{msg_verif}\n\n"
                            "O programa vai atualizar e vai abrir automaticamente.\n\n"
                            "Por favor, aguarde até que o programa abra novamente.",
                            parent=modal
                        )

                        # Inicia o download e aplicação da nova versão
                        btn_iniciar.config(state="disabled")
                        btn_fechar.config(state="disabled")
                        prog_bar.config(mode="indeterminate")
                        prog_bar.start(10)
                        lbl_m_status.config(text="Baixando atualização... Por favor, aguarde o programa reiniciar sozinho.")

                        def worker_download():
                            if is_frozen():
                                if url_down:
                                    sucesso, msg = aplicar_atualizacao_executavel(url_down, atualizar_ui)
                                else:
                                    sucesso, msg = False, "URL do executável não foi encontrada nas Releases."
                            else:
                                sucesso, msg = atualizar_codigo_fonte(atualizar_ui)
                                if sucesso:
                                    atualizar_ui("Reiniciando aplicativo...", 100)
                                    reiniciar_programa()

                            def _falha():
                                prog_bar.stop()
                                lbl_m_status.config(text=f"Erro na atualização: {msg}")
                                btn_fechar.config(state="normal")
                                btn_iniciar.config(state="normal", text="Tentar Novamente")
                                messagebox.showerror("Erro na Atualização", msg, parent=modal)

                            modal.after(0, _falha)

                        threading.Thread(target=worker_download, daemon=True).start()

                modal.after(0, _apos_verificacao)

            threading.Thread(target=worker_verificacao, daemon=True).start()

        btn_iniciar = ttk.Button(btn_modal_box, text="Procurar Atualização", command=iniciar_atualizacao, style="Action.TButton")
        btn_iniciar.pack(side="left", padx=(0, 10))

        btn_fechar = ttk.Button(btn_modal_box, text="Fechar", command=modal.destroy, style="Secondary.TButton")
        btn_fechar.pack(side="right")

    btn_update_app = ttk.Button(
        header_frame,
        text="Atualização",
        command=abrir_janela_atualizacao,
        style="Update.TButton"
    )
    btn_update_app.pack(side="right", anchor="ne", padx=(10, 0), pady=4)

    # Card 1: Seleção de Documento de Origem
    card_pdf = tk.LabelFrame(
        main_frame,
        text=" 1. Documento de Origem (PDF, Word, Excel ou XPS) ",
        bg=card_bg,
        fg=primary_color,
        font=("Segoe UI", 10, "bold"),
        padx=14,
        pady=8,
    )
    card_pdf.pack(fill="x", pady=(0, 8))

    pdf_entry_frame = tk.Frame(card_pdf, bg=card_bg)
    pdf_entry_frame.pack(fill="x")

    pdf_entry = tk.Entry(pdf_entry_frame, textvariable=pdf_path_var, font=("Segoe UI", 10), state="readonly", bg="#f8fafc")
    pdf_entry.pack(side="left", fill="x", expand=True, padx=(0, 10), ipady=4)

    def selecionar_pdf():
        caminho = filedialog.askopenfilename(
            title="Selecionar Documento de Viagem ou Planilha",
            filetypes=[
                ("Documentos Suportados", "*.pdf *.docx *.xlsx *.csv *.xps"),
                ("Arquivos PDF", "*.pdf"),
                ("Documentos Word", "*.docx"),
                ("Planilhas Excel / CSV", "*.xlsx *.csv"),
                ("Documentos XPS", "*.xps"),
                ("Todos os Arquivos", "*.*"),
            ]
        )
        if caminho:
            pdf_path_var.set(caminho)
            # Define o diretório de saída padrão como a pasta do próprio arquivo
            if not output_dir_var.get():
                output_dir_var.set(os.path.dirname(caminho))
            carregar_preview(caminho)

    btn_browse_pdf = ttk.Button(pdf_entry_frame, text="Selecionar Arquivo...", command=selecionar_pdf, style="Secondary.TButton")
    btn_browse_pdf.pack(side="right")

    # Card 2: Pasta de Saída
    card_out = tk.LabelFrame(main_frame, text=" 2. Pasta de Destino do Arquivo Word ", bg=card_bg, fg=primary_color, font=("Segoe UI", 10, "bold"), padx=14, pady=8)
    card_out.pack(fill="x", pady=(0, 8))

    out_entry_frame = tk.Frame(card_out, bg=card_bg)
    out_entry_frame.pack(fill="x")

    out_entry = tk.Entry(out_entry_frame, textvariable=output_dir_var, font=("Segoe UI", 10), state="readonly", bg="#f8fafc")
    out_entry.pack(side="left", fill="x", expand=True, padx=(0, 10), ipady=4)

    def selecionar_pasta():
        pasta = filedialog.askdirectory(title="Selecionar Pasta de Destino")
        if pasta:
            output_dir_var.set(pasta)

    btn_browse_out = ttk.Button(out_entry_frame, text="Alterar Pasta...", command=selecionar_pasta, style="Secondary.TButton")
    btn_browse_out.pack(side="right")

    # Card 3: Informações Detectadas da Viagem (Preview editável)
    card_preview = tk.LabelFrame(main_frame, text=" 3. Dados Detectados da Viagem ", bg=card_bg, fg=primary_color, font=("Segoe UI", 10, "bold"), padx=14, pady=8)
    card_preview.pack(fill="both", expand=True, pady=(0, 8))

    info_grid = tk.Frame(card_preview, bg=card_bg)
    info_grid.pack(fill="both", expand=True)
    info_grid.columnconfigure(1, weight=1)

    destino_var = tk.StringVar(value="")
    data_var = tk.StringVar(value="")
    hora_var = tk.StringVar(value="")
    veiculo_principal_var = tk.StringVar(value=DEFAULT_ONIBUS_NOME)
    vagas_principal_var = tk.StringVar(value=str(DEFAULT_ONIBUS_LUGARES))
    qtd_passageiros_var = tk.StringVar(value="0")

    lbl_dest_t = ttk.Label(info_grid, text="Destino:", style="CardBody.TLabel")
    lbl_dest_t.grid(row=0, column=0, sticky="w", pady=2)
    entry_dest = tk.Entry(info_grid, textvariable=destino_var, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_dest.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=2, ipady=2)

    lbl_data_t = ttk.Label(info_grid, text="Data / Saída:", style="CardBody.TLabel")
    lbl_data_t.grid(row=1, column=0, sticky="w", pady=2)
    data_frame = tk.Frame(info_grid, bg=card_bg)
    data_frame.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=2)
    entry_data = tk.Entry(data_frame, textvariable=data_var, width=12, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_data.pack(side="left", ipady=2)
    lbl_dia_v = ttk.Label(data_frame, text="", style="InfoVal.TLabel")
    lbl_dia_v.pack(side="left", padx=(6, 14))
    ttk.Label(data_frame, text="Saída:", style="CardBody.TLabel").pack(side="left")
    entry_hora = tk.Entry(data_frame, textvariable=hora_var, width=8, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_hora.pack(side="left", padx=(6, 4), ipady=2)
    ttk.Label(data_frame, text="HRS", style="CardBody.TLabel").pack(side="left")

    lbl_veic_t = ttk.Label(info_grid, text="Veículo / Vagas:", style="CardBody.TLabel")
    lbl_veic_t.grid(row=2, column=0, sticky="w", pady=2)
    veic_frame = tk.Frame(info_grid, bg=card_bg)
    veic_frame.grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=2)
    combo_veiculo = ttk.Combobox(
        veic_frame,
        textvariable=veiculo_principal_var,
        values=list(VEICULOS_PADRAO.keys()),
        width=16,
        state="disabled",
        font=("Segoe UI", 10),
    )
    combo_veiculo.pack(side="left")
    ttk.Label(veic_frame, text="Vagas:", style="CardBody.TLabel").pack(side="left", padx=(10, 4))
    spin_vagas = tk.Spinbox(
        veic_frame,
        from_=1,
        to=99,
        textvariable=vagas_principal_var,
        width=4,
        font=("Segoe UI", 10, "bold"),
        bg="#f8fafc",
        state="disabled",
    )
    spin_vagas.pack(side="left", ipady=2)
    ttk.Label(veic_frame, text="Passag.:", style="CardBody.TLabel").pack(side="left", padx=(10, 4))
    spin_qtd_pacs = tk.Spinbox(
        veic_frame,
        from_=0,
        to=999,
        textvariable=qtd_passageiros_var,
        width=4,
        font=("Segoe UI", 10, "bold"),
        bg="#f8fafc",
        state="disabled",
    )
    spin_qtd_pacs.pack(side="left", ipady=2)
    lbl_total_v = ttk.Label(veic_frame, text="-", style="InfoVal.TLabel")
    lbl_total_v.pack(side="left", padx=(8, 0))

    lbl_cols_t = ttk.Label(info_grid, text="Colunas Mapeadas:", style="CardBody.TLabel")
    lbl_cols_t.grid(row=3, column=0, sticky="w", pady=2)
    cols_frame = tk.Frame(info_grid, bg=card_bg)
    cols_frame.grid(row=3, column=1, sticky="ew", padx=(10, 0), pady=2)
    cols_frame.columnconfigure(0, weight=1)
    lbl_cols_v = ttk.Label(cols_frame, text="-", style="CardBody.TLabel", wraplength=340)
    lbl_cols_v.grid(row=0, column=0, sticky="w")
    btn_mapear_cols = ttk.Button(cols_frame, text="Mapear Colunas...", style="Secondary.TButton", state="disabled")
    btn_mapear_cols.grid(row=0, column=1, sticky="e", padx=(8, 0))

    lbl_nome_arq_t = ttk.Label(info_grid, text="Nome do Arquivo Word:", style="CardBody.TLabel")
    lbl_nome_arq_t.grid(row=4, column=0, sticky="w", pady=2)
    lbl_nome_arq_v = ttk.Label(info_grid, text="-", style="InfoVal.TLabel")
    lbl_nome_arq_v.grid(row=4, column=1, sticky="w", padx=10, pady=2)

    def _resolver_vagas_padrao(nome_veic: str) -> Optional[int]:
        chave = " ".join((nome_veic or "").split()).upper()
        if chave in VEICULOS_PADRAO:
            return VEICULOS_PADRAO[chave]
        if chave == "ONIBUS":
            return DEFAULT_ONIBUS_LUGARES
        return None

    def _ao_selecionar_veiculo_principal(_event=None):
        if extracted_data.get("formato_origem") != "tabela_generica":
            return
        vagas_padrao = _resolver_vagas_padrao(veiculo_principal_var.get())
        if vagas_padrao is not None:
            vagas_principal_var.set(str(vagas_padrao))
            total_disp = int(extracted_data.get("total_disponiveis", 0))
            qtd_principal = min(vagas_padrao, total_disp)
            qtd_passageiros_var.set(str(qtd_principal))

    combo_veiculo.bind("<<ComboboxSelected>>", _ao_selecionar_veiculo_principal)

    def atualizar_resumo_nome_arquivo(*_args):
        if not extracted_data:
            return
        dia_sem, nome_arq = calcular_dia_e_nome_arquivo(destino_var.get(), data_var.get())
        lbl_dia_v.config(text=f"({dia_sem})")
        lbl_nome_arq_v.config(text=nome_arq)
        dest_padrao = destino_var.get().strip().upper()
        for cfg in extra_configs:
            if not cfg["destino_manual"]["flag"]:
                cfg["destino"].set(dest_padrao)

    destino_var.trace_add("write", atualizar_resumo_nome_arquivo)
    data_var.trace_add("write", atualizar_resumo_nome_arquivo)

    # Card 4: Viagem Adicional (Carro Pequeno, Van ou Ônibus)
    card_extra = tk.LabelFrame(
        main_frame,
        text=" 4. Viagem Adicional (Acrescentar Folha - Opcional) ",
        bg=card_bg,
        fg=primary_color,
        font=("Segoe UI", 10, "bold"),
        padx=14,
        pady=8,
    )
    card_extra.pack(fill="x", pady=(0, 8))

    extra_grid = tk.Frame(card_extra, bg=card_bg)
    extra_grid.pack(fill="x")
    extra_grid.columnconfigure(2, weight=1)
    extra_grid.columnconfigure(4, weight=1)

    extra_configs = []

    def criar_linha_veiculo_extra(row_idx: int, label_check: str, default_nome: str, default_lugares: int):
        ativo_var = tk.BooleanVar(value=False)
        nome_var = tk.StringVar(value=default_nome)
        destino_extra_var = tk.StringVar(value="")
        lugares_var = tk.StringVar(value=str(default_lugares))
        destino_manual = {"flag": False}

        entry_nome = tk.Entry(
            extra_grid,
            textvariable=nome_var,
            width=15,
            font=("Segoe UI", 10),
            bg="#f8fafc",
            disabledbackground="#f1f5f9",
            disabledforeground="#94a3b8",
        )
        entry_destino = tk.Entry(
            extra_grid,
            textvariable=destino_extra_var,
            width=16,
            font=("Segoe UI", 10),
            bg="#f8fafc",
            disabledbackground="#f1f5f9",
            disabledforeground="#94a3b8",
        )
        spin_lugares = tk.Spinbox(
            extra_grid,
            from_=1,
            to=99,
            textvariable=lugares_var,
            width=4,
            font=("Segoe UI", 10),
            bg="#f8fafc",
            disabledbackground="#f1f5f9",
            disabledforeground="#94a3b8",
        )

        def ao_editar_destino(_event=None):
            if destino_extra_var.get().strip():
                destino_manual["flag"] = True
            else:
                destino_manual["flag"] = False

        entry_destino.bind("<KeyRelease>", ao_editar_destino)

        def atualizar_estado():
            estado = "normal" if ativo_var.get() else "disabled"
            entry_nome.config(state=estado)
            entry_destino.config(state=estado)
            spin_lugares.config(state=estado)
            if ativo_var.get() and not destino_extra_var.get().strip():
                destino_extra_var.set(destino_var.get().strip().upper())

        chk = tk.Checkbutton(
            extra_grid,
            text=label_check,
            variable=ativo_var,
            command=atualizar_estado,
            bg=card_bg,
            activebackground=card_bg,
            fg=text_color,
            font=("Segoe UI", 10, "bold"),
            selectcolor="white",
            cursor="hand2",
        )
        chk.grid(row=row_idx, column=0, sticky="w", padx=(0, 8), pady=4)

        ttk.Label(extra_grid, text="Nome:", style="CardBody.TLabel").grid(row=row_idx, column=1, sticky="w", padx=(0, 4), pady=4)
        entry_nome.grid(row=row_idx, column=2, sticky="ew", padx=(0, 10), pady=4, ipady=2)

        ttk.Label(extra_grid, text="Destino:", style="CardBody.TLabel").grid(row=row_idx, column=3, sticky="w", padx=(0, 4), pady=4)
        entry_destino.grid(row=row_idx, column=4, sticky="ew", padx=(0, 10), pady=4, ipady=2)

        ttk.Label(extra_grid, text="Lugares:", style="CardBody.TLabel").grid(row=row_idx, column=5, sticky="w", padx=(0, 4), pady=4)
        spin_lugares.grid(row=row_idx, column=6, sticky="w", pady=4, ipady=2)

        atualizar_estado()
        extra_configs.append({
            "label": label_check,
            "ativo": ativo_var,
            "nome": nome_var,
            "destino": destino_extra_var,
            "destino_manual": destino_manual,
            "lugares": lugares_var,
        })

    criar_linha_veiculo_extra(0, "Carro Pequeno", DEFAULT_CARRO_NOME, DEFAULT_CARRO_LUGARES)
    criar_linha_veiculo_extra(1, "Van", DEFAULT_VAN_NOME, DEFAULT_VAN_LUGARES)
    criar_linha_veiculo_extra(2, "Ônibus", DEFAULT_ONIBUS_NOME, DEFAULT_ONIBUS_LUGARES)

    lbl_extra_hint = tk.Label(
        card_extra,
        text="Marque para incluir folhas adicionais com o mesmo modelo da viagem principal (pode editar nome, destino e lugares).",
        bg=card_bg,
        fg=muted_color,
        font=("Segoe UI", 8, "italic"),
        anchor="w",
    )
    lbl_extra_hint.pack(fill="x", pady=(3, 0))

    def _formatar_resumo_colunas(dados: Dict[str, Any]) -> str:
        if dados.get("formato_origem") == "mapa_viagem_pdf":
            return "Layout oficial Mapa de Viagem (PageSaúde)"
        cols = dados.get("colunas_origem", [])
        mapa = dados.get("mapeamento_colunas", {})
        nomes_campos = [
            ("nome", "Nome"),
            ("contato", "Contato"),
            ("local", "Local"),
            ("hora", "Hora"),
            ("estabelecimento", "Clínica"),
            ("procedimento", "Proc."),
        ]
        partes = []
        for chave, rotulo in nomes_campos:
            idx = mapa.get(chave)
            if idx is not None and 0 <= idx < len(cols):
                col_txt = cols[idx] or f"Coluna {idx + 1}"
                partes.append(f"{rotulo}: {col_txt}")
        return " | ".join(partes) if partes else "Nenhuma coluna mapeada"

    def abrir_mapeamento_colunas():
        if extracted_data.get("formato_origem") != "tabela_generica":
            return
        cols = extracted_data.get("colunas_origem", [])
        if not cols:
            return

        modal = tk.Toplevel(root)
        modal.title("Mapear Colunas da Planilha")
        modal.geometry("500x410")
        modal.resizable(False, False)
        modal.configure(bg=bg_color)
        modal.transient(root)
        modal.grab_set()

        frame_m = tk.Frame(modal, bg=bg_color, padx=18, pady=16)
        frame_m.pack(fill="both", expand=True)
        frame_m.columnconfigure(1, weight=1)

        ttk.Label(
            frame_m,
            text="Escolha qual coluna do arquivo corresponde a cada campo da viagem:",
            style="CardBody.TLabel",
            wraplength=460,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        opcoes = ["(Não usar)"] + [
            f"{i + 1}. {c if c else f'Coluna {i + 1}'}" for i, c in enumerate(cols)
        ]
        campos_ui = [
            ("nome", "Paciente / Nome *"),
            ("contato", "Telefone / Contato"),
            ("local", "Localidade / Local"),
            ("hora", "Horário (HRS)"),
            ("estabelecimento", "Clínica / Estabelecimento"),
            ("procedimento", "Procedimento"),
            ("tipo", "Tipo (Paciente/Acomp.)"),
        ]
        mapa_atual = extracted_data.get("mapeamento_colunas", {})
        combos: Dict[str, tk.StringVar] = {}

        for r_i, (chave, label_txt) in enumerate(campos_ui, start=1):
            ttk.Label(frame_m, text=label_txt, style="CardBody.TLabel").grid(
                row=r_i, column=0, sticky="w", pady=4, padx=(0, 10)
            )
            var_c = tk.StringVar()
            idx_atual = mapa_atual.get(chave)
            if idx_atual is not None and 0 <= idx_atual < len(cols):
                var_c.set(opcoes[idx_atual + 1])
            else:
                var_c.set(opcoes[0])
            cb = ttk.Combobox(frame_m, textvariable=var_c, values=opcoes, state="readonly")
            cb.grid(row=r_i, column=1, sticky="ew", pady=4)
            combos[chave] = var_c

        clinica_padrao_var = tk.StringVar(value=extracted_data.get("clinica_padrao", ""))
        r_clin = len(campos_ui) + 1
        ttk.Label(frame_m, text="Clínica padrão (se vazia):", style="CardBody.TLabel").grid(
            row=r_clin, column=0, sticky="w", pady=(8, 4), padx=(0, 10)
        )
        tk.Entry(frame_m, textvariable=clinica_padrao_var, font=("Segoe UI", 10), bg="#f8fafc").grid(
            row=r_clin, column=1, sticky="ew", pady=(8, 4), ipady=2
        )

        btn_box_m = tk.Frame(frame_m, bg=bg_color)
        btn_box_m.grid(row=r_clin + 1, column=0, columnspan=2, sticky="ew", pady=(14, 0))

        def aplicar_mapeamento():
            novo_mapa: Dict[str, int] = {}
            for chave, var_c in combos.items():
                sel = var_c.get()
                if sel != opcoes[0] and sel in opcoes:
                    novo_mapa[chave] = opcoes.index(sel) - 1
            if "nome" not in novo_mapa:
                messagebox.showwarning("Atenção", "Selecione a coluna correspondente a 'Paciente / Nome'.", parent=modal)
                return

            tinha_nome = "nome" in extracted_data.get("mapeamento_colunas", {})
            extracted_data["clinica_padrao"] = clinica_padrao_var.get().strip()
            atualizado = reaplicar_dados_viagem(
                extracted_data,
                destino=destino_var.get(),
                data_viagem=data_var.get(),
                hora_saida=hora_var.get(),
                novo_mapeamento=novo_mapa,
            )
            extracted_data.clear()
            extracted_data.update(atualizado)
            total_disp = int(extracted_data.get("total_disponiveis", 0))
            spin_qtd_pacs.config(to=max(0, total_disp))
            try:
                vagas_atual = int(vagas_principal_var.get().strip())
            except ValueError:
                vagas_atual = DEFAULT_ONIBUS_LUGARES
                vagas_principal_var.set(str(vagas_atual))
            qtd_passageiros_var.set(str(min(vagas_atual, total_disp)))
            lbl_total_v.config(text=f"(de {total_disp} no arquivo)")
            lbl_cols_v.config(text=_formatar_resumo_colunas(extracted_data))
            btn_gerar.config(state="normal")
            btn_gerar_pdf.config(state="normal")
            status_var.set("Colunas atualizadas! Escolha gerar em Word ou PDF.")
            modal.destroy()
            if not tinha_nome:
                perguntar_configuracao_veiculo()

        ttk.Button(btn_box_m, text="Aplicar Mapeamento", command=aplicar_mapeamento, style="Action.TButton").pack(side="left")
        ttk.Button(btn_box_m, text="Cancelar", command=modal.destroy, style="Secondary.TButton").pack(side="right")

    btn_mapear_cols.config(command=abrir_mapeamento_colunas)

    def perguntar_configuracao_veiculo():
        if extracted_data.get("formato_origem") != "tabela_generica":
            return

        total_disp = int(extracted_data.get("total_disponiveis", 0))
        modal = tk.Toplevel(root)
        modal.title("Configurar Veículo e Passageiros")
        modal.geometry("490x295")
        modal.resizable(False, False)
        modal.configure(bg=bg_color)
        modal.transient(root)
        modal.grab_set()

        try:
            root_x = root.winfo_rootx()
            root_y = root.winfo_rooty()
            root_w = root.winfo_width()
            root_h = root.winfo_height()
            modal.geometry(f"+{root_x + max(0, (root_w - 490) // 2)}+{root_y + max(0, (root_h - 295) // 2)}")
        except Exception:
            pass

        frame_v = tk.Frame(modal, bg=bg_color, padx=18, pady=16)
        frame_v.pack(fill="both", expand=True)
        frame_v.columnconfigure(1, weight=1)

        ttk.Label(
            frame_v,
            text=f"Foram encontrados {total_disp} passageiros no documento.\nInforme os dados do veículo para esta viagem:",
            style="CardBody.TLabel",
            wraplength=450,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        veic_atual = veiculo_principal_var.get().strip() or DEFAULT_ONIBUS_NOME
        v_var = tk.StringVar(value=veic_atual)
        vag_var = tk.StringVar(value=vagas_principal_var.get().strip() or str(DEFAULT_ONIBUS_LUGARES))
        qtd_var = tk.StringVar(value=qtd_passageiros_var.get().strip() or str(min(DEFAULT_ONIBUS_LUGARES, total_disp)))

        ttk.Label(frame_v, text="1. Qual veículo será usado?", style="CardBody.TLabel").grid(row=1, column=0, sticky="w", pady=5, padx=(0, 10))
        cb_veic = ttk.Combobox(frame_v, textvariable=v_var, values=list(VEICULOS_PADRAO.keys()), font=("Segoe UI", 10))
        cb_veic.grid(row=1, column=1, sticky="ew", pady=5)

        ttk.Label(frame_v, text="2. Quantas vagas tem no veículo?", style="CardBody.TLabel").grid(row=2, column=0, sticky="w", pady=5, padx=(0, 10))
        sp_vag = tk.Spinbox(frame_v, from_=1, to=99, textvariable=vag_var, width=8, font=("Segoe UI", 10, "bold"), bg="#f8fafc")
        sp_vag.grid(row=2, column=1, sticky="w", pady=5, ipady=2)

        ttk.Label(frame_v, text="3. Quantos passageiros colocar na viagem?", style="CardBody.TLabel").grid(row=3, column=0, sticky="w", pady=5, padx=(0, 10))
        qtd_box = tk.Frame(frame_v, bg=bg_color)
        qtd_box.grid(row=3, column=1, sticky="w", pady=5)
        sp_qtd = tk.Spinbox(qtd_box, from_=0, to=max(0, total_disp), textvariable=qtd_var, width=8, font=("Segoe UI", 10, "bold"), bg="#f8fafc")
        sp_qtd.pack(side="left", ipady=2)
        ttk.Label(qtd_box, text=f"de {total_disp} disponíveis", style="CardBody.TLabel").pack(side="left", padx=(8, 0))

        def ao_mudar_veiculo_modal(_event=None):
            padrao = _resolver_vagas_padrao(v_var.get())
            if padrao is not None:
                vag_var.set(str(padrao))
                qtd_var.set(str(min(padrao, total_disp)))

        cb_veic.bind("<<ComboboxSelected>>", ao_mudar_veiculo_modal)

        tk.Label(
            frame_v,
            text="Ao selecionar o veículo as vagas e a quantidade são preenchidas automaticamente (editáveis).",
            bg=bg_color,
            fg=muted_color,
            font=("Segoe UI", 8, "italic"),
            wraplength=450,
            anchor="w",
            justify="left",
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 12))

        btn_box_v = tk.Frame(frame_v, bg=bg_color)
        btn_box_v.grid(row=5, column=0, columnspan=2, sticky="ew")

        def confirmar_veiculo():
            nome_veic = v_var.get().strip().upper()
            if not nome_veic:
                messagebox.showwarning("Atenção", "Informe qual veículo será usado.", parent=modal)
                return
            try:
                vagas_n = int(vag_var.get().strip())
                qtd_n = int(qtd_var.get().strip())
            except ValueError:
                messagebox.showwarning("Atenção", "Vagas e quantidade de passageiros devem ser números inteiros.", parent=modal)
                return
            if vagas_n <= 0:
                messagebox.showwarning("Atenção", "A quantidade de vagas do veículo deve ser maior que zero.", parent=modal)
                return
            if qtd_n < 0 or qtd_n > total_disp:
                messagebox.showwarning("Atenção", f"A quantidade de passageiros deve estar entre 0 e {total_disp}.", parent=modal)
                return

            veiculo_principal_var.set(nome_veic)
            vagas_principal_var.set(str(vagas_n))
            qtd_passageiros_var.set(str(qtd_n))
            atualizado = reaplicar_dados_viagem(
                extracted_data,
                veiculo_titulo=nome_veic,
                vagas_veiculo=vagas_n,
                qtd_passageiros=min(qtd_n, vagas_n),
            )
            extracted_data.clear()
            extracted_data.update(atualizado)
            modal.destroy()

        ttk.Button(btn_box_v, text="Confirmar", command=confirmar_veiculo, style="Action.TButton").pack(side="left")
        ttk.Button(btn_box_v, text="Fechar", command=modal.destroy, style="Secondary.TButton").pack(side="right")

    def carregar_preview(caminho_arquivo):
        try:
            dados = extrair_dados_documento(caminho_arquivo, permitir_mapeamento_incompleto=True)
            extracted_data.clear()
            extracted_data.update(dados)

            entry_dest.config(state="normal")
            entry_data.config(state="normal")
            entry_hora.config(state="normal")

            destino_var.set(dados["destino"])
            data_var.set(dados["data_viagem"])
            hora_var.set(dados["hora_saida"])
            lbl_dia_v.config(text=f"({dados['dia_semana']})")
            lbl_cols_v.config(text=_formatar_resumo_colunas(dados))
            lbl_nome_arq_v.config(text=dados["filename_sugerido"])

            for cfg in extra_configs:
                cfg["destino_manual"]["flag"] = False
                cfg["destino"].set(dados["destino"])

            if dados.get("formato_origem") == "tabela_generica":
                total_disp = int(dados.get("total_disponiveis", 0))
                combo_veiculo.config(state="normal")
                spin_vagas.config(state="normal")
                spin_qtd_pacs.config(state="normal", to=max(0, total_disp))
                veiculo_principal_var.set(DEFAULT_ONIBUS_NOME)
                vagas_principal_var.set(str(DEFAULT_ONIBUS_LUGARES))
                qtd_passageiros_var.set(str(min(DEFAULT_ONIBUS_LUGARES, total_disp)))
                lbl_total_v.config(text=f"(de {total_disp} no arquivo)")
                btn_mapear_cols.config(state="normal")
            else:
                combo_veiculo.config(state="disabled")
                spin_vagas.config(state="disabled")
                spin_qtd_pacs.config(state="disabled")
                veiculo_principal_var.set(DEFAULT_ONIBUS_NOME)
                vagas_principal_var.set("-")
                qtd_passageiros_var.set(str(dados["total_passageiros"]))
                lbl_total_v.config(text=f"({dados['total_passageiros']} no mapa)")
                btn_mapear_cols.config(state="disabled")

            if dados.get("formato_origem") == "tabela_generica" and "nome" not in dados.get("mapeamento_colunas", {}):
                btn_gerar.config(state="disabled")
                btn_gerar_pdf.config(state="disabled")
                status_var.set("Selecione a coluna de Nome/Paciente para continuar.")
                messagebox.showinfo(
                    "Mapear Colunas",
                    "O documento foi lido, mas não identificamos automaticamente a coluna de Nome/Paciente.\n"
                    "Selecione as colunas correspondentes na próxima janela.",
                )
                abrir_mapeamento_colunas()
            else:
                btn_gerar.config(state="normal")
                btn_gerar_pdf.config(state="normal")
                status_var.set("Arquivo analisado com sucesso! Confira os dados e escolha gerar em Word ou PDF.")
                if dados.get("formato_origem") == "tabela_generica":
                    perguntar_configuracao_veiculo()
        except Exception as e:
            messagebox.showerror("Erro ao ler arquivo", f"Não foi possível ler as informações do documento:\n{e}")
            status_var.set("Erro ao analisar o arquivo selecionado.")

    # Ações de Abertura do Arquivo
    def abrir_arquivo_gerado():
        caminho = last_generated_file.get("path")
        if caminho and os.path.exists(caminho):
            if sys.platform.startswith("win"):
                os.startfile(caminho)
            elif sys.platform.startswith("darwin"):
                subprocess.call(["open", caminho])
            else:
                subprocess.call(["xdg-open", caminho])

    def abrir_pasta_gerada():
        caminho = last_generated_file.get("path")
        if caminho and os.path.exists(caminho):
            pasta = os.path.dirname(caminho)
            if sys.platform.startswith("win"):
                os.startfile(pasta)
            elif sys.platform.startswith("darwin"):
                subprocess.call(["open", pasta])
            else:
                subprocess.call(["xdg-open", pasta])

    def mostrar_sucesso_geracao(output_file: str, viagens_extras: Optional[List[Dict[str, Any]]] = None):
        dialog = tk.Toplevel(root)
        dialog.title("Viagem Gerada!")
        dialog_h = 255 if viagens_extras else 230
        dialog.geometry(f"520x{dialog_h}")
        dialog.resizable(False, False)
        dialog.configure(bg=bg_color)
        dialog.transient(root)
        dialog.grab_set()

        try:
            root_x = root.winfo_rootx()
            root_y = root.winfo_rooty()
            root_w = root.winfo_width()
            root_h = root.winfo_height()
            dialog.geometry(f"+{root_x + max(0, (root_w - 520) // 2)}+{root_y + max(0, (root_h - dialog_h) // 2)}")
        except Exception:
            pass

        content_frame = tk.Frame(dialog, bg=bg_color, padx=20, pady=20)
        content_frame.pack(fill="both", expand=True)

        eh_pdf = output_file.lower().endswith(".pdf")
        titulo_modal = "Documento PDF Criado com Sucesso!" if eh_pdf else "Documento Word Criado com Sucesso!"
        lbl_t = ttk.Label(
            content_frame,
            text=titulo_modal,
            style="Title.TLabel",
            font=("Segoe UI", 12, "bold")
        )
        lbl_t.pack(anchor="w", pady=(0, 6))

        nome_arq = os.path.basename(output_file)
        lbl_f = ttk.Label(
            content_frame,
            text=f"Arquivo: {nome_arq}",
            style="InfoVal.TLabel",
            font=("Segoe UI", 10, "bold")
        )
        lbl_f.pack(anchor="w", pady=(0, 4))

        if viagens_extras:
            partes_ext = []
            for v in viagens_extras:
                pacs_v = v.get("passageiros") or []
                if pacs_v:
                    partes_ext.append(f"{v['nome']} ({len(pacs_v)}/{v['lugares']} lugares)")
                else:
                    partes_ext.append(f"{v['nome']} ({v['lugares']} lugares)")
            resumo_extras = ", ".join(partes_ext)
            lbl_ext = ttk.Label(
                content_frame,
                text=f"Folhas extras: {resumo_extras}",
                style="CardBody.TLabel",
                wraplength=480,
                font=("Segoe UI", 9, "bold")
            )
            lbl_ext.pack(anchor="w", pady=(0, 4))

        lbl_c = ttk.Label(
            content_frame,
            text=f"Salvo em: {output_file}",
            style="CardBody.TLabel",
            wraplength=480,
            font=("Segoe UI", 9)
        )
        lbl_c.pack(anchor="w", pady=(0, 16))

        btn_box = tk.Frame(content_frame, bg=bg_color)
        btn_box.pack(fill="x")

        def on_abrir():
            abrir_arquivo_gerado()
            dialog.destroy()

        def on_pasta():
            abrir_pasta_gerada()
            dialog.destroy()

        btn_abrir = ttk.Button(
            btn_box,
            text="📄 Abrir PDF Gerado" if eh_pdf else "📄 Abrir Viagem Gerada",
            command=on_abrir,
            style="PdfAction.TButton" if eh_pdf else "Action.TButton"
        )
        btn_abrir.pack(side="left", padx=(0, 10))

        btn_pasta = ttk.Button(
            btn_box,
            text="📁 Abrir Pasta",
            command=on_pasta,
            style="Secondary.TButton"
        )
        btn_pasta.pack(side="left", padx=(0, 10))

        btn_fechar = ttk.Button(
            btn_box,
            text="Fechar",
            command=dialog.destroy,
            style="Secondary.TButton"
        )
        btn_fechar.pack(side="right")

    # Ações e Botão de Gerar
    btn_frame = tk.Frame(main_frame, bg=bg_color)
    btn_frame.pack(fill="x", pady=(0, 10))

    def coletar_viagens_extras() -> List[Dict[str, Any]]:
        extras = []
        dest_padrao = destino_var.get().strip().upper()
        for cfg in extra_configs:
            if not cfg["ativo"].get():
                continue
            nome = cfg["nome"].get().strip().upper()
            if not nome:
                raise ValueError(f"Informe o título/nome para '{cfg['label']}'.")
            destino_ext = cfg["destino"].get().strip().upper() or dest_padrao
            lug_raw = cfg["lugares"].get().strip()
            try:
                lugares = int(lug_raw)
            except ValueError:
                raise ValueError(f"A quantidade de lugares para '{nome}' deve ser um número inteiro.")
            if lugares <= 0:
                raise ValueError(f"A quantidade de lugares para '{nome}' deve ser maior que zero.")
            extras.append({"nome": nome, "destino": destino_ext, "lugares": lugares})
        return extras

    def acao_gerar(formato: str = "docx"):
        caminho_arquivo = pdf_path_var.get()
        pasta_saida = output_dir_var.get()
        if not caminho_arquivo:
            messagebox.showwarning("Atenção", "Por favor, selecione primeiro um documento de origem.")
            return
        if not pasta_saida:
            messagebox.showwarning("Atenção", "Por favor, selecione a pasta de destino.")
            return
        if extracted_data.get("formato_origem") == "tabela_generica" and "nome" not in extracted_data.get("mapeamento_colunas", {}):
            messagebox.showwarning("Atenção", "Mapeie a coluna de 'Paciente / Nome' antes de gerar o arquivo.")
            abrir_mapeamento_colunas()
            return

        try:
            viagens_extras = coletar_viagens_extras()
        except ValueError as ve:
            messagebox.showwarning("Atenção", str(ve))
            return

        veiculo_titulo_arg = None
        vagas_veiculo_arg = None
        qtd_passageiros_arg = None
        if extracted_data.get("formato_origem") == "tabela_generica":
            veic_txt = veiculo_principal_var.get().strip().upper()
            if not veic_txt:
                messagebox.showwarning("Atenção", "Informe qual veículo será usado na viagem.")
                return
            total_disp = int(extracted_data.get("total_disponiveis", 0))
            try:
                vagas_n = int(vagas_principal_var.get().strip())
                qtd_n = int(qtd_passageiros_var.get().strip())
            except ValueError:
                messagebox.showwarning("Atenção", "Vagas e quantidade de passageiros devem ser números inteiros.")
                return
            if vagas_n <= 0:
                messagebox.showwarning("Atenção", "A quantidade de vagas do veículo deve ser maior que zero.")
                return
            if qtd_n < 0 or qtd_n > total_disp:
                messagebox.showwarning("Atenção", f"A quantidade de passageiros deve estar entre 0 e {total_disp}.")
                return

            if qtd_n > vagas_n:
                alvo_total = qtd_n
            elif qtd_n == vagas_n and total_disp > vagas_n:
                alvo_total = total_disp
            else:
                alvo_total = qtd_n

            if alvo_total > vagas_n:
                restantes = alvo_total - vagas_n
                if viagens_extras:
                    jogar_no_extra = messagebox.askyesno(
                        "Passageiros Excedentes",
                        f"A quantidade de passageiros ({alvo_total}) é maior que as poltronas do veículo principal ({vagas_n}).\n"
                        f"Restam {restantes} passageiro(s).\n\n"
                        "Deseja jogar os passageiros restantes no(s) veículo(s) adicional(is)?",
                    )
                    if jogar_no_extra:
                        todos_pacs = extracted_data.get("passageiros_todos") or extracted_data.get("passageiros", [])
                        qtd_n, viagens_extras, sobra = distribuir_passageiros_excedentes(
                            todos_pacs,
                            vagas_principal=vagas_n,
                            alvo_total=alvo_total,
                            viagens_extras=viagens_extras,
                        )
                        if sobra > 0:
                            messagebox.showwarning(
                                "Passageiros de Fora",
                                f"Mesmo completando o(s) veículo(s) adicional(is), ainda ficaram {sobra} passageiro(s) de fora.",
                            )
                    else:
                        qtd_n = min(vagas_n, total_disp)
                else:
                    quer_adicionar = messagebox.askyesno(
                        "Poltronas Insuficientes",
                        f"A quantidade de passageiros ({alvo_total}) é maior que as poltronas do veículo principal ({vagas_n}).\n"
                        f"Ficam {restantes} passageiro(s) de fora.\n\n"
                        "Deseja adicionar uma viagem adicional?",
                    )
                    if quer_adicionar:
                        status_var.set("Marque uma viagem adicional no item 4 e clique novamente em gerar.")
                        return
                    qtd_n = min(vagas_n, total_disp)

            veiculo_titulo_arg = veic_txt
            vagas_veiculo_arg = vagas_n
            qtd_passageiros_arg = qtd_n

        try:
            btn_gerar.config(state="disabled")
            btn_gerar_pdf.config(state="disabled")
            status_var.set("Gerando documento PDF..." if formato == "pdf" else "Gerando documento Word...")
            root.update_idletasks()

            dados_finais = reaplicar_dados_viagem(
                extracted_data,
                destino=destino_var.get(),
                data_viagem=data_var.get(),
                hora_saida=hora_var.get(),
                veiculo_titulo=veiculo_titulo_arg,
                vagas_veiculo=vagas_veiculo_arg,
                qtd_passageiros=qtd_passageiros_arg,
            )
            extracted_data.clear()
            extracted_data.update(dados_finais)

            output_file = processar_arquivo(
                caminho_arquivo,
                output_dir=pasta_saida,
                viagens_extras=viagens_extras,
                dados_override=dados_finais,
                formato=formato,
            )
            last_generated_file["path"] = output_file

            status_var.set(f"Sucesso! Arquivo gerado: {os.path.basename(output_file)}")
            btn_abrir_arq.config(text="Abrir PDF Gerado" if formato == "pdf" else "Abrir Documento Word")
            btn_abrir_arq.pack(side="left", padx=(0, 10))
            btn_abrir_pasta.pack(side="left")

            mostrar_sucesso_geracao(output_file, viagens_extras=viagens_extras)
        except Exception as e:
            messagebox.showerror("Erro ao Gerar Documento", f"Ocorreu um erro ao gerar o arquivo:\n{e}")
            status_var.set("Erro ao gerar o documento.")
        finally:
            btn_gerar.config(state="normal")
            btn_gerar_pdf.config(state="normal")

    btn_frame.columnconfigure(0, weight=1)
    btn_frame.columnconfigure(1, weight=1)

    btn_gerar = ttk.Button(
        btn_frame,
        text="Gerar Documento Word (.docx)",
        command=lambda: acao_gerar("docx"),
        style="Action.TButton",
        state="disabled",
    )
    btn_gerar.grid(row=0, column=0, sticky="ew", padx=(0, 6), ipady=4)

    btn_gerar_pdf = ttk.Button(
        btn_frame,
        text="Gerar Documento PDF (.pdf)",
        command=lambda: acao_gerar("pdf"),
        style="PdfAction.TButton",
        state="disabled",
    )
    btn_gerar_pdf.grid(row=0, column=1, sticky="ew", padx=(6, 0), ipady=4)

    # Botões auxiliares pós-geração
    pos_frame = tk.Frame(main_frame, bg=bg_color)
    pos_frame.pack(fill="x", pady=(0, 10))

    btn_abrir_arq = ttk.Button(pos_frame, text="Abrir Documento Word", command=abrir_arquivo_gerado, style="Secondary.TButton")
    btn_abrir_pasta = ttk.Button(pos_frame, text="Abrir Pasta de Destino", command=abrir_pasta_gerada, style="Secondary.TButton")

    # Barra de Status inferior
    lbl_status = tk.Label(main_frame, textvariable=status_var, bg=bg_color, fg=muted_color, font=("Segoe UI", 9, "italic"), anchor="w")
    lbl_status.pack(fill="x", side="bottom")

    root.mainloop()

# ==========================================
# EXECUÇÃO VIA TERMINAL OU GUI
# ==========================================
def _parse_extra_cli(spec: str) -> Dict[str, Any]:
    if ":" not in spec:
        raise ValueError(f"Formato inválido para --extra '{spec}'. Use NOME:LUGARES (ex: 'VAN:15' ou 'VAN:15:UBAÍ').")
    partes = spec.split(":", 2)
    nome = partes[0].strip().upper()
    lug_str = partes[1].strip()
    destino = partes[2].strip().upper() if len(partes) > 2 else ""
    if not nome:
        raise ValueError("O nome da viagem adicional não pode ficar vazio.")
    lugares = int(lug_str)
    if lugares <= 0:
        raise ValueError("A quantidade de lugares deve ser maior que zero.")
    res: Dict[str, Any] = {"nome": nome, "lugares": lugares}
    if destino:
        res["destino"] = destino
    return res


def main():
    if len(sys.argv) > 1:
        if sys.argv[1] in ("--atualizar", "--update", "-u"):
            from core.updater import executar_atualizacao_cli
            sys.exit(executar_atualizacao_cli())

        # Modo linha de comando (CLI)
        parser = argparse.ArgumentParser(description="Gerador de Listas de Viagens - Word (.docx)")
        parser.add_argument("arquivo", help="Caminho para o arquivo de origem (PDF, Word .docx, Excel .xlsx/.csv ou XPS)")
        parser.add_argument("output_dir", nargs="?", default=None, help="Pasta de destino (opcional)")
        parser.add_argument("--carro", action="store_true", help="Acrescentar folha de Carro Pequeno (6 lugares)")
        parser.add_argument("--van", action="store_true", help="Acrescentar folha de Van (15 lugares)")
        parser.add_argument("--onibus", action="store_true", help="Acrescentar folha de Ônibus (26 lugares)")
        parser.add_argument(
            "--extra",
            action="append",
            default=[],
            metavar="NOME:LUGARES",
            help="Acrescentar folha adicional customizada (ex: 'CARRO PEQUENO:6')",
        )
        parser.add_argument("--veiculo", default=None, help="Nome do veículo principal (ex: 'VAN', 'ÔNIBUS')")
        parser.add_argument("--vagas", type=int, default=None, help="Quantidade de vagas do veículo principal")
        parser.add_argument("--qtd-passageiros", type=int, default=None, help="Quantidade de passageiros do documento a incluir")
        parser.add_argument("--pdf", action="store_true", help="Gerar o arquivo final em PDF (.pdf) em vez de Word (.docx)")
        args = parser.parse_args()

        viagens_extras = []
        try:
            if args.carro:
                viagens_extras.append({"nome": DEFAULT_CARRO_NOME, "lugares": DEFAULT_CARRO_LUGARES})
            if args.van:
                viagens_extras.append({"nome": DEFAULT_VAN_NOME, "lugares": DEFAULT_VAN_LUGARES})
            if args.onibus:
                viagens_extras.append({"nome": DEFAULT_ONIBUS_NOME, "lugares": DEFAULT_ONIBUS_LUGARES})
            for item in args.extra:
                viagens_extras.append(_parse_extra_cli(item))
        except Exception as e:
            print(f"Erro nos parâmetros: {e}", file=sys.stderr)
            sys.exit(1)

        print(f"Processando arquivo: {args.arquivo}")
        try:
            dados_override = None
            if args.veiculo or args.vagas is not None or args.qtd_passageiros is not None:
                dados_cli = extrair_dados_documento(args.arquivo)
                veic_cli = args.veiculo.strip().upper() if args.veiculo else None
                vagas_cli = args.vagas
                if vagas_cli is None and veic_cli and veic_cli in VEICULOS_PADRAO:
                    vagas_cli = VEICULOS_PADRAO[veic_cli]
                qtd_cli = args.qtd_passageiros
                if qtd_cli is None and vagas_cli is not None:
                    qtd_cli = min(vagas_cli, int(dados_cli.get("total_disponiveis", 0)))
                dados_override = reaplicar_dados_viagem(
                    dados_cli,
                    veiculo_titulo=veic_cli,
                    vagas_veiculo=vagas_cli,
                    qtd_passageiros=qtd_cli,
                )
            out_file = processar_arquivo(
                args.arquivo,
                output_dir=args.output_dir,
                viagens_extras=viagens_extras,
                dados_override=dados_override,
                formato="pdf" if args.pdf else "docx",
            )
            print(f"Sucesso! Arquivo gerado em: {out_file}")
        except Exception as e:
            print(f"Erro: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        # Modo gráfico (GUI)
        iniciar_gui()

if __name__ == "__main__":
    main()
