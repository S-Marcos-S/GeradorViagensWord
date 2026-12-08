import os
import sys
import subprocess
import argparse
from typing import Optional, List, Dict, Any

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
    DEFAULT_CARRO_NOME,
    DEFAULT_CARRO_LUGARES,
    DEFAULT_VAN_NOME,
    DEFAULT_VAN_LUGARES,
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

def processar_arquivo(
    file_path: str,
    output_dir: Optional[str] = None,
    template_path: Optional[str] = None,
    viagens_extras: Optional[List[Dict[str, Any]]] = None,
    dados_override: Optional[Dict[str, Any]] = None,
) -> str:
    """
    Função principal de processamento de um documento (PDF, Word, Excel, CSV ou XPS)
    para gerar a lista de viagem em Word (.docx).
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
    output_path = os.path.join(output_dir, output_filename)

    # Gera o documento Word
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
    root.geometry("720x810")
    root.minsize(640, 740)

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
    main_frame = tk.Frame(root, bg=bg_color, padx=20, pady=20)
    main_frame.pack(fill="both", expand=True)

    # Cabeçalho do App
    header_frame = tk.Frame(main_frame, bg=bg_color)
    header_frame.pack(fill="x", pady=(0, 15))

    header_text_frame = tk.Frame(header_frame, bg=bg_color)
    header_text_frame.pack(side="left", fill="x", expand=True)

    lbl_title = ttk.Label(header_text_frame, text="Gerador de Listas de Viagens", style="Title.TLabel")
    lbl_title.pack(anchor="w")

    lbl_sub = ttk.Label(
        header_text_frame,
        text=f"Converte listas em PDF, Word, Excel ou XPS para o modelo oficial em Word (.docx) • v{VERSION}",
        style="Subtitle.TLabel"
    )
    lbl_sub.pack(anchor="w")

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
        padx=15,
        pady=12,
    )
    card_pdf.pack(fill="x", pady=(0, 10))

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
    card_out = tk.LabelFrame(main_frame, text=" 2. Pasta de Destino do Arquivo Word ", bg=card_bg, fg=primary_color, font=("Segoe UI", 10, "bold"), padx=15, pady=12)
    card_out.pack(fill="x", pady=(0, 10))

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
    card_preview = tk.LabelFrame(main_frame, text=" 3. Dados Detectados da Viagem ", bg=card_bg, fg=primary_color, font=("Segoe UI", 10, "bold"), padx=15, pady=10)
    card_preview.pack(fill="both", expand=True, pady=(0, 10))

    info_grid = tk.Frame(card_preview, bg=card_bg)
    info_grid.pack(fill="both", expand=True)
    info_grid.columnconfigure(1, weight=1)

    destino_var = tk.StringVar(value="")
    data_var = tk.StringVar(value="")
    hora_var = tk.StringVar(value="")

    lbl_dest_t = ttk.Label(info_grid, text="Destino:", style="CardBody.TLabel")
    lbl_dest_t.grid(row=0, column=0, sticky="w", pady=3)
    entry_dest = tk.Entry(info_grid, textvariable=destino_var, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_dest.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=3, ipady=2)

    lbl_data_t = ttk.Label(info_grid, text="Data da Viagem:", style="CardBody.TLabel")
    lbl_data_t.grid(row=1, column=0, sticky="w", pady=3)
    data_frame = tk.Frame(info_grid, bg=card_bg)
    data_frame.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=3)
    entry_data = tk.Entry(data_frame, textvariable=data_var, width=14, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_data.pack(side="left", ipady=2)
    lbl_dia_v = ttk.Label(data_frame, text="", style="InfoVal.TLabel")
    lbl_dia_v.pack(side="left", padx=(8, 0))

    lbl_saida_t = ttk.Label(info_grid, text="Horário de Saída:", style="CardBody.TLabel")
    lbl_saida_t.grid(row=2, column=0, sticky="w", pady=3)
    hora_frame = tk.Frame(info_grid, bg=card_bg)
    hora_frame.grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=3)
    entry_hora = tk.Entry(hora_frame, textvariable=hora_var, width=10, font=("Segoe UI", 10, "bold"), fg="#0369a1", bg="#f8fafc", state="disabled")
    entry_hora.pack(side="left", ipady=2)
    ttk.Label(hora_frame, text="HRS", style="CardBody.TLabel").pack(side="left", padx=(6, 0))

    lbl_total_t = ttk.Label(info_grid, text="Total de Passageiros:", style="CardBody.TLabel")
    lbl_total_t.grid(row=3, column=0, sticky="w", pady=3)
    lbl_total_v = ttk.Label(info_grid, text="-", style="InfoVal.TLabel")
    lbl_total_v.grid(row=3, column=1, sticky="w", padx=10, pady=3)

    lbl_cols_t = ttk.Label(info_grid, text="Colunas Mapeadas:", style="CardBody.TLabel")
    lbl_cols_t.grid(row=4, column=0, sticky="w", pady=3)
    cols_frame = tk.Frame(info_grid, bg=card_bg)
    cols_frame.grid(row=4, column=1, sticky="ew", padx=(10, 0), pady=3)
    cols_frame.columnconfigure(0, weight=1)
    lbl_cols_v = ttk.Label(cols_frame, text="-", style="CardBody.TLabel", wraplength=350)
    lbl_cols_v.grid(row=0, column=0, sticky="w")
    btn_mapear_cols = ttk.Button(cols_frame, text="Mapear Colunas...", style="Secondary.TButton", state="disabled")
    btn_mapear_cols.grid(row=0, column=1, sticky="e", padx=(8, 0))

    lbl_nome_arq_t = ttk.Label(info_grid, text="Nome do Arquivo Word:", style="CardBody.TLabel")
    lbl_nome_arq_t.grid(row=5, column=0, sticky="w", pady=3)
    lbl_nome_arq_v = ttk.Label(info_grid, text="-", style="InfoVal.TLabel")
    lbl_nome_arq_v.grid(row=5, column=1, sticky="w", padx=10, pady=3)

    def atualizar_resumo_nome_arquivo(*_args):
        if not extracted_data:
            return
        dia_sem, nome_arq = calcular_dia_e_nome_arquivo(destino_var.get(), data_var.get())
        lbl_dia_v.config(text=f"({dia_sem})")
        lbl_nome_arq_v.config(text=nome_arq)

    destino_var.trace_add("write", atualizar_resumo_nome_arquivo)
    data_var.trace_add("write", atualizar_resumo_nome_arquivo)

    # Card 4: Viagem Adicional (Van ou Carro Pequeno)
    card_extra = tk.LabelFrame(
        main_frame,
        text=" 4. Viagem Adicional (Acrescentar Folha - Opcional) ",
        bg=card_bg,
        fg=primary_color,
        font=("Segoe UI", 10, "bold"),
        padx=15,
        pady=10,
    )
    card_extra.pack(fill="x", pady=(0, 12))

    extra_grid = tk.Frame(card_extra, bg=card_bg)
    extra_grid.pack(fill="x")
    extra_grid.columnconfigure(2, weight=1)

    extra_configs = []

    def criar_linha_veiculo_extra(row_idx: int, label_check: str, default_nome: str, default_lugares: int):
        ativo_var = tk.BooleanVar(value=False)
        nome_var = tk.StringVar(value=default_nome)
        lugares_var = tk.StringVar(value=str(default_lugares))

        entry_nome = tk.Entry(
            extra_grid,
            textvariable=nome_var,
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
            width=5,
            font=("Segoe UI", 10),
            bg="#f8fafc",
            disabledbackground="#f1f5f9",
            disabledforeground="#94a3b8",
        )

        def atualizar_estado():
            estado = "normal" if ativo_var.get() else "disabled"
            entry_nome.config(state=estado)
            spin_lugares.config(state=estado)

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
        chk.grid(row=row_idx, column=0, sticky="w", padx=(0, 10), pady=4)

        lbl_nome = ttk.Label(extra_grid, text="Título/Nome:", style="CardBody.TLabel")
        lbl_nome.grid(row=row_idx, column=1, sticky="w", padx=(0, 5), pady=4)
        entry_nome.grid(row=row_idx, column=2, sticky="ew", padx=(0, 12), pady=4, ipady=2)

        lbl_lug = ttk.Label(extra_grid, text="Lugares:", style="CardBody.TLabel")
        lbl_lug.grid(row=row_idx, column=3, sticky="w", padx=(0, 5), pady=4)
        spin_lugares.grid(row=row_idx, column=4, sticky="w", pady=4, ipady=2)

        atualizar_estado()
        extra_configs.append({
            "label": label_check,
            "ativo": ativo_var,
            "nome": nome_var,
            "lugares": lugares_var,
        })

    criar_linha_veiculo_extra(0, "Carro Pequeno", DEFAULT_CARRO_NOME, DEFAULT_CARRO_LUGARES)
    criar_linha_veiculo_extra(1, "Van", DEFAULT_VAN_NOME, DEFAULT_VAN_LUGARES)

    lbl_extra_hint = tk.Label(
        card_extra,
        text="Marque para incluir uma nova folha com o mesmo modelo da viagem do ônibus (pode editar nome e lugares).",
        bg=card_bg,
        fg=muted_color,
        font=("Segoe UI", 8, "italic"),
        anchor="w",
    )
    lbl_extra_hint.pack(fill="x", pady=(4, 0))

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
            lbl_total_v.config(text=f"{extracted_data['total_passageiros']} passageiros")
            lbl_cols_v.config(text=_formatar_resumo_colunas(extracted_data))
            btn_gerar.config(state="normal")
            status_var.set("Colunas atualizadas! Clique em 'Gerar Documento Word'.")
            modal.destroy()

        ttk.Button(btn_box_m, text="Aplicar Mapeamento", command=aplicar_mapeamento, style="Action.TButton").pack(side="left")
        ttk.Button(btn_box_m, text="Cancelar", command=modal.destroy, style="Secondary.TButton").pack(side="right")

    btn_mapear_cols.config(command=abrir_mapeamento_colunas)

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
            lbl_total_v.config(text=f"{dados['total_passageiros']} passageiros")
            lbl_cols_v.config(text=_formatar_resumo_colunas(dados))
            lbl_nome_arq_v.config(text=dados["filename_sugerido"])

            if dados.get("formato_origem") == "tabela_generica":
                btn_mapear_cols.config(state="normal")
            else:
                btn_mapear_cols.config(state="disabled")

            if dados.get("formato_origem") == "tabela_generica" and "nome" not in dados.get("mapeamento_colunas", {}):
                btn_gerar.config(state="disabled")
                status_var.set("Selecione a coluna de Nome/Paciente para continuar.")
                messagebox.showinfo(
                    "Mapear Colunas",
                    "O documento foi lido, mas não identificamos automaticamente a coluna de Nome/Paciente.\n"
                    "Selecione as colunas correspondentes na próxima janela.",
                )
                abrir_mapeamento_colunas()
            else:
                btn_gerar.config(state="normal")
                status_var.set("Arquivo analisado com sucesso! Confira os dados e clique em 'Gerar Documento Word'.")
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

        lbl_t = ttk.Label(
            content_frame,
            text="Documento Word Criado com Sucesso!",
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
            resumo_extras = ", ".join(f"{v['nome']} ({v['lugares']} lugares)" for v in viagens_extras)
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
            text="📄 Abrir Viagem Gerada",
            command=on_abrir,
            style="Action.TButton"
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
        for cfg in extra_configs:
            if not cfg["ativo"].get():
                continue
            nome = cfg["nome"].get().strip().upper()
            if not nome:
                raise ValueError(f"Informe o título/nome para '{cfg['label']}'.")
            lug_raw = cfg["lugares"].get().strip()
            try:
                lugares = int(lug_raw)
            except ValueError:
                raise ValueError(f"A quantidade de lugares para '{nome}' deve ser um número inteiro.")
            if lugares <= 0:
                raise ValueError(f"A quantidade de lugares para '{nome}' deve ser maior que zero.")
            extras.append({"nome": nome, "lugares": lugares})
        return extras

    def acao_gerar():
        caminho_arquivo = pdf_path_var.get()
        pasta_saida = output_dir_var.get()
        if not caminho_arquivo:
            messagebox.showwarning("Atenção", "Por favor, selecione primeiro um documento de origem.")
            return
        if not pasta_saida:
            messagebox.showwarning("Atenção", "Por favor, selecione a pasta de destino.")
            return
        if extracted_data.get("formato_origem") == "tabela_generica" and "nome" not in extracted_data.get("mapeamento_colunas", {}):
            messagebox.showwarning("Atenção", "Mapeie a coluna de 'Paciente / Nome' antes de gerar o Word.")
            abrir_mapeamento_colunas()
            return

        try:
            viagens_extras = coletar_viagens_extras()
        except ValueError as ve:
            messagebox.showwarning("Atenção", str(ve))
            return

        try:
            btn_gerar.config(state="disabled")
            status_var.set("Gerando documento Word...")
            root.update_idletasks()

            dados_finais = reaplicar_dados_viagem(
                extracted_data,
                destino=destino_var.get(),
                data_viagem=data_var.get(),
                hora_saida=hora_var.get(),
            )
            extracted_data.clear()
            extracted_data.update(dados_finais)

            output_file = processar_arquivo(
                caminho_arquivo,
                output_dir=pasta_saida,
                viagens_extras=viagens_extras,
                dados_override=dados_finais,
            )
            last_generated_file["path"] = output_file

            status_var.set(f"Sucesso! Arquivo gerado: {os.path.basename(output_file)}")
            btn_abrir_arq.pack(side="left", padx=(0, 10))
            btn_abrir_pasta.pack(side="left")

            mostrar_sucesso_geracao(output_file, viagens_extras=viagens_extras)
        except Exception as e:
            messagebox.showerror("Erro ao Gerar Documento", f"Ocorreu um erro ao gerar o arquivo Word:\n{e}")
            status_var.set("Erro ao gerar o documento.")
        finally:
            btn_gerar.config(state="normal")

    btn_gerar = ttk.Button(btn_frame, text="Gerar Documento Word (.docx)", command=acao_gerar, style="Action.TButton", state="disabled")
    btn_gerar.pack(fill="x", ipady=4)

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
        raise ValueError(f"Formato inválido para --extra '{spec}'. Use NOME:LUGARES (ex: 'VAN:15').")
    nome, lug_str = spec.rsplit(":", 1)
    nome = nome.strip().upper()
    if not nome:
        raise ValueError("O nome da viagem adicional não pode ficar vazio.")
    lugares = int(lug_str.strip())
    if lugares <= 0:
        raise ValueError("A quantidade de lugares deve ser maior que zero.")
    return {"nome": nome, "lugares": lugares}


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
        parser.add_argument(
            "--extra",
            action="append",
            default=[],
            metavar="NOME:LUGARES",
            help="Acrescentar folha adicional customizada (ex: 'CARRO PEQUENO:6')",
        )
        args = parser.parse_args()

        viagens_extras = []
        try:
            if args.carro:
                viagens_extras.append({"nome": DEFAULT_CARRO_NOME, "lugares": DEFAULT_CARRO_LUGARES})
            if args.van:
                viagens_extras.append({"nome": DEFAULT_VAN_NOME, "lugares": DEFAULT_VAN_LUGARES})
            for item in args.extra:
                viagens_extras.append(_parse_extra_cli(item))
        except Exception as e:
            print(f"Erro nos parâmetros: {e}", file=sys.stderr)
            sys.exit(1)

        print(f"Processando arquivo: {args.arquivo}")
        try:
            out_file = processar_arquivo(args.arquivo, output_dir=args.output_dir, viagens_extras=viagens_extras)
            print(f"Sucesso! Arquivo gerado em: {out_file}")
        except Exception as e:
            print(f"Erro: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        # Modo gráfico (GUI)
        iniciar_gui()

if __name__ == "__main__":
    main()
