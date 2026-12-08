import os
import re
import copy
import shutil
import subprocess
import sys
import tempfile
from typing import Dict, Any, List, Optional
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips
from docx.table import Table
from docx.text.paragraph import Paragraph

DEFAULT_CARRO_NOME = "CARRO PEQUENO"
DEFAULT_CARRO_LUGARES = 6
DEFAULT_VAN_NOME = "VAN"
DEFAULT_VAN_LUGARES = 15
DEFAULT_ONIBUS_NOME = "ÔNIBUS"
DEFAULT_ONIBUS_LUGARES = 26

VEICULOS_PADRAO = {
    DEFAULT_ONIBUS_NOME: DEFAULT_ONIBUS_LUGARES,
    DEFAULT_VAN_NOME: DEFAULT_VAN_LUGARES,
    DEFAULT_CARRO_NOME: DEFAULT_CARRO_LUGARES,
}


def _configurar_paragrafo_titulo(
    paragraph: Paragraph,
    texto: str,
    remover_tabs: bool = False,
    quebra_pagina: bool = False,
) -> None:
    """Formata um parágrafo de título/subtítulo com o padrão oficial centralizado."""
    paragraph.text = texto
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if remover_tabs:
        for tabs in paragraph._p.xpath(".//w:tabs"):
            tabs.getparent().remove(tabs)

    if quebra_pagina:
        paragraph.paragraph_format.page_break_before = True

    for r in paragraph.runs:
        r.bold = True
        r.font.size = Pt(16)


def _extrair_num_id_template(template_tr) -> Optional[str]:
    """Obtém o w:numId utilizado na primeira coluna da linha modelo."""
    num_ids = template_tr.xpath(".//w:tc[1]//w:numPr/w:numId")
    if not num_ids:
        return None
    return num_ids[0].get(qn("w:val"))


def _criar_num_id_reiniciado(doc: docx.Document, num_id_origem: Optional[str]) -> Optional[str]:
    """
    Cria uma nova definição <w:num> apontando para o mesmo abstractNumId,
    forçando reinício em 1 para que tabelas extras não continuem a numeração anterior.
    """
    if not num_id_origem:
        return None

    try:
        numbering_elm = doc.part.numbering_part.numbering_definitions._numbering
    except Exception:
        return None

    matches = numbering_elm.xpath(f'.//w:num[@w:numId="{num_id_origem}"]')
    if not matches:
        return None

    abstract_elms = matches[0].xpath("./w:abstractNumId")
    if not abstract_elms:
        return None
    abstract_id = abstract_elms[0].get(qn("w:val"))

    existing_ids = []
    for num_elm in numbering_elm.xpath("./w:num"):
        val = num_elm.get(qn("w:numId"))
        if val and val.isdigit():
            existing_ids.append(int(val))
    new_id = str(max(existing_ids, default=0) + 1)

    new_num = OxmlElement("w:num")
    new_num.set(qn("w:numId"), new_id)

    abs_elm = OxmlElement("w:abstractNumId")
    abs_elm.set(qn("w:val"), abstract_id)
    new_num.append(abs_elm)

    lvl_override = OxmlElement("w:lvlOverride")
    lvl_override.set(qn("w:ilvl"), "0")
    start_override = OxmlElement("w:startOverride")
    start_override.set(qn("w:val"), "1")
    lvl_override.append(start_override)
    new_num.append(lvl_override)

    numbering_elm.append(new_num)
    return new_id


def _preparar_molde_linha(tbl: Table):
    """Extrai e limpa o XML da linha modelo preservando estilo e numeração nativa."""
    if len(tbl.rows) > 1:
        template_tr = copy.deepcopy(tbl.rows[1]._tr)
    else:
        template_tr = copy.deepcopy(tbl.rows[0]._tr)

    # Remove altura fixa forçada para que a altura se ajuste naturalmente ao conteúdo
    trPr = template_tr.xpath(".//w:trPr")
    if trPr:
        for h in trPr[0].xpath(".//w:trHeight"):
            trPr[0].remove(h)

    # Limpa parágrafos extras de cada célula do molde para evitar linhas vazias
    for tc in template_tr.xpath(".//w:tc"):
        p_elements = tc.xpath(".//w:p")
        for p_elem in p_elements[1:]:
            tc.remove(p_elem)
        first_p = tc.xpath(".//w:p")[0]
        for r in first_p.xpath(".//w:r"):
            first_p.remove(r)

    return template_tr


def _set_cell(
    cell,
    text: str,
    tamanho_fonte: int,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    bold: bool = False,
    num_id: Optional[str] = None,
) -> None:
    """Configura uma célula da tabela com exatamente 1 parágrafo limpo."""
    while len(cell.paragraphs) > 1:
        p_elem = cell.paragraphs[-1]._p
        cell._tc.remove(p_elem)

    if not cell.paragraphs:
        cell.add_paragraph()

    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0

    if num_id is not None:
        for num_id_elm in p._p.xpath(".//w:numPr/w:numId"):
            num_id_elm.set(qn("w:val"), num_id)

    for r in p.runs:
        p._p.remove(r._r)

    if text:
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(tamanho_fonte)


def _preencher_linhas_tabela(
    tbl: Table,
    template_tr,
    passageiros: List[Dict[str, Any]],
    linhas_em_branco: int,
    tamanho_fonte: int,
    num_id: Optional[str] = None,
) -> None:
    """Popula uma tabela com os passageiros informados e linhas numeradas em branco."""
    for p_data in passageiros:
        new_tr = copy.deepcopy(template_tr)
        tbl._tbl.append(new_tr)
        row = tbl.rows[-1]

        # Coluna 0: N (usa exclusivamente a numeração nativa "1.", "2." do Word)
        _set_cell(row.cells[0], "", tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER, num_id=num_id)

        # Coluna 1: HRS (Hora do Atendimento)
        _set_cell(row.cells[1], p_data.get("hora", ""), tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Coluna 2: PACIENTE
        tipo = p_data.get("tipo", "").lower()
        nome = p_data.get("nome", "").strip()
        if tipo == "acompanhante":
            nome_sem_prefixo = re.sub(r'^(?:ACOMPANHANTE|ACOMP\.?)\s*', '', nome, flags=re.IGNORECASE).strip()
            if not nome_sem_prefixo or nome_sem_prefixo == "-":
                pac_text = "ACOMP."
            else:
                pac_text = f"ACOMP. {nome_sem_prefixo}"
        else:
            pac_text = nome
        _set_cell(row.cells[2], pac_text, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.LEFT)

        # Coluna 3: CONTATO ('VOLTA' se passageiro somente de volta, ou telefone/contato da planilha)
        contato = str(p_data.get("contato", "")).strip()
        if p_data.get("is_volta_only", False):
            texto_contato = f"VOLTA {contato}".strip() if contato else "VOLTA"
            _set_cell(row.cells[3], texto_contato, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)
        else:
            _set_cell(row.cells[3], contato, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Coluna 4: CLINICA (Estabelecimento)
        clinica = p_data.get("estabelecimento", "").strip()
        if "SANTA CASA DE MONTES CLAROS" in clinica.upper() and "IRMANDADE" in clinica.upper():
            clinica = "SANTA CASA DE MONTES CLAROS"
        _set_cell(row.cells[4], clinica, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.LEFT)

        # Colunas 5, 6, 7: PROCEDIMENTO, C, LOCAL
        procedimento = str(p_data.get("procedimento", "")).strip()
        col_c = str(p_data.get("c", "")).strip()
        local = str(p_data.get("local", "")).strip()
        _set_cell(row.cells[5], procedimento, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER)
        _set_cell(row.cells[6], col_c, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.CENTER)
        _set_cell(row.cells[7], local, tamanho_fonte, align=WD_ALIGN_PARAGRAPH.LEFT)

    for _ in range(linhas_em_branco):
        new_tr = copy.deepcopy(template_tr)
        tbl._tbl.append(new_tr)
        row = tbl.rows[-1]
        for idx, cell in enumerate(row.cells):
            cell_align = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
            _set_cell(cell, "", tamanho_fonte, align=cell_align, num_id=num_id if idx == 0 else None)


def _inserir_antes_sectpr(doc: docx.Document, elemento) -> None:
    """Insere um elemento XML no corpo do documento preservando o <w:sectPr> no final."""
    body = doc._body._body
    sect_pr = body.sectPr
    if sect_pr is not None:
        sect_pr.addprevious(elemento)
    else:
        body.append(elemento)


def _configurar_alinhamento_e_largura_tabela(
    tbl: Table,
    fixar_larguras_grid: bool = False,
) -> None:
    """Centraliza a tabela na folha e, quando solicitado, aplica as larguras fixas do tblGrid."""
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    if not fixar_larguras_grid:
        return

    grid_widths: List[int] = []
    tbl_grid = tbl._tbl.tblGrid
    if tbl_grid is not None:
        for grid_col in tbl_grid.xpath("./w:gridCol"):
            val = grid_col.get(qn("w:w"))
            if val and val.isdigit() and int(val) > 0:
                grid_widths.append(int(val))

    if not grid_widths:
        return

    tbl.autofit = False

    tbl_pr = tbl._tbl.tblPr
    if tbl_pr is not None:
        tbl_w_list = tbl_pr.xpath("./w:tblW")
        if tbl_w_list:
            tbl_w_elm = tbl_w_list[0]
        else:
            tbl_w_elm = OxmlElement("w:tblW")
            tbl_pr.append(tbl_w_elm)
        tbl_w_elm.set(qn("w:w"), str(sum(grid_widths)))
        tbl_w_elm.set(qn("w:type"), "dxa")

    for row in tbl.rows:
        for idx, width_twips in enumerate(grid_widths):
            if idx < len(row.cells):
                row.cells[idx].width = Twips(width_twips)


def gerar_documento_word(
    dados_viagem: Dict[str, Any],
    template_path: str,
    output_path: str,
    linhas_em_branco_extras: int = 3,
    tamanho_fonte_tabela: int = 12,
    viagens_extras: Optional[List[Dict[str, Any]]] = None,
) -> str:
    """
    Gera o documento Word preenchido com base no template e dados extraídos.
    - Remove linha vazia no topo acima do título.
    - Mantém a numeração padrão nativa do Word (1., 2., 3...) na coluna N sem duplicar texto.
    - Título centralizado com espaçamento simples normalizado.
    - Ajusta a altura das linhas limpando parágrafos extras.
    - Aplica o tamanho de fonte 12 na tabela.
    - Preserva o cabeçalho e rodapé oficiais centralizados.
    - Quando informado em `viagens_extras`, acrescenta uma nova folha por veículo
      (ex.: Van, Carro Pequeno) com o mesmo design, alterando apenas o título e a
      quantidade de lugares numerados na tabela.
    """
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Arquivo modelo não encontrado: {template_path}")

    doc = docx.Document(template_path)

    destino = dados_viagem.get("destino", "MONTES CLAROS").strip()
    data_viagem = dados_viagem.get("data_viagem", "").strip()
    dia_semana = dados_viagem.get("dia_semana", "").strip()
    hora_saida = dados_viagem.get("hora_saida", "05:00").strip()
    passageiros = dados_viagem.get("passageiros", [])

    # 1. Remove qualquer parágrafo vazio no início do documento (acima do título)
    while len(doc.paragraphs) > 0 and not doc.paragraphs[0].text.strip():
        doc._body._element.remove(doc.paragraphs[0]._p)

    # 2. Valida tabela e guarda protótipos para eventuais folhas adicionais
    if not doc.tables:
        raise ValueError("O documento modelo não contém nenhuma tabela.")

    tbl = doc.tables[0]
    _configurar_alinhamento_e_largura_tabela(tbl, fixar_larguras_grid=False)
    template_tr = _preparar_molde_linha(tbl)
    num_id_origem = _extrair_num_id_template(template_tr)

    # Remove todas as linhas de dados antigas, mantendo apenas o cabeçalho (linha 0)
    for r in tbl.rows[1:]:
        tbl._tbl.remove(r._tr)

    # Captura protótipo limpo da tabela (somente cabeçalho) e dos parágrafos de cabeçalho
    tbl_proto_elm = copy.deepcopy(tbl._tbl)
    p_title_proto = copy.deepcopy(doc.paragraphs[0]._p) if len(doc.paragraphs) > 0 else None
    p_sub_proto = copy.deepcopy(doc.paragraphs[1]._p) if len(doc.paragraphs) > 1 else None
    p_spacer_proto = copy.deepcopy(doc.paragraphs[2]._p) if len(doc.paragraphs) > 2 else None

    # Atualiza os parágrafos de título da folha principal
    veiculo_titulo = str(dados_viagem.get("veiculo_titulo", "")).strip().upper()
    vagas_veiculo = dados_viagem.get("vagas_veiculo")
    if vagas_veiculo is not None:
        try:
            vagas_int = int(vagas_veiculo)
            linhas_em_branco_principal = max(0, vagas_int - len(passageiros))
        except (TypeError, ValueError):
            linhas_em_branco_principal = linhas_em_branco_extras
    else:
        linhas_em_branco_principal = linhas_em_branco_extras

    if veiculo_titulo and veiculo_titulo not in (DEFAULT_ONIBUS_NOME, "ONIBUS"):
        titulo_principal = f"VIAGEM DE {destino} {data_viagem} {veiculo_titulo} - {dia_semana}"
    else:
        titulo_principal = f"VIAGEM DE {destino} {data_viagem} {dia_semana}"

    if len(doc.paragraphs) > 0:
        _configurar_paragrafo_titulo(
            doc.paragraphs[0],
            titulo_principal,
        )

    if len(doc.paragraphs) > 1:
        _configurar_paragrafo_titulo(
            doc.paragraphs[1],
            f"SAÍDA - {hora_saida} HRS DO POSTO DE SAUDE",
            remover_tabs=True,
        )

    # Preenche a tabela principal
    _preencher_linhas_tabela(
        tbl,
        template_tr,
        passageiros=passageiros,
        linhas_em_branco=linhas_em_branco_principal,
        tamanho_fonte=tamanho_fonte_tabela,
    )
    if not passageiros:
        _configurar_alinhamento_e_largura_tabela(tbl, fixar_larguras_grid=True)

    # 3. Acrescenta folhas adicionais (Van, Carro Pequeno, etc.) com o mesmo design
    for extra in (viagens_extras or []):
        nome_extra = str(extra.get("nome", "")).strip().upper()
        if not nome_extra:
            raise ValueError("O nome da viagem adicional não pode ficar vazio.")

        try:
            lugares = int(extra.get("lugares", 0))
        except (TypeError, ValueError):
            raise ValueError(f"Quantidade de lugares inválida para '{nome_extra}'.")

        if lugares <= 0:
            raise ValueError(f"A quantidade de lugares para '{nome_extra}' deve ser maior que zero.")

        novo_num_id = _criar_num_id_reiniciado(doc, num_id_origem)

        # Título da folha extra com quebra de página
        if p_title_proto is not None:
            new_p_title_elm = copy.deepcopy(p_title_proto)
            _inserir_antes_sectpr(doc, new_p_title_elm)
            p_extra_title = Paragraph(new_p_title_elm, doc._body)
        else:
            p_extra_title = doc.add_paragraph()

        destino_extra = " ".join(str(extra.get("destino", "")).split()).upper() or destino
        _configurar_paragrafo_titulo(
            p_extra_title,
            f"VIAGEM DE {destino_extra} {data_viagem} {nome_extra} - {dia_semana}",
            quebra_pagina=True,
        )

        # Subtítulo de saída (mesmo padrão da viagem principal)
        if p_sub_proto is not None:
            new_p_sub_elm = copy.deepcopy(p_sub_proto)
            _inserir_antes_sectpr(doc, new_p_sub_elm)
            p_extra_sub = Paragraph(new_p_sub_elm, doc._body)
        else:
            p_extra_sub = doc.add_paragraph()

        _configurar_paragrafo_titulo(
            p_extra_sub,
            f"SAÍDA - {hora_saida} HRS DO POSTO DE SAUDE",
            remover_tabs=True,
        )

        # Parágrafo espaçador antes da tabela (mesmo padrão do modelo_base.docx)
        if p_spacer_proto is not None:
            new_p_spacer_elm = copy.deepcopy(p_spacer_proto)
            _inserir_antes_sectpr(doc, new_p_spacer_elm)

        # Tabela clonada com as mesmas colunas/bordas e N lugares numerados de 1 até lugares
        new_tbl_elm = copy.deepcopy(tbl_proto_elm)
        _inserir_antes_sectpr(doc, new_tbl_elm)
        new_tbl = Table(new_tbl_elm, doc._body)

        pacs_extra = list(extra.get("passageiros") or [])[:lugares]
        linhas_branco_extra = max(0, lugares - len(pacs_extra))
        _preencher_linhas_tabela(
            new_tbl,
            template_tr,
            passageiros=pacs_extra,
            linhas_em_branco=linhas_branco_extra,
            tamanho_fonte=tamanho_fonte_tabela,
            num_id=novo_num_id,
        )
        _configurar_alinhamento_e_largura_tabela(new_tbl, fixar_larguras_grid=True)

    # Garante que o diretório de destino exista
    out_dir = os.path.dirname(output_path)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    doc.save(output_path)
    return output_path


def _encontrar_libreoffice() -> Optional[str]:
    for nome in ("soffice", "libreoffice"):
        encontrado = shutil.which(nome)
        if encontrado:
            return encontrado
    if sys.platform.startswith("win"):
        candidatos = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for cand in candidatos:
            if os.path.isfile(cand):
                return cand
    elif sys.platform == "darwin":
        cand = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.isfile(cand):
            return cand
    return None


def converter_docx_para_pdf(docx_path: str, pdf_path: str) -> str:
    """
    Converte um arquivo Word (.docx) em PDF preservando o layout oficial.
    No Windows, tenta primeiro via automação COM do Microsoft Word (cscript/VBScript,
    compatível com Windows 7/8/10/11 sem dependências extras) e, como fallback,
    utiliza o LibreOffice (soffice --headless).
    """
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    if not os.path.isfile(abs_docx):
        raise FileNotFoundError(f"Arquivo Word não encontrado para conversão: {abs_docx}")

    out_dir = os.path.dirname(abs_pdf)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    if os.path.exists(abs_pdf):
        os.remove(abs_pdf)

    # 1. Windows: tenta Microsoft Word via VBScript nativo (cscript)
    if sys.platform.startswith("win"):
        fd, vbs_path = tempfile.mkstemp(suffix=".vbs", prefix="docx2pdf_")
        os.close(fd)
        try:
            vbs_code = (
                'On Error Resume Next\n'
                'Set word = CreateObject("Word.Application")\n'
                'If Err.Number <> 0 Or word Is Nothing Then\n'
                '    WScript.StdErr.WriteLine "WORD_NOT_FOUND"\n'
                '    WScript.Quit 2\n'
                'End If\n'
                'word.Visible = False\n'
                'word.DisplayAlerts = 0\n'
                'Set doc = word.Documents.Open(WScript.Arguments(0), False, True)\n'
                'If Err.Number <> 0 Or doc Is Nothing Then\n'
                '    WScript.StdErr.WriteLine "OPEN_ERROR: " & Err.Description\n'
                '    word.Quit 0\n'
                '    WScript.Quit 3\n'
                'End If\n'
                'doc.ExportAsFixedFormat WScript.Arguments(1), 17\n'
                'If Err.Number <> 0 Then\n'
                '    Err.Clear\n'
                '    doc.SaveAs WScript.Arguments(1), 17\n'
                'End If\n'
                'If Err.Number <> 0 Then\n'
                '    WScript.StdErr.WriteLine "EXPORT_ERROR: " & Err.Description\n'
                '    doc.Close 0\n'
                '    word.Quit 0\n'
                '    WScript.Quit 4\n'
                'End If\n'
                'doc.Close 0\n'
                'word.Quit 0\n'
            )
            with open(vbs_path, "w", encoding="cp1252", errors="replace") as f:
                f.write(vbs_code)

            flags = 0x08000000  # CREATE_NO_WINDOW
            res = subprocess.run(
                ["cscript.exe", "//nologo", vbs_path, abs_docx, abs_pdf],
                capture_output=True,
                text=True,
                creationflags=flags,
                timeout=120,
            )
            if res.returncode == 0 and os.path.isfile(abs_pdf):
                return abs_pdf
            if res.returncode not in (2,):
                err_txt = (res.stderr or res.stdout or "").strip()
                if err_txt and "WORD_NOT_FOUND" not in err_txt:
                    # Tenta LibreOffice antes de falhar definitivamente
                    pass
        finally:
            if os.path.exists(vbs_path):
                try:
                    os.remove(vbs_path)
                except Exception:
                    pass

    # 2. Fallback: LibreOffice (Windows, Linux, macOS)
    soffice_bin = _encontrar_libreoffice()
    if soffice_bin:
        kwargs: Dict[str, Any] = {"capture_output": True, "text": True, "timeout": 120}
        if sys.platform.startswith("win"):
            kwargs["creationflags"] = 0x08000000
        res_lo = subprocess.run(
            [soffice_bin, "--headless", "--convert-to", "pdf", "--outdir", out_dir, abs_docx],
            **kwargs,
        )
        if res_lo.returncode == 0:
            esperado = os.path.join(out_dir, os.path.splitext(os.path.basename(abs_docx))[0] + ".pdf")
            if os.path.isfile(esperado):
                if os.path.abspath(esperado) != abs_pdf:
                    shutil.move(esperado, abs_pdf)
                return abs_pdf

    raise RuntimeError(
        "Não foi possível gerar o PDF porque nem o Microsoft Word nem o LibreOffice "
        "foram encontrados neste computador.\n"
        "Você pode gerar normalmente o arquivo Word (.docx) ou instalar o Word/LibreOffice."
    )
