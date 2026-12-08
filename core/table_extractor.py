import csv
import datetime
import os
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from typing import Any, Dict, List, Optional, Tuple

import docx
import pypdf
from pypdf.generic import ContentStream

CAMPOS_DESTINO = ("nome", "contato", "local", "hora", "estabelecimento", "procedimento", "c", "tipo")

_EXACT_ALIASES: Dict[str, str] = {
    "n": "_numero",
    "no": "_numero",
    "num": "_numero",
    "numero": "_numero",
    "item": "_numero",
    "assento": "_numero",
    "ordem": "_numero",
    "ord": "_numero",
    "c": "c",
    "paciente": "nome",
    "nome": "nome",
    "nome completo": "nome",
    "nome do paciente": "nome",
    "passageiro": "nome",
    "usuario": "nome",
    "municipe": "nome",
    "beneficiario": "nome",
    "cidadao": "nome",
    "contato": "contato",
    "telefone": "contato",
    "tel": "contato",
    "fone": "contato",
    "celular": "contato",
    "cel": "contato",
    "whatsapp": "contato",
    "zap": "contato",
    "local": "local",
    "localidade": "local",
    "endereco": "local",
    "logradouro": "local",
    "comunidade": "local",
    "bairro": "local",
    "distrito": "local",
    "povoado": "local",
    "residencia": "local",
    "origem": "local",
    "acs": "local",
    "hrs": "hora",
    "hr": "hora",
    "hora": "hora",
    "horario": "hora",
    "hora atendimento": "hora",
    "horario atendimento": "hora",
    "agendamento": "hora",
    "clinica": "estabelecimento",
    "estabelecimento": "estabelecimento",
    "hospital": "estabelecimento",
    "unidade": "estabelecimento",
    "prestador": "estabelecimento",
    "consultorio": "estabelecimento",
    "ubs": "estabelecimento",
    "psf": "estabelecimento",
    "procedimento": "procedimento",
    "exame": "procedimento",
    "consulta": "procedimento",
    "especialidade": "procedimento",
    "servico": "procedimento",
    "tipo": "tipo",
    "categoria": "tipo",
    "vinculo": "tipo",
    "cns": "_ignorado",
    "sus": "_ignorado",
    "cartao sus": "_ignorado",
    "cartao do sus": "_ignorado",
    "nascimento": "_ignorado",
    "data nascimento": "_ignorado",
    "data de nascimento": "_ignorado",
    "dt nasc": "_ignorado",
    "dn": "_ignorado",
    "idade": "_ignorado",
    "cpf": "_ignorado",
    "rg": "_ignorado",
    "doc": "_ignorado",
    "documento": "_ignorado",
    "sexo": "_ignorado",
    "observacao": "_ignorado",
    "observacoes": "_ignorado",
    "obs": "_ignorado",
}

_SUBSTRING_ALIASES: List[Tuple[str, str]] = [
    ("nascimento", "_ignorado"),
    ("cartao do sus", "_ignorado"),
    ("cartao sus", "_ignorado"),
    ("observa", "_ignorado"),
    ("nome", "nome"),
    ("paciente", "nome"),
    ("passageir", "nome"),
    ("municipe", "nome"),
    ("beneficiari", "nome"),
    ("telefone", "contato"),
    ("celular", "contato"),
    ("contato", "contato"),
    ("whatsapp", "contato"),
    ("fone", "contato"),
    ("localidade", "local"),
    ("enderec", "local"),
    ("comunidade", "local"),
    ("bairro", "local"),
    ("distrito", "local"),
    ("povoado", "local"),
    ("clinica", "estabelecimento"),
    ("estabelecimento", "estabelecimento"),
    ("hospital", "estabelecimento"),
    ("procedimento", "procedimento"),
    ("exame", "procedimento"),
    ("especialidade", "procedimento"),
    ("horario", "hora"),
    ("hora", "hora"),
]


def normalizar_texto_cabecalho(texto: str) -> str:
    """Normaliza um texto de cabeçalho removendo acentos e pontuação para comparação."""
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(texto))
    sem_acentos = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    limpo = re.sub(r"[/\-_.:,;()]+", " ", sem_acentos.lower())
    return " ".join(limpo.split())


def classificar_cabecalho_coluna(texto: str) -> Optional[str]:
    """Classifica o título de uma coluna em um campo canônico ou marcador interno."""
    norm = normalizar_texto_cabecalho(texto)
    if not norm:
        return None
    if norm in _EXACT_ALIASES:
        return _EXACT_ALIASES[norm]
    for chave, campo in _SUBSTRING_ALIASES:
        if chave in norm:
            return campo
    tokens = set(norm.split())
    if tokens & {"tel", "cel", "zap"}:
        return "contato"
    if tokens & {"hrs", "hr"}:
        return "hora"
    return None


def _limpar_celula(texto: Any) -> str:
    if texto is None:
        return ""
    return " ".join(str(texto).split())


def _limpar_hora(valor: str) -> str:
    val = _limpar_celula(valor)
    if not val or val == "-":
        return ""
    m = re.search(r"(\d{1,2}:\d{2})", val)
    if m:
        hh, mm = m.group(1).split(":")
        return f"{int(hh):02d}:{mm}"
    return val.rstrip(".").strip()


def _detectar_cabecalho_e_mapeamento(
    rows: List[List[str]],
) -> Tuple[Optional[int], Dict[str, int]]:
    """
    Encontra a melhor linha de cabeçalho dentre as primeiras linhas da tabela e retorna
    `(indice_linha_cabecalho, mapeamento_campo_para_indice)`.
    """
    melhor_idx: Optional[int] = None
    melhor_score = -1
    melhor_mapa: Dict[str, int] = {}

    limite_busca = min(len(rows), 25)
    for r_idx in range(limite_busca):
        row = rows[r_idx]
        non_empty = [c for c in row if _limpar_celula(c)]
        if len(non_empty) < 2:
            continue

        mapa_atual: Dict[str, int] = {}
        reconhecidos = 0
        for c_idx, cell_val in enumerate(row):
            campo = classificar_cabecalho_coluna(cell_val)
            if not campo:
                continue
            reconhecidos += 1
            if not campo.startswith("_") and campo not in mapa_atual:
                mapa_atual[campo] = c_idx

        if "nome" not in mapa_atual:
            continue

        # Pontua pelo total de cabeçalhos reconhecidos, priorizando quem tem mais campos úteis
        score = reconhecidos * 10 + len(mapa_atual) * 3
        if score > melhor_score:
            melhor_score = score
            melhor_idx = r_idx
            melhor_mapa = mapa_atual

    return melhor_idx, melhor_mapa


def _eh_linha_cabecalho_repetida(row: List[str], header_row: List[str]) -> bool:
    """Verifica se uma linha de dados é na verdade repetição da linha de cabeçalho."""
    norm_row = [normalizar_texto_cabecalho(c) for c in row if _limpar_celula(c)]
    norm_hdr = [normalizar_texto_cabecalho(c) for c in header_row if _limpar_celula(c)]
    if not norm_row or not norm_hdr:
        return False
    iguais = sum(1 for a, b in zip(norm_row, norm_hdr) if a == b)
    return iguais >= max(2, len(norm_hdr) // 2 + 1)


def _normalizar_data(data_str: str) -> str:
    """Converte datas DD/MM/AA ou DD/MM/AAAA para DD/MM/AAAA."""
    m = re.match(r"^(\d{2})/(\d{2})/(\d{2,4})$", data_str.strip())
    if not m:
        return data_str.strip()
    dd, mm, yy = m.groups()
    if len(yy) == 2:
        yy = f"20{yy}"
    return f"{dd}/{mm}/{yy}"


def extrair_metadados_texto(linhas_topo: List[str], file_path: str) -> Dict[str, str]:
    """Extrai destino, data da viagem, hora de saída e clínica padrão do cabeçalho do documento."""
    texto_topo = "\n".join(l for l in linhas_topo if l and l.strip())

    # 1. Data da viagem
    data_viagem = ""
    m_dt = re.search(r"\b(\d{2}/\d{2}/\d{2,4})\b", texto_topo)
    if m_dt:
        data_viagem = _normalizar_data(m_dt.group(1))
    else:
        base_name = os.path.splitext(os.path.basename(file_path))[0]
        m_fn_full = re.search(r"(\d{2})[-/](\d{2})[-/](\d{2,4})", base_name)
        m_fn_short = re.search(r"(\d{2})[-/](\d{2})\b", base_name)
        if m_fn_full:
            dd, mm, yy = m_fn_full.groups()
            data_viagem = _normalizar_data(f"{dd}/{mm}/{yy}")
        elif m_fn_short:
            dd, mm = m_fn_short.groups()
            ano = datetime.date.today().year
            data_viagem = f"{dd}/{mm}/{ano}"
        else:
            data_viagem = datetime.date.today().strftime("%d/%m/%Y")

    # 2. Horário de saída
    hora_saida = "05:00"
    m_hora = re.search(r"SA[IÍ]DA\s*[-:]?\s*(\d{1,2}:\d{2})", texto_topo, re.IGNORECASE)
    if m_hora:
        hora_saida = _limpar_hora(m_hora.group(1)) or "05:00"

    # 3. Destino
    destino = "MONTES CLAROS"
    m_dest = re.search(
        r"(?:VIAGEM\s+(?:DE|PARA)|AGENDAD[OA]S?\s+(?:PARA|EM)|LISTA\s+(?:DE|PARA)|PARA)\s+"
        r"([A-ZÀ-Ú][A-ZÀ-Ú0-9\s]{1,40}?)(?=\s+(?:DIA|EM|\d{2}/)|$|\n)",
        texto_topo,
        re.IGNORECASE,
    )
    if m_dest:
        cand = " ".join(m_dest.group(1).split()).upper()
        if cand and len(cand) >= 2:
            destino = cand

    # 4. Clínica padrão em subtítulo (quando a tabela não possui coluna própria de clínica)
    clinica_padrao = ""
    for linha in linhas_topo:
        limpa = _limpar_celula(linha)
        if re.match(r"^(?:CL[IÍ]NICA|HOSPITAL|UNIDADE)\b", limpa, re.IGNORECASE):
            clinica_padrao = limpa.upper()
            break

    return {
        "destino": destino,
        "data_viagem": data_viagem,
        "hora_saida": hora_saida,
        "clinica_padrao": clinica_padrao,
    }


def _extrair_tabelas_docx(docx_path: str) -> Tuple[List[str], List[List[str]]]:
    doc = docx.Document(docx_path)
    linhas_topo = [_limpar_celula(p.text) for p in doc.paragraphs if _limpar_celula(p.text)]
    if not doc.tables:
        return linhas_topo, []

    todas_tabelas: List[List[List[str]]] = []
    for tbl in doc.tables:
        t_rows: List[List[str]] = []
        for row in tbl.rows:
            t_rows.append([_limpar_celula(c.text) for c in row.cells])
        if t_rows:
            todas_tabelas.append(t_rows)

    return linhas_topo, _unificar_tabelas_sequenciais(todas_tabelas)


def _unificar_tabelas_sequenciais(todas_tabelas: List[List[List[str]]]) -> List[List[str]]:
    """
    Seleciona a tabela que contém o cabeçalho de passageiros e anexa tabelas
    subsequentes com a mesma quantidade de colunas (continuação em páginas seguintes).
    """
    if not todas_tabelas:
        return []

    idx_tabela_principal = None
    col_count = 0
    header_row: Optional[List[str]] = None

    for t_idx, t_rows in enumerate(todas_tabelas):
        h_idx, mapa = _detectar_cabecalho_e_mapeamento(t_rows)
        if h_idx is not None and "nome" in mapa:
            idx_tabela_principal = t_idx
            header_row = t_rows[h_idx]
            col_count = len(header_row)
            break

    if idx_tabela_principal is None:
        return max(todas_tabelas, key=len)

    combinadas: List[List[str]] = list(todas_tabelas[idx_tabela_principal])
    for t_rows in todas_tabelas[idx_tabela_principal + 1:]:
        if not t_rows:
            continue
        # Continua juntando se tiver a mesma estrutura de colunas (ou mesmo cabeçalho repetido)
        if len(t_rows[0]) == col_count:
            for r in t_rows:
                if header_row is not None and _eh_linha_cabecalho_repetida(r, header_row):
                    continue
                combinadas.append(r)

    return combinadas


def _col_ref_para_indice(cell_ref: str) -> int:
    """Converte referência Excel como 'C12' no índice de coluna 0-based."""
    letras = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    idx = 0
    for ch in letras:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _serial_excel_para_str(valor_num: float, eh_hora: bool = False) -> str:
    """Converte número serial do Excel em data DD/MM/AAAA ou hora HH:MM."""
    if eh_hora or (0.0 < valor_num < 1.0):
        total_min = int(round((valor_num % 1.0) * 24 * 60))
        hh = (total_min // 60) % 24
        mm = total_min % 60
        return f"{hh:02d}:{mm:02d}"
    base = datetime.datetime(1899, 12, 30)
    dt = base + datetime.timedelta(days=valor_num)
    if valor_num % 1.0 > 1e-6:
        return dt.strftime("%d/%m/%Y %H:%M")
    return dt.strftime("%d/%m/%Y")


def _ler_estilos_data_xlsx(zf: zipfile.ZipFile) -> Dict[int, str]:
    """Mapeia índice de xf (style index `s`) -> 'date' | 'time' quando aplicável."""
    if "xl/styles.xml" not in zf.namelist():
        return {}
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except Exception:
        return {}

    custom_fmts: Dict[int, str] = {}
    for num_fmt in root.iter():
        if num_fmt.tag.endswith("numFmt"):
            fid = num_fmt.attrib.get("numFmtId")
            code = num_fmt.attrib.get("formatCode", "")
            if fid and fid.isdigit():
                custom_fmts[int(fid)] = code.lower()

    builtin_date_ids = set(range(14, 18)) | {22}
    builtin_time_ids = set(range(18, 22)) | set(range(45, 48))

    estilos: Dict[int, str] = {}
    for cell_xfs in root.iter():
        if cell_xfs.tag.endswith("cellXfs"):
            for idx, xf in enumerate(cell_xfs):
                fid_str = xf.attrib.get("numFmtId", "")
                if not fid_str.isdigit():
                    continue
                fid = int(fid_str)
                if fid in builtin_time_ids:
                    estilos[idx] = "time"
                elif fid in builtin_date_ids:
                    estilos[idx] = "date"
                elif fid in custom_fmts:
                    code = re.sub(r'"[^"]*"', "", custom_fmts[fid])
                    if any(tok in code for tok in ("y", "d")) and not any(tok in code for tok in ("#", "0.0")):
                        estilos[idx] = "date"
                    elif "h" in code and ("m" in code or "s" in code):
                        estilos[idx] = "time"
            break
    return estilos


def _extrair_tabelas_xlsx(xlsx_path: str) -> Tuple[List[str], List[List[str]]]:
    """Lê planilhas .xlsx em Python puro (via zipfile + XML) mantendo colunas alinhadas."""
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        nomes = zf.namelist()

        # Shared strings
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in nomes:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root:
                partes = [t.text or "" for t in si.iter() if t.tag.endswith("}t") or t.tag == "t"]
                shared_strings.append("".join(partes))

        estilos_data = _ler_estilos_data_xlsx(zf)

        # Lista ordenada de worksheets
        sheet_paths: List[str] = []
        if "xl/workbook.xml" in nomes and "xl/_rels/workbook.xml.rels" in nomes:
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rid_to_target: Dict[str, str] = {}
            for rel in rels_root:
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    if not target.startswith("xl/"):
                        target = "xl/" + target.lstrip("/")
                    rid_to_target[rid] = target
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wb_root.iter():
                if sh.tag.endswith("sheet"):
                    for k, v in sh.attrib.items():
                        if k.endswith("}id") or k == "id":
                            if v in rid_to_target and rid_to_target[v] in nomes:
                                sheet_paths.append(rid_to_target[v])
                            break

        if not sheet_paths:
            sheet_paths = sorted(n for n in nomes if re.match(r"xl/worksheets/sheet\d+\.xml$", n))

        melhor_rows: List[List[str]] = []
        for sp in sheet_paths:
            ws_root = ET.fromstring(zf.read(sp))
            rows_dict: Dict[int, Dict[int, str]] = {}
            max_col = 0
            for row_el in ws_root.iter():
                if not row_el.tag.endswith("}row") and row_el.tag != "row":
                    continue
                r_num_attr = row_el.attrib.get("r")
                r_idx = int(r_num_attr) - 1 if (r_num_attr and r_num_attr.isdigit()) else len(rows_dict)
                row_map: Dict[int, str] = {}
                next_col = 0
                for c_el in row_el:
                    if not c_el.tag.endswith("}c") and c_el.tag != "c":
                        continue
                    ref = c_el.attrib.get("r", "")
                    col_idx = _col_ref_para_indice(ref) if ref else next_col
                    next_col = col_idx + 1
                    max_col = max(max_col, col_idx)

                    cell_type = c_el.attrib.get("t", "")
                    style_str = c_el.attrib.get("s", "")
                    style_idx = int(style_str) if style_str.isdigit() else -1

                    v_el = None
                    is_el = None
                    for child in c_el:
                        if child.tag.endswith("}v") or child.tag == "v":
                            v_el = child
                        elif child.tag.endswith("}is") or child.tag == "is":
                            is_el = child

                    val = ""
                    if cell_type == "s" and v_el is not None and v_el.text is not None:
                        s_i = int(v_el.text)
                        val = shared_strings[s_i] if 0 <= s_i < len(shared_strings) else ""
                    elif cell_type == "inlineStr" and is_el is not None:
                        partes = [t.text or "" for t in is_el.iter() if t.tag.endswith("}t") or t.tag == "t"]
                        val = "".join(partes)
                    elif cell_type == "b" and v_el is not None:
                        val = "SIM" if v_el.text == "1" else "NAO"
                    elif v_el is not None and v_el.text is not None:
                        raw_v = v_el.text.strip()
                        if cell_type in ("str", "e"):
                            val = raw_v if cell_type == "str" else ""
                        elif style_idx in estilos_data:
                            try:
                                num_v = float(raw_v)
                                val = _serial_excel_para_str(num_v, eh_hora=(estilos_data[style_idx] == "time"))
                            except ValueError:
                                val = raw_v
                        else:
                            # Remove ".0" de inteiros numéricos (ex.: telefone ou CNS salvo como float)
                            if re.match(r"^-?\d+\.0$", raw_v):
                                val = raw_v[:-2]
                            else:
                                val = raw_v
                    row_map[col_idx] = _limpar_celula(val)
                if any(row_map.values()):
                    rows_dict[r_idx] = row_map

            if not rows_dict:
                continue

            sheet_rows: List[List[str]] = []
            for r_i in sorted(rows_dict.keys()):
                rm = rows_dict[r_i]
                sheet_rows.append([rm.get(c_i, "") for c_i in range(max_col + 1)])

            h_idx, _ = _detectar_cabecalho_e_mapeamento(sheet_rows)
            if h_idx is not None:
                top_lines = [" ".join(c for c in r if c) for r in sheet_rows[:h_idx] if any(r)]
                return top_lines, sheet_rows[h_idx:]

            if not melhor_rows:
                melhor_rows = sheet_rows

    top_lines = []
    return top_lines, melhor_rows


def _extrair_tabelas_csv(csv_path: str) -> Tuple[List[str], List[List[str]]]:
    raw_bytes = open(csv_path, "rb").read()
    text = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    sample = "\n".join(text.splitlines()[:10])
    delimiter = ";"
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";,\t|")
        delimiter = dialect.delimiter
    except Exception:
        if sample.count(",") > sample.count(";"):
            delimiter = ","

    rows = [[_limpar_celula(c) for c in row] for row in csv.reader(text.splitlines(), delimiter=delimiter)]
    rows = [r for r in rows if any(r)]
    h_idx, _ = _detectar_cabecalho_e_mapeamento(rows)
    if h_idx is not None:
        top_lines = [" ".join(c for c in r if c) for r in rows[:h_idx]]
        return top_lines, rows[h_idx:]
    return [], rows


def _spans_para_linhas_texto(spans: List[Tuple[float, float, str]]) -> List[str]:
    """Agrupa spans (x, y_top, text) em linhas de texto legíveis."""
    grupos: Dict[int, List[Tuple[float, str]]] = defaultdict(list)
    for x, y_top, txt in spans:
        grupos[round(y_top / 3.0)].append((x, txt))
    linhas = []
    for k in sorted(grupos.keys()):
        partes = sorted(grupos[k], key=lambda item: item[0])
        linha = " ".join(p[1] for p in partes).strip()
        if linha:
            linhas.append(linha)
    return linhas


def _juntar_spans_celula(c_spans: List[Tuple[float, float, str]]) -> str:
    """Une spans ordenados de uma célula, colando glifos acentuados isolados na mesma linha."""
    if not c_spans:
        return ""
    ordenados = sorted(c_spans, key=lambda item: (round(item[1] / 3.0), item[0]))
    partes: List[str] = [ordenados[0][2]]
    prev_x, prev_y, prev_t = ordenados[0]
    for sx, sy, st in ordenados[1:]:
        mesma_linha = abs(sy - prev_y) <= 1.5
        glifo_acentuado = (
            (len(st) == 1 and ord(st) > 127 and st.isalpha())
            or (len(prev_t) == 1 and ord(prev_t) > 127 and prev_t.isalpha())
        )
        if mesma_linha and glifo_acentuado and (sx - prev_x) < 30.0:
            partes[-1] = partes[-1] + st
        else:
            partes.append(st)
        prev_x, prev_y, prev_t = sx, sy, st
    return _limpar_celula(" ".join(partes))


def _reconstruir_tabela_por_caixas(
    spans: List[Tuple[float, float, str]],
    boxes: List[Tuple[float, float, float, float]],
) -> Tuple[List[List[str]], float]:
    """
    Agrupa caixas (x0, y0, x1, y1) em linhas e preenche cada célula com os spans contidos.
    Retorna `(linhas_tabela, y_top_inicio_tabela)`.
    """
    if not boxes:
        return [], float("inf")

    row_groups: Dict[float, List[Tuple[float, float, float, float]]] = {}
    for b in sorted(boxes, key=lambda item: (item[1], item[0])):
        b_h = b[3] - b[1]
        placed = False
        for ky, group in row_groups.items():
            g_h = group[0][3] - group[0][1]
            if abs(b[1] - ky) <= 2.5 and abs(b_h - g_h) <= 3.0:
                group.append(b)
                placed = True
                break
        if not placed:
            row_groups[b[1]] = [b]

    linhas_caixas = [
        sorted(row_groups[k], key=lambda item: item[0])
        for k in sorted(row_groups.keys())
        if len(row_groups[k]) >= 3
    ]
    if not linhas_caixas:
        return [], float("inf")

    # Mapeia cada span à única célula que melhor o contém (evitando vazamento entre linhas)
    cell_texts: Dict[Tuple[int, int], List[Tuple[float, float, str]]] = defaultdict(list)
    flat_cells: List[Tuple[int, int, float, float, float, float]] = []
    for r_idx, r_boxes in enumerate(linhas_caixas):
        for c_idx, (x0, y0, x1, y1) in enumerate(r_boxes):
            flat_cells.append((r_idx, c_idx, x0, y0, x1, y1))

    for sx, sy, st in spans:
        melhor_cell = None
        melhor_dist = float("inf")
        # Centro visual aproximado do caractere acima da baseline (y_top)
        sy_adj = sy - 2.5
        for r_idx, c_idx, x0, y0, x1, y1 in flat_cells:
            if (x0 - 2.0) <= sx <= (x1 + 2.0) and (y0 - 0.5) <= sy_adj <= (y1 + 0.5):
                dist = abs(sy_adj - (y0 + y1) / 2.0) + abs(sx - (x0 + x1) / 2.0) * 0.01
                if dist < melhor_dist:
                    melhor_dist = dist
                    melhor_cell = (r_idx, c_idx)
        if melhor_cell is not None:
            cell_texts[melhor_cell].append((sx, sy, st))

    tabela: List[List[str]] = []
    for r_idx, r_boxes in enumerate(linhas_caixas):
        row_cells: List[str] = []
        for c_idx in range(len(r_boxes)):
            c_spans = cell_texts.get((r_idx, c_idx), [])
            row_cells.append(_juntar_spans_celula(c_spans))
        if any(row_cells):
            tabela.append(row_cells)

    y_inicio = min(b[1] for b in linhas_caixas[0])
    return tabela, y_inicio


def _reconstruir_tabela_sem_bordas(
    paginas_spans: List[List[Tuple[float, float, str]]],
) -> Tuple[List[str], List[List[str]]]:
    """
    Fallback para PDFs/XPS sem bordas vetoriais: detecta a linha de cabeçalho pelos
    títulos das colunas e agrupa os textos abaixo usando os limites horizontais X.
    """
    if not paginas_spans:
        return [], []

    header_y = None
    header_cols: List[Tuple[float, str]] = []
    linhas_topo: List[str] = []

    # Procura cabeçalho na primeira página (ou primeira página com cabeçalho válido)
    start_page = 0
    for p_idx, spans in enumerate(paginas_spans):
        grupos: Dict[int, List[Tuple[float, float, str]]] = defaultdict(list)
        for x, y, t in spans:
            grupos[round(y / 4.0)].append((x, y, t))
        for k in sorted(grupos.keys()):
            items = sorted(grupos[k], key=lambda item: item[0])
            # Junta tokens contíguos da mesma frase de cabeçalho (ex: "Data de Nascimento")
            merged: List[Tuple[float, float, str]] = []
            for x, y, t in items:
                if merged:
                    est_end = merged[-1][0] + len(merged[-1][2]) * 5.2
                    if (x - est_end) < 12.0:
                        merged[-1] = (merged[-1][0], merged[-1][1], f"{merged[-1][2]} {t}")
                        continue
                merged.append((x, y, t))

            campos = [classificar_cabecalho_coluna(it[2]) for it in merged]
            if "nome" in campos and sum(1 for c in campos if c) >= 2:
                header_y = max(it[1] for it in merged)
                header_cols = [(it[0], it[2]) for it in merged if classificar_cabecalho_coluna(it[2])]
                start_page = p_idx
                # Tudo acima do header_y na página 0 vira linhas_topo
                spans_topo = [s for s in spans if s[1] < min(it[1] for it in merged) - 3.0]
                linhas_topo = _spans_para_linhas_texto(spans_topo)
                break
        if header_cols:
            break

    if not header_cols:
        todas_linhas = []
        for spans in paginas_spans:
            todas_linhas.extend(_spans_para_linhas_texto(spans))
        return todas_linhas, []

    header_cols.sort(key=lambda item: item[0])
    # Limites X (pontos médios entre cabeçalhos consecutivos)
    limites_x: List[Tuple[float, float]] = []
    for i, (cx, _) in enumerate(header_cols):
        x_left = -1e6 if i == 0 else (header_cols[i - 1][0] + cx) / 2.0
        x_right = 1e6 if i == len(header_cols) - 1 else (cx + header_cols[i + 1][0]) / 2.0
        limites_x.append((x_left, x_right))

    rows: List[List[str]] = [[txt for _, txt in header_cols]]
    for p_idx in range(start_page, len(paginas_spans)):
        spans = paginas_spans[p_idx]
        grupos: Dict[int, List[Tuple[float, str]]] = defaultdict(list)
        for x, y, t in spans:
            if p_idx == start_page and header_y is not None and y <= header_y + 12.0:
                continue
            grupos[round(y / 3.5)].append((x, t))
        for k in sorted(grupos.keys()):
            row_cells = [""] * len(header_cols)
            for x, t in sorted(grupos[k], key=lambda item: item[0]):
                for c_idx, (xl, xr) in enumerate(limites_x):
                    if xl <= x < xr:
                        row_cells[c_idx] = (row_cells[c_idx] + " " + t).strip()
                        break
            if any(row_cells) and not _eh_linha_cabecalho_repetida(row_cells, rows[0]):
                rows.append(row_cells)

    return linhas_topo, rows


def _extrair_tabelas_pdf(pdf_path: str) -> Tuple[List[str], List[List[str]]]:
    reader = pypdf.PdfReader(pdf_path)
    todas_tabelas: List[List[List[str]]] = []
    paginas_spans: List[List[Tuple[float, float, str]]] = []
    linhas_topo: List[str] = []

    for p_idx, page in enumerate(reader.pages):
        pw = float(page.mediabox.width)
        ph = float(page.mediabox.height)

        spans: List[Tuple[float, float, str]] = []

        def visitor(text, cm, tm, fontDict, fontSize):
            t = text.strip()
            if t:
                spans.append((float(tm[4]), ph - float(tm[5]), t))

        page.extract_text(visitor_text=visitor)
        paginas_spans.append(spans)

        # Extrai retângulos de célula do stream vetorial
        boxes_set = set()
        try:
            cs = ContentStream(page.get_contents(), reader)
            for op in cs.operations:
                if op[1] == b"re" and len(op[0]) == 4:
                    x, y, w, h = [float(v) for v in op[0]]
                    if 8.0 < w < pw * 0.95 and 8.0 < h < ph * 0.5:
                        y_top = ph - (y + h)
                        boxes_set.add((round(x, 1), round(y_top, 1), round(x + w, 1), round(y_top + h, 1)))
        except Exception:
            pass

        tabela_pag, y_inicio = _reconstruir_tabela_por_caixas(spans, list(boxes_set))
        if tabela_pag:
            todas_tabelas.append(tabela_pag)
            if p_idx == 0:
                spans_topo = [s for s in spans if s[1] < y_inicio - 2.0]
                linhas_topo = _spans_para_linhas_texto(spans_topo)

    if todas_tabelas:
        if not linhas_topo and paginas_spans:
            linhas_topo = _spans_para_linhas_texto(paginas_spans[0][:25])
        return linhas_topo, _unificar_tabelas_sequenciais(todas_tabelas)

    return _reconstruir_tabela_sem_bordas(paginas_spans)


def _extrair_caixas_xps_page(root: ET.Element) -> List[Tuple[float, float, float, float]]:
    """Reconstrói células a partir de bordas horizontais e verticais <Path Data=...> no XPS."""
    h_ys: List[float] = []
    v_xs: List[float] = []
    h_segs: List[Tuple[float, float, float]] = []
    v_segs: List[Tuple[float, float, float]] = []

    num_re = re.compile(r"[-+]?\d*\.?\d+")
    for el in root.iter():
        if not el.tag.endswith("Path"):
            continue
        data = el.attrib.get("Data", "")
        if not data:
            continue
        nums = [float(x) for x in num_re.findall(data)]
        if len(nums) < 4:
            continue
        xs = nums[0::2]
        ys = nums[1::2]
        if not xs or not ys:
            continue
        x0, x1 = min(xs), max(xs)
        y0, y1 = min(ys), max(ys)
        w, h = x1 - x0, y1 - y0
        if h <= 2.0 and w >= 10.0:
            yc = round((y0 + y1) / 2.0, 1)
            h_ys.append(yc)
            h_segs.append((yc, x0, x1))
        elif w <= 2.0 and h >= 8.0:
            xc = round((x0 + x1) / 2.0, 1)
            v_xs.append(xc)
            v_segs.append((xc, y0, y1))

    if len(h_segs) < 4 or len(v_segs) < 4:
        return []

    def cluster_vals(vals: List[float], tol: float = 1.5) -> List[float]:
        out: List[float] = []
        for v in sorted(vals):
            if not out or abs(v - out[-1]) > tol:
                out.append(v)
        return out

    # Filtra apenas linhas horizontais/verticais dentro da faixa X/Y principal da tabela
    xs_unicos = cluster_vals(v_xs)
    ys_unicos = cluster_vals(h_ys)
    if len(xs_unicos) < 4 or len(ys_unicos) < 2:
        return []

    # Constrói grade a partir de segmentos reais adjacentes
    boxes: List[Tuple[float, float, float, float]] = []
    for yi in range(len(ys_unicos) - 1):
        y0, y1 = ys_unicos[yi], ys_unicos[yi + 1]
        if (y1 - y0) < 8.0 or (y1 - y0) > 250.0:
            continue
        # Colunas que realmente têm borda vertical cruzando [y0, y1]
        cols_x = [
            vx for vx in xs_unicos
            if any(abs(sx - vx) <= 1.5 and sy0 <= y0 + 2.0 and sy1 >= y1 - 2.0 for sx, sy0, sy1 in v_segs)
        ]
        if len(cols_x) < 4:
            continue
        for xi in range(len(cols_x) - 1):
            x0, x1 = cols_x[xi], cols_x[xi + 1]
            if (x1 - x0) >= 8.0:
                boxes.append((x0, y0, x1, y1))
    return boxes


def _extrair_tabelas_xps(xps_path: str) -> Tuple[List[str], List[List[str]]]:
    todas_tabelas: List[List[List[str]]] = []
    paginas_spans: List[List[Tuple[float, float, str]]] = []
    linhas_topo: List[str] = []

    with zipfile.ZipFile(xps_path, "r") as zf:
        page_files = sorted(
            n for n in zf.namelist()
            if re.match(r"Documents/\d+/Pages/\d+\.fpage$", n, re.IGNORECASE)
        )
        for p_idx, pf in enumerate(page_files):
            root = ET.fromstring(zf.read(pf))
            spans: List[Tuple[float, float, str]] = []
            for el in root.iter():
                if not el.tag.endswith("Glyphs"):
                    continue
                txt = (el.attrib.get("UnicodeString") or "").strip()
                if not txt:
                    continue
                try:
                    ox = float(el.attrib.get("OriginX", "0"))
                    oy = float(el.attrib.get("OriginY", "0"))
                except ValueError:
                    continue
                spans.append((ox, oy, txt))

            paginas_spans.append(spans)
            boxes = _extrair_caixas_xps_page(root)
            tabela_pag, y_inicio = _reconstruir_tabela_por_caixas(spans, boxes)
            if tabela_pag:
                todas_tabelas.append(tabela_pag)
                if p_idx == 0:
                    spans_topo = [s for s in spans if s[1] < y_inicio - 2.0]
                    linhas_topo = _spans_para_linhas_texto(spans_topo)

    if todas_tabelas:
        if not linhas_topo and paginas_spans:
            linhas_topo = _spans_para_linhas_texto(paginas_spans[0][:25])
        return linhas_topo, _unificar_tabelas_sequenciais(todas_tabelas)

    return _reconstruir_tabela_sem_bordas(paginas_spans)


def extrair_tabela_bruta_documento(file_path: str) -> Tuple[List[str], List[List[str]]]:
    """Lê um arquivo (.pdf, .docx, .xlsx, .csv, .xps) retornando `(linhas_topo, tabela_rows)`."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".docx":
        return _extrair_tabelas_docx(file_path)
    if ext == ".xlsx":
        return _extrair_tabelas_xlsx(file_path)
    if ext == ".csv":
        return _extrair_tabelas_csv(file_path)
    if ext == ".pdf":
        return _extrair_tabelas_pdf(file_path)
    if ext == ".xps":
        return _extrair_tabelas_xps(file_path)
    if ext == ".xls":
        raise ValueError(
            "O formato antigo '.xls' não é suportado diretamente. "
            "Salve a planilha como '.xlsx' ou '.pdf' no Excel e tente novamente."
        )
    raise ValueError(f"Formato de arquivo não suportado: '{ext}'. Use PDF, Word (.docx), Excel (.xlsx/.csv) ou XPS.")


def montar_passageiros_de_tabela(
    colunas_origem: List[str],
    linhas_dados: List[List[str]],
    mapeamento: Dict[str, int],
    clinica_padrao: str = "",
) -> List[Dict[str, Any]]:
    """Converte linhas tabulares e mapeamento de colunas na lista de passageiros do gerador."""
    if "nome" not in mapeamento:
        raise ValueError(
            "Não foi possível identificar a coluna de Nome/Paciente na tabela. "
            "Verifique o arquivo ou use 'Mapear Colunas...' para selecionar a coluna manualmente."
        )

    idx_nome = mapeamento["nome"]
    idx_contato = mapeamento.get("contato")
    idx_local = mapeamento.get("local")
    idx_hora = mapeamento.get("hora")
    idx_estab = mapeamento.get("estabelecimento")
    idx_proc = mapeamento.get("procedimento")
    idx_c = mapeamento.get("c")
    idx_tipo = mapeamento.get("tipo")

    passageiros: List[Dict[str, Any]] = []
    for row in linhas_dados:
        if not row or not any(row):
            continue
        if _eh_linha_cabecalho_repetida(row, colunas_origem):
            continue

        def get_col(idx: Optional[int]) -> str:
            if idx is None or idx < 0 or idx >= len(row):
                return ""
            return _limpar_celula(row[idx])

        nome = get_col(idx_nome)
        if not nome or nome == "-":
            continue
        norm_nome = normalizar_texto_cabecalho(nome)
        if norm_nome in ("paciente", "nome", "nome completo", "total"):
            continue

        tipo_raw = get_col(idx_tipo).lower()
        tipo = "Acompanhante" if "acomp" in tipo_raw else "Paciente"

        estab = get_col(idx_estab) or clinica_padrao
        if "SANTA CASA DE MONTES CLAROS" in estab.upper() and "IRMANDADE" in estab.upper():
            estab = "SANTA CASA DE MONTES CLAROS"

        passageiros.append({
            "seat": "",
            "tipo": tipo,
            "nome": nome,
            "contato": get_col(idx_contato),
            "estabelecimento": estab,
            "hora": _limpar_hora(get_col(idx_hora)),
            "procedimento": get_col(idx_proc),
            "c": get_col(idx_c),
            "local": get_col(idx_local),
            "is_volta_only": False,
        })

    return passageiros
