import datetime
import os
import re
from typing import Any, Dict, List, Optional, Tuple
import pypdf

from core.table_extractor import (
    _detectar_cabecalho_e_mapeamento,
    extrair_metadados_texto,
    extrair_tabela_bruta_documento,
    montar_passageiros_de_tabela,
)

DIAS_SEMANA = {
    0: "SEGUNDA-FEIRA",
    1: "TERÇA-FEIRA",
    2: "QUARTA-FEIRA",
    3: "QUINTA-FEIRA",
    4: "SEXTA-FEIRA",
    5: "SÁBADO",
    6: "DOMINGO",
}


def calcular_dia_e_nome_arquivo(destino: str, data_viagem: str) -> Tuple[str, str]:
    """Calcula `(dia_semana, filename_sugerido)` a partir de `destino` e `data_viagem`."""
    dest_limpo = " ".join((destino or "MONTES CLAROS").split()).upper() or "MONTES CLAROS"
    data_limpa = (data_viagem or "").strip()
    try:
        dt_obj = datetime.datetime.strptime(data_limpa, "%d/%m/%Y")
        dia_semana = DIAS_SEMANA.get(dt_obj.weekday(), "SEGUNDA-FEIRA")
        data_arquivo = dt_obj.strftime("%d-%m-%Y")
    except Exception:
        dia_semana = "SEXTA-FEIRA"
        data_arquivo = data_limpa.replace("/", "-") or datetime.date.today().strftime("%d-%m-%Y")
    filename_sugerido = f"VIAGEM {dest_limpo} {data_arquivo}.docx"
    return dia_semana, filename_sugerido


def _eh_pdf_mapa_viagem(full_text: str) -> bool:
    """Identifica o layout oficial do PDF 'mapa-viagem' (PageSaúde)."""
    if re.search(r"INFORMAÇÕES DE PASSAGEIROS (?:IDA|VOLTA)\s*-\s*TOTAL:", full_text):
        return True
    if "Assento" in full_text and "Estabelecimento" in full_text and "Observação:" in full_text:
        return True
    return False


def _extrair_mapa_viagem_de_texto(full_text: str) -> Dict[str, Any]:
    """Extrai os dados estruturados do layout oficial 'mapa-viagem'."""
    motorista = ""
    motorista_match = re.search(r"Motorista\s+(.*?)\s+(\(\d{2}\)\s*[\d-]+|-)", full_text)
    if motorista_match:
        motorista = motorista_match.group(1).strip()

    veiculo = ""
    data_viagem = ""
    hora_saida = "05:00"
    destino = "MONTES CLAROS"

    route_match = re.search(r"Rota\s+Data e Hora ida\s+Data e Hora Volta\s+Veículo\s*\n(.*?)\n", full_text)
    if route_match:
        route_line = route_match.group(1).strip()
        dt_match = re.search(r"(\d{2}/\d{2}/\d{4})\s*-\s*(\d{2}:\d{2})", route_line)
        if dt_match:
            data_viagem = dt_match.group(1)
            hora_saida = dt_match.group(2)

        if "/" in route_line:
            parts = route_line.split("/")[1].split("-")[0].strip()
            if parts:
                destino = parts.upper()

        veic_match = re.search(r"([A-Z0-9]{7})$", route_line)
        if veic_match:
            veiculo = veic_match.group(1)

    if not data_viagem:
        dt_any = re.search(r"(\d{2}/\d{2}/\d{4})", full_text)
        if dt_any:
            data_viagem = dt_any.group(1)
        else:
            data_viagem = datetime.date.today().strftime("%d/%m/%Y")

    dia_semana, filename_sugerido = calcular_dia_e_nome_arquivo(destino, data_viagem)

    clean_text = re.sub(r"Data de emissão:.*?\nhttps://pagesaude\.com\.br", "", full_text, flags=re.DOTALL)
    clean_text = re.sub(r"Assento Tipo Nome Documento Estabelecimento Hora\s*Atendimento", "", clean_text)

    parts = re.split(r"INFORMAÇÕES DE PASSAGEIROS (IDA|VOLTA)\s*-\s*TOTAL:\s*(\d+)", clean_text)

    def parse_passenger_block(block_text: str) -> List[Dict[str, Any]]:
        pattern = r"(?m)^(\d+)\s+(Paciente|Acompanhante)\s+(.*?)\s*Observação:\s*(.*?)(?=(?:^\d+\s+(?:Paciente|Acompanhante))|\Z)"
        matches = re.findall(pattern, block_text, re.DOTALL)
        passengers = []
        for seat, tipo, body, _obs in matches:
            body = " ".join(body.split())
            doc_match = re.search(r"(XXX\.\d{3}\.\d{3}-XX|-)", body)
            if doc_match:
                nome = body[:doc_match.start()].strip()
                after_doc = body[doc_match.end():].strip()
                time_match = re.search(r"(\d{1,2}:\d{2}|-)$", after_doc)
                if time_match:
                    hora = time_match.group(1)
                    estabel = after_doc[:time_match.start()].strip()
                else:
                    hora = ""
                    estabel = after_doc
            else:
                nome = body
                estabel = ""
                hora = ""

            if hora == "-":
                hora = ""
            if estabel == "-":
                estabel = ""

            estabel = estabel.strip()
            if "SANTA CASA DE MONTES CLAROS" in estabel.upper() and "IRMANDADE" in estabel.upper():
                estabel = "SANTA CASA DE MONTES CLAROS"

            passengers.append({
                "seat": seat.strip(),
                "tipo": tipo.strip(),
                "nome": nome.strip(),
                "estabelecimento": estabel.strip(),
                "hora": hora.strip(),
                "is_volta_only": False,
            })
        return passengers

    ida_passengers = parse_passenger_block(parts[3]) if len(parts) > 3 else []
    volta_passengers = parse_passenger_block(parts[6]) if len(parts) > 6 else []

    ida_nomes = {p["nome"].strip().upper() for p in ida_passengers if p["nome"].strip()}
    volta_only = []
    nomes_genericos_acomp = {"ACOMP", "ACOMP.", "ACOMPANHANTE", "-"}
    for vp in volta_passengers:
        nome_clean = vp["nome"].strip().upper()
        if nome_clean and nome_clean not in nomes_genericos_acomp and nome_clean not in ida_nomes:
            vp["is_volta_only"] = True
            volta_only.append(vp)

    all_passengers = ida_passengers + volta_only

    return {
        "destino": destino,
        "data_viagem": data_viagem,
        "dia_semana": dia_semana,
        "hora_saida": hora_saida,
        "motorista": motorista,
        "veiculo": veiculo,
        "total_passageiros": len(all_passengers),
        "total_disponiveis": len(all_passengers),
        "passageiros": all_passengers,
        "passageiros_todos": all_passengers,
        "veiculo_titulo": "",
        "vagas_veiculo": None,
        "qtd_passageiros": len(all_passengers),
        "filename_sugerido": filename_sugerido,
        "formato_origem": "mapa_viagem_pdf",
        "colunas_origem": [],
        "mapeamento_colunas": {},
        "linhas_dados": [],
        "clinica_padrao": "",
    }


def extrair_dados_documento(
    file_path: str,
    mapeamento_colunas: Optional[Dict[str, int]] = None,
    permitir_mapeamento_incompleto: bool = False,
) -> Dict[str, Any]:
    """
    Extrai os dados da viagem e lista de passageiros a partir de PDF (mapa-viagem ou planilha),
    Word (.docx), Excel (.xlsx/.csv) ou XPS (.xps).
    """
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Arquivo não encontrado: {file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        reader = pypdf.PdfReader(file_path)
        full_text = "\n".join([page.extract_text() or "" for page in reader.pages])
        if _eh_pdf_mapa_viagem(full_text):
            return _extrair_mapa_viagem_de_texto(full_text)

    linhas_topo, tabela_rows = extrair_tabela_bruta_documento(file_path)
    if not tabela_rows:
        raise ValueError("Nenhuma tabela ou planilha de passageiros foi encontrada no arquivo selecionado.")

    meta = extrair_metadados_texto(linhas_topo, file_path)
    h_idx, mapa_auto = _detectar_cabecalho_e_mapeamento(tabela_rows)

    if h_idx is not None:
        colunas_origem = tabela_rows[h_idx]
        linhas_dados = tabela_rows[h_idx + 1:]
    else:
        colunas_origem = tabela_rows[0]
        linhas_dados = tabela_rows[1:] if len(tabela_rows) > 1 else []

    mapa_final = dict(mapeamento_colunas) if mapeamento_colunas is not None else dict(mapa_auto)

    if "nome" in mapa_final:
        passageiros = montar_passageiros_de_tabela(
            colunas_origem=colunas_origem,
            linhas_dados=linhas_dados,
            mapeamento=mapa_final,
            clinica_padrao=meta["clinica_padrao"],
        )
    elif permitir_mapeamento_incompleto:
        passageiros = []
    else:
        raise ValueError(
            "Não foi possível identificar automaticamente a coluna de Nome/Paciente no documento. "
            f"Colunas encontradas: {', '.join(c for c in colunas_origem if c) or '(nenhuma)'}"
        )

    destino = meta["destino"]
    data_viagem = meta["data_viagem"]
    dia_semana, filename_sugerido = calcular_dia_e_nome_arquivo(destino, data_viagem)

    return {
        "destino": destino,
        "data_viagem": data_viagem,
        "dia_semana": dia_semana,
        "hora_saida": meta["hora_saida"],
        "motorista": "",
        "veiculo": "",
        "total_passageiros": len(passageiros),
        "total_disponiveis": len(passageiros),
        "passageiros": passageiros,
        "passageiros_todos": list(passageiros),
        "veiculo_titulo": "",
        "vagas_veiculo": None,
        "qtd_passageiros": len(passageiros),
        "filename_sugerido": filename_sugerido,
        "formato_origem": "tabela_generica",
        "colunas_origem": colunas_origem,
        "mapeamento_colunas": mapa_final,
        "linhas_dados": linhas_dados,
        "clinica_padrao": meta["clinica_padrao"],
    }


def reaplicar_dados_viagem(
    dados: Dict[str, Any],
    destino: Optional[str] = None,
    data_viagem: Optional[str] = None,
    hora_saida: Optional[str] = None,
    novo_mapeamento: Optional[Dict[str, int]] = None,
    veiculo_titulo: Optional[str] = None,
    vagas_veiculo: Optional[int] = None,
    qtd_passageiros: Optional[int] = None,
) -> Dict[str, Any]:
    """Atualiza metadados editados na interface, veículo/vagas/quantidade ou mapeamento de colunas."""
    atualizado = dict(dados)

    if destino is not None:
        atualizado["destino"] = " ".join(destino.split()).upper() or "MONTES CLAROS"
    if data_viagem is not None:
        atualizado["data_viagem"] = data_viagem.strip()
    if hora_saida is not None:
        atualizado["hora_saida"] = hora_saida.strip() or "05:00"

    dia_semana, filename_sugerido = calcular_dia_e_nome_arquivo(
        atualizado["destino"], atualizado["data_viagem"]
    )
    atualizado["dia_semana"] = dia_semana
    atualizado["filename_sugerido"] = filename_sugerido

    if novo_mapeamento is not None and atualizado.get("formato_origem") == "tabela_generica":
        passageiros_todos = montar_passageiros_de_tabela(
            colunas_origem=atualizado.get("colunas_origem", []),
            linhas_dados=atualizado.get("linhas_dados", []),
            mapeamento=novo_mapeamento,
            clinica_padrao=atualizado.get("clinica_padrao", ""),
        )
        atualizado["mapeamento_colunas"] = dict(novo_mapeamento)
        atualizado["passageiros_todos"] = passageiros_todos
        atualizado["total_disponiveis"] = len(passageiros_todos)
        atualizado["passageiros"] = list(passageiros_todos)
        atualizado["total_passageiros"] = len(passageiros_todos)

    if veiculo_titulo is not None:
        atualizado["veiculo_titulo"] = " ".join(veiculo_titulo.split()).upper()

    if vagas_veiculo is not None:
        atualizado["vagas_veiculo"] = vagas_veiculo

    todos = atualizado.get("passageiros_todos")
    if todos is None:
        todos = atualizado.get("passageiros", [])

    if qtd_passageiros is not None:
        qtd_lim = max(0, min(int(qtd_passageiros), len(todos)))
        atualizado["qtd_passageiros"] = qtd_lim
        atualizado["passageiros"] = list(todos[:qtd_lim])
        atualizado["total_passageiros"] = len(atualizado["passageiros"])
    elif novo_mapeamento is not None and atualizado.get("qtd_passageiros") is not None:
        qtd_lim = max(0, min(int(atualizado["qtd_passageiros"]), len(todos)))
        atualizado["qtd_passageiros"] = qtd_lim
        atualizado["passageiros"] = list(todos[:qtd_lim])
        atualizado["total_passageiros"] = len(atualizado["passageiros"])

    return atualizado


def extrair_dados_pdf(pdf_path: str) -> Dict[str, Any]:
    """Compatibilidade retroativa: aceita PDF mapa-viagem ou qualquer documento suportado."""
    return extrair_dados_documento(pdf_path)
