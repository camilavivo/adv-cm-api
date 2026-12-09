# -*- coding: utf-8 -*-
"""
Módulo responsável por preencher o Formulário de Controle de Mudanças (Anexo 01 POP-NO-GQ-165 Rev.13)
em conformidade com BPF e formatação padrão da ADV Farma.
"""

from io import BytesIO
from datetime import datetime
import re
import unicodedata
from docx import Document
from docx.table import _Cell
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ====== PADRÕES DE FORMATAÇÃO ======
FORM_FONT_NAME = "Arial"
FORM_FONT_SIZE_PT = 9
FORM_FONT_COLOR = RGBColor(89, 89, 89)  # Cinza padrão (Plano de Fundo 1 – mais escuro 35%)

HDR_FONT_NAME = "Arial"
HDR_FONT_SIZE_PT = 11
HDR_FONT_COLOR = RGBColor(0, 0, 0)  # Preto

# ==============================================================
# FUNÇÕES DE APOIO – FORMATAÇÃO E ESCRITA
# ==============================================================

def _format_paragraph(p, *, name, size_pt, color_rgb, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """Aplica alinhamento e fonte ao parágrafo e seus runs."""
    p.alignment = align
    for r in (p.runs or [p.add_run("")]):
        r.font.name = name
        r.font.size = Pt(size_pt)
        r.font.color.rgb = color_rgb


def _write_cell_value(cell, value: str):
    """
    Escreve texto em uma célula da TABELA do formulário:
    - Quebra em linhas por '\n'
    - Arial 9, justificado, cor RGB(89,89,89)
    """
    value = str(value or "").strip()
    cell.text = ""
    lines = value.split("\n") if value else [""]

    for i, ln in enumerate(lines):
        p = cell.paragraphs[i] if i < len(cell.paragraphs) else cell.add_paragraph("")
        if not p.runs:
            p.add_run(ln)
        else:
            p.runs[0].text = ln
        _format_paragraph(p, name=FORM_FONT_NAME, size_pt=FORM_FONT_SIZE_PT, color_rgb=FORM_FONT_COLOR)


def _write_header_cm_in_place(doc: Document, numero_cm: str):
    """
    Procura no CABEÇALHO a célula cujo texto é 'CM' (ou 'CMI')
    e substitui pelo número informado (Arial 11, preto, justificado).
    """
    if not numero_cm:
        raise ValueError("Numero CM obrigatorio")

    target_labels = {"CM", "CMI"}
    for section in doc.sections:
        header = section.header
        for tbl in header.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    text = cell.text.strip().upper()
                    if text in target_labels:
                        cell.text = str(numero_cm)
                        for p in cell.paragraphs:
                            _format_paragraph(
                                p,
                                name=HDR_FONT_NAME,
                                size_pt=HDR_FONT_SIZE_PT,
                                color_rgb=HDR_FONT_COLOR,
                                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                            )
                        return  # encontrado uma vez, encerra
    raise ValueError("Celula CM do cabecalho nao encontrada")


def _format_date_ddmmyyyy(value: str) -> str:
    """Converte datas ISO (aaaa-mm-dd) para dd/mm/aaaa."""
    if not value:
        return "—"
    v = value.strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(v, fmt)
            return dt.strftime("%d/%m/%Y")
        except Exception:
            continue
    return v


# ==============================================================
# MAPAS DE CAMPOS (labels)
# ==============================================================

LABELS = {
    "DATA": "DATA",
    "SOLICITANTE": "SOLICITANTE",
    "DEPARTAMENTO": "DEPARTAMENTO",
    "TITULO": "TÍTULO MUDANÇA",
    "CARATER": "CARÁTER MUDANÇA",
    "RETORNO": "RETORNO MUDANÇA",
    "SITUACAO": "SITUAÇÃO ATUAL",
    "ALTERACAO": "ALTERAÇÃO PROPOSTA",
    "JUST_MUD": "JUSTIFICATIVA MUDANÇA",
    "DESC_ITEM": "DESCRIÇÃO ITEM",
    "NUM_CORR": "NÚMERO CORRESPONDENTE",
    "ABRANGENCIA": "ABRANGÊNCIA DA MUDANÇA",
    "REFERE": "MUDANÇA REFERE-SE Á",
    "IMPACTO": "POTENCIAL IMPACTO AVALIADO",
    "CLASSIF": "CLASSIFICAÇÃO DA CRITICIDADE",
    "JUST_CLASSIF": "JUSTIFICATIVA DA CLASSIFICAÇÃO",
    "ANEXOS": "ANEXOS",
    "PLANO": "PLANO DE IMPLEMENTAÇÃO",
    "TREIN": "EXECUÇÃO DO TREINAMENTO",
    "VOE": "VERIFICAÇÃO DE EFICÁCIA (VoE) PÓS IMPLEMENTAÇÃO",
    "RES_VOE": "RESULTADOS DA VoE",
    "OBS": "OBSERVAÇÕES FINAIS",
}

TODOS_SETORES_MODELO = [
    "Farmacêutico Responsável","Garantia da Qualidade","Operações","Diretoria ou Conselho",
    "Almoxarifado","Comercial","Compras","Controle da Qualidade","Expedição","Faturamento",
    "Financeiro / Custos","Fiscal/Contábil","Informática (TI)","Manutenção","Planejamento (PCP)",
    "Produção","Regulatório","Terceiros","Validação",
]
OBRIGATORIOS_SECAO5 = {"Farmacêutico Responsável","Diretoria ou Conselho","Regulatório"}


# ==============================================================
# FUNÇÕES PRINCIPAIS DE PREENCHIMENTO
# ==============================================================

def _norm(value):
    value = unicodedata.normalize("NFD", str(value or ""))
    value = "".join(c for c in value if unicodedata.category(c) != "Mn")
    return " ".join(value.casefold().split()).rstrip(":")


def _right_cell(doc, label):
    matches = []
    for table in doc.tables:
        for row in table.rows:
            cells = [_Cell(tc, table) for tc in row._tr.tc_lst]
            if len(cells) == 2 and cells[0]._tc is not cells[1]._tc and _norm(cells[0].text) == _norm(label):
                if not any(c._tc is cells[1]._tc for c in matches):
                    matches.append(cells[1])
    if len(matches) != 1:
        raise ValueError("Campo ausente ou ambiguo no modelo: " + label)
    return matches[0]


def _set_cell_right_of_label(doc, label, value):
    _write_cell_value(_right_cell(doc, label), value)
    return True


def _append_text(cell, value):
    if not value:
        return
    for line in str(value).split("\n"):
        p = cell.add_paragraph(line)
        _format_paragraph(p, name=FORM_FONT_NAME, size_pt=FORM_FONT_SIZE_PT,
                          color_rgb=FORM_FONT_COLOR)


def _mark_choices(doc, label, selected):
    """Marcar somente os glifos originais. Nunca apagar rótulos nem opções."""
    cell = _right_cell(doc, label)
    runs = []
    offset = 0
    parts = []
    for p in cell.paragraphs:
        for run in p.runs:
            value = run.text
            runs.append((offset, offset + len(value), run))
            parts.append(value)
            offset += len(value)
        parts.append("\n")
        offset += 1
    value = "".join(parts)
    options = {}
    for m in re.finditer(r"[☐☒☑]\s*([^☐☒☑]+)", value):
        key = _norm(m.group(1))
        options.setdefault(key, []).append(m.start())
    if not options:
        raise ValueError("Opcoes originais nao encontradas: " + label)
    wanted = {_norm(s) for s in selected}
    for key in wanted:
        if key not in options or (len(options[key]) != 1 and key != "almoxarifado"):
            raise ValueError("Opcao ausente ou ambigua em " + label + ": " + key)
    positions = {options[key][0] for key in wanted}
    for lo, hi, run in runs:
        raw = run.text
        new = "".join(("☒" if lo+i in positions else "☐") if ch in "☐☒☑" else ch
                      for i, ch in enumerate(raw))
        if new != raw:
            # Os glifos são texto no modelo Rev.13; manter rPr e demais runs.
            run.text = new
    return cell


def _preencher_secao5(doc, departamentos_pertinentes):
    pertinentes = {_norm(x) for x in OBRIGATORIOS_SECAO5 | {"Garantia da Qualidade"}}
    pertinentes.update(_norm(x) for x in departamentos_pertinentes or [])
    allowed = {_norm(x) for x in TODOS_SETORES_MODELO}
    if not pertinentes <= allowed:
        raise ValueError("Departamento nao existente no formulario")
    for table in doc.tables:
        for row in table.rows:
            cells = [_Cell(tc, table) for tc in row._tr.tc_lst]
            if len(cells) != 4:
                continue
            dept = _norm(cells[0].text)
            if dept in allowed and dept not in pertinentes:
                # Campo NOME, nunca VISTO ou DATA; preservar nomes preimpressos.
                if cells[1].text.strip():
                    _append_text(cells[1], "Não aplicável")
                else:
                    _write_cell_value(cells[1], "Não aplicável")

def preencher_docx_from_payload(template_path: str, payload: dict) -> bytes:
    """Função principal: preenche o template DOCX e retorna o binário do arquivo."""
    doc = Document(template_path)
    join = lambda xs: "\n".join(xs) if xs else ""

    # ====== Cabeçalho ======
    _write_header_cm_in_place(doc, payload.get("numero_cm", "") or "")

    # ====== Seções 1 a 3 ======
    _set_cell_right_of_label(doc, LABELS["DATA"], _format_date_ddmmyyyy(payload.get("data", "")))
    _set_cell_right_of_label(doc, LABELS["SOLICITANTE"], payload.get("solicitante", "—"))
    _set_cell_right_of_label(doc, LABELS["DEPARTAMENTO"], payload.get("departamento", "—"))
    _set_cell_right_of_label(doc, LABELS["TITULO"], payload.get("titulo_mudanca", "—"))
    _set_cell_right_of_label(doc, LABELS["CARATER"], payload["caracter_mudanca"])
    _set_cell_right_of_label(doc, LABELS["RETORNO"], payload.get("retorno_mudanca_temp") or "")
    _set_cell_right_of_label(doc, LABELS["SITUACAO"], payload.get("situacao_atual", "—"))
    _set_cell_right_of_label(doc, LABELS["ALTERACAO"], payload.get("alteracao_proposta", "—"))
    _set_cell_right_of_label(doc, LABELS["JUST_MUD"], payload.get("justificativa_mudanca", "—"))

    # ====== Seção 3 ======
    _set_cell_right_of_label(doc, LABELS["DESC_ITEM"], join(payload.get("descricoes_itens")))
    _set_cell_right_of_label(doc, LABELS["NUM_CORR"], join(payload.get("numeros_correspondentes")))
    _append_text(_mark_choices(doc, LABELS["ABRANGENCIA"], payload.get("abrangencia_opcoes", [])), payload["abrangencia"])
    _append_text(_mark_choices(doc, LABELS["REFERE"], payload.get("mudanca_refere_se", [])), payload.get("mudanca_detalhes"))
    _append_text(_mark_choices(doc, LABELS["IMPACTO"], payload.get("impactos", [])), payload.get("impactos_detalhes"))
    _mark_choices(doc, LABELS["CLASSIF"], [{"CRÍTICA":"Crítico", "MAIOR":"Maior", "MENOR":"Menor"}[payload["classificacao"]]])
    _set_cell_right_of_label(doc, LABELS["JUST_CLASSIF"], payload.get("justificativa_classificacao", "—"))

    # ====== Seção 4 ======
    _mark_choices(doc, LABELS["ANEXOS"], payload.get("anexos_aplicaveis", []))
    if payload.get("anexos_numeros"):
        _set_cell_right_of_label(doc, "DESCREVA O NÚMERO DO ANEXO", join(payload["anexos_numeros"]))

    # ====== Seção 5 ======
    _preencher_secao5(doc, payload.get("departamentos_pertinentes"))

    # ====== Seção 6 ======
    plano = payload.get("plano_implementacao") or []
    plano_numerado = "\n".join(f"{i+1}. {item}" for i, item in enumerate(plano)) if plano else "—"
    _set_cell_right_of_label(doc, LABELS["PLANO"], plano_numerado)

    executed = payload.get("treinamento_executado")
    cell = _mark_choices(doc, LABELS["TREIN"], [] if executed is None else ["Sim" if executed else "Não"])
    _append_text(cell, "Necessidade de treinamento: " +
                 ("Sim" if payload["treinamento_necessario"] else "Não") +
                 ". " + payload["justificativa_treinamento"])
    if executed is True:
        _set_cell_right_of_label(doc, "NÚMERO", payload["numero_treinamento"])
    # A seção 6 é planejamento. Não declarar resultados executados.
    _set_cell_right_of_label(
        doc, LABELS["VOE"],
        "Critérios: " + payload["voe_criterios"] +
        "\nPeríodo: " + payload["voe_periodo"] +
        "\nResponsável proposto: " + payload["voe_responsavel"] +
        "\nResultados esperados (planejamento): " + payload["voe_resultados_esperados"]
    )
    # RESULTADOS DA VoE, vistos, datas de aprovação e seção 7 permanecem originais.

    # ====== Retorno ======
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()
