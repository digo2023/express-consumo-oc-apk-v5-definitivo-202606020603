# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from typing import Dict, Iterable, List, Optional, Tuple
from collections import defaultdict

from pypdf import PdfReader
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from fpdf import FPDF


class ErroConferenciaOC(Exception):
    pass


@dataclass
class ItemNecessario:
    item: str
    un: str
    necessario: float
    categoria: str = ""
    codigos: str = ""


@dataclass
class ItemOC:
    codigo: str
    produto_original: str
    produto_base: str
    un_original: str
    quantidade_original: float
    un_convertida: str
    quantidade_convertida: float
    entrega: str
    utilizacao: str
    observacao_conversao: str = ""


@dataclass
class LinhaConferencia:
    produto: str
    unidade: str
    necessario: float
    comprado: float
    diferenca: float
    data_utilizacao: str
    observacao: str
    produto_oc: str = ""
    score: float = 0.0
    status: str = ""
    entrega: str = ""
    categoria: str = ""


def sem_acento(txt: object) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", str(txt or "")) if unicodedata.category(c) != "Mn")


def br_float(valor: object) -> float:
    s = str(valor or "").strip().replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0


def fmt_qtd(valor: float) -> str:
    return f"{float(valor):,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")


SINONIMOS = {
    "DIANTEIRO 8KGX CX": "DIANTEIRO",
    "DIANTEIRO 8KG X CX": "DIANTEIRO",
    "PANCETA APERITIVO X KG": "PANCETA APERITIVO",
    "PANCETA APERITIVO X K": "PANCETA APERITIVO",
    "BIFE DE PATINHO 90G 100G": "BIFE DE PATINHO 90G",
    "BIFE DE PATINHO 90G 100 G": "BIFE DE PATINHO 90G",
}


def compactar_porcionamento(s: str) -> str:
    return re.sub(r"\b(\d+)\s*G\b", r"\1G", s)


def limpar_texto_produto(txt: object, remover_embalagem: bool = True) -> str:
    s = sem_acento(txt).upper()
    s = compactar_porcionamento(s)
    if remover_embalagem:
        s = re.sub(r"\b\d+[,.]?\d*\s*KG\s*X\s*(CX|PC)\b", " ", s)
        s = re.sub(r"\b\d+\s*UN\s*X\s*\d+\s*BJ\s*X\s*CX\b", " ", s)
        s = re.sub(r"\b\d+\s*G\s*X\s*(UN|PC|CX)\b", " ", s)
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    for a, b in SINONIMOS.items():
        s = s.replace(a, b)
    return re.sub(r"\s+", " ", s).strip()


def score_nome(a: str, b: str) -> float:
    a2 = limpar_texto_produto(a)
    b2 = limpar_texto_produto(b)
    if not a2 or not b2:
        return 0.0
    if a2 == b2:
        return 1.0
    # trava gramatura: 56G, 90G, 100G não podem ser confundidos
    ga = set(re.findall(r"\b\d+G\b", a2))
    gb = set(re.findall(r"\b\d+G\b", b2))
    if ga and gb and ga != gb:
        return 0.0
    ta = set(a2.split())
    tb = set(b2.split())
    inter = len(ta & tb) / max(1, len(ta | tb))
    seq = SequenceMatcher(None, a2, b2).ratio()
    return max(seq * 0.55 + inter * 0.45, inter)


def ler_pdf_texto(path: str) -> str:
    try:
        reader = PdfReader(path)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception as exc:
        raise ErroConferenciaOC(f"Não consegui ler o PDF: {exc}")


def extrair_itens_necessarios(xlsx_consumo: str) -> Tuple[List[ItemNecessario], str]:
    if not os.path.exists(xlsx_consumo):
        raise ErroConferenciaOC("Excel do consumo semanal não encontrado.")
    wb = load_workbook(xlsx_consumo, data_only=True)
    if "Consolidado" not in wb.sheetnames:
        raise ErroConferenciaOC("Excel do consumo não contém aba Consolidado.")
    ws = wb["Consolidado"]
    itens: List[ItemNecessario] = []
    headers = [str(c.value or "").strip().lower() for c in ws[1]]
    def idx(nome):
        for i, h in enumerate(headers, 1):
            if nome in h:
                return i
        return None
    c_cat = idx("categoria") or 1
    c_cod = idx("codigo") or idx("codigos") or 2
    c_item = idx("item") or 3
    c_un = idx("un") or 4
    c_total = idx("total") or 5
    for row in range(2, ws.max_row + 1):
        item = str(ws.cell(row, c_item).value or "").strip()
        if not item:
            continue
        itens.append(ItemNecessario(
            item=item,
            un=str(ws.cell(row, c_un).value or "").strip().upper(),
            necessario=float(ws.cell(row, c_total).value or 0),
            categoria=str(ws.cell(row, c_cat).value or ""),
            codigos=str(ws.cell(row, c_cod).value or ""),
        ))
    return itens, "Consumo semanal gerado pelo aplicativo"


def converter_embalagem(nome: str, un: str, qtd: float) -> Tuple[str, float, str]:
    s = sem_acento(nome).upper()
    un = un.upper()
    if un in {"KG", "LT", "UN"}:
        return un, qtd, ""
    m = re.search(r"(\d+(?:[,.]\d+)?)\s*KG\s*X\s*(CX|PC)", s)
    if m and un in {"CX", "PC"}:
        fator = br_float(m.group(1))
        return "KG", qtd * fator, f"Convertido: {fmt_qtd(qtd)} {un} x {fmt_qtd(fator)} KG"
    m = re.search(r"(\d+)\s*UN\s*X\s*(\d+)\s*BJ\s*X\s*CX", s)
    if m and un == "CX":
        fator = int(m.group(1)) * int(m.group(2))
        return "UN", qtd * fator, f"Convertido: {fmt_qtd(qtd)} CX x {fator} UN"
    return un, qtd, "Sem conversão automática da embalagem"


def extrair_itens_oc(oc_pdf: str) -> Tuple[List[ItemOC], str]:
    texto = ler_pdf_texto(oc_pdf)
    linhas = [l.strip() for l in texto.splitlines() if l.strip()]
    periodo = ""
    itens: List[ItemOC] = []
    padrao = re.compile(
        r"^(\d\.\d{2}\.\d{2}\.\d{3}\.\d{2})\s+(.+)\s+(KG|LT|UN|PC|CX)\s+([0-9.]+,[0-9]+)\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})\b",
        re.I,
    )
    for linha in linhas:
        mp = re.search(r"Per[ií]odo de Entrega\s+(\d{2}/\d{2}/\d{4}\s+a\s+\d{2}/\d{2}/\d{4})", linha, re.I)
        if mp:
            periodo = mp.group(1)
        m = padrao.search(linha)
        if not m:
            continue
        cod, nome, un, qtd_txt, entrega, utilizacao = m.groups()
        qtd = br_float(qtd_txt)
        un2, qtd2, obs = converter_embalagem(nome, un, qtd)
        itens.append(ItemOC(cod, nome.strip(), limpar_texto_produto(nome), un.upper(), qtd, un2, qtd2, entrega, utilizacao, obs))
    if not itens:
        raise ErroConferenciaOC("Não consegui extrair itens da Ordem de Compra. Envie o PDF original da OC, não print/foto.")
    return itens, periodo or "Período não identificado"


def codigos_set(codigos: str) -> set:
    return set(re.findall(r"\d\.\d{2}\.\d{2}\.\d{3}\.\d{2}", codigos or ""))


def realizar_conferencia(itens_nec: List[ItemNecessario], itens_oc: List[ItemOC]) -> Tuple[List[LinhaConferencia], List[LinhaConferencia]]:
    faltantes: List[LinhaConferencia] = []
    sobras: List[LinhaConferencia] = []
    usados = set()

    for nec in itens_nec:
        melhor_idx = None
        melhor_score = 0.0
        nec_codes = codigos_set(nec.codigos)
        for idx, oc in enumerate(itens_oc):
            if idx in usados:
                continue
            if oc.un_convertida != nec.un:
                continue
            sc = 0.0
            if nec_codes and oc.codigo in nec_codes:
                sc = 1.0
            else:
                sc = score_nome(nec.item, oc.produto_original)
            if sc > melhor_score:
                melhor_score = sc
                melhor_idx = idx

        if melhor_idx is None or melhor_score < 0.72:
            faltantes.append(LinhaConferencia(nec.item, nec.un, nec.necessario, 0.0, nec.necessario, "", "Não localizado com segurança na OC", score=melhor_score, status="FALTANTE", categoria=nec.categoria))
            continue

        oc = itens_oc[melhor_idx]
        usados.add(melhor_idx)
        diff = oc.quantidade_convertida - nec.necessario
        if diff < -0.001:
            faltantes.append(LinhaConferencia(nec.item, nec.un, nec.necessario, oc.quantidade_convertida, abs(diff), oc.utilizacao, "Quantidade comprada menor que a necessária", oc.produto_original, melhor_score, "FALTANTE", oc.entrega, nec.categoria))
        elif diff > 0.001:
            sobras.append(LinhaConferencia(nec.item, nec.un, nec.necessario, oc.quantidade_convertida, diff, oc.utilizacao, "Quantidade comprada maior que a necessária", oc.produto_original, melhor_score, "SOBRA", oc.entrega, nec.categoria))

    for idx, oc in enumerate(itens_oc):
        if idx not in usados:
            sobras.append(LinhaConferencia(oc.produto_original, oc.un_convertida, 0.0, oc.quantidade_convertida, oc.quantidade_convertida, oc.utilizacao, "Item existe na OC, mas não foi localizado no consumo necessário", oc.produto_original, 0.0, "NÃO PREVISTO", oc.entrega, ""))
    return faltantes, sobras


class PDFConf(FPDF):
    def footer(self):
        self.set_y(-10)
        self.set_font("Helvetica", "", 8)
        self.cell(0, 5, f"{datetime.now().strftime('%d/%m/%Y')} - By Maicon", align="R")


def gerar_pdf_conferencia(linhas: List[LinhaConferencia], path: str, titulo: str, periodo_consumo: str, periodo_oc: str, tipo: str, logo_path: Optional[str] = None):
    pdf = PDFConf(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 17)
    pdf.cell(0, 10, titulo, align="C", ln=1)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 6, f"Consumo: {periodo_consumo} | OC: {periodo_oc}", align="C", ln=1)
    pdf.ln(4)
    headers = ["Nº", "PRODUTO", "UN", "NECESS.", "COMPRADO", "DIF.", "UTILIZAÇÃO", "OBSERVAÇÃO"]
    widths = [10, 85, 14, 25, 25, 25, 28, 78]
    pdf.set_fill_color(180, 210, 230)
    pdf.set_font("Helvetica", "B", 7)
    for h, w in zip(headers, widths):
        pdf.cell(w, 7, h, border=1, fill=True)
    pdf.ln(7)
    pdf.set_font("Helvetica", "", 7)
    if not linhas:
        pdf.cell(0, 8, "Nenhum item encontrado neste relatório.", ln=1)
    for n, l in enumerate(linhas, 1):
        if pdf.get_y() > 185:
            pdf.add_page()
            pdf.set_fill_color(180, 210, 230)
            pdf.set_font("Helvetica", "B", 7)
            for h, w in zip(headers, widths):
                pdf.cell(w, 7, h, border=1, fill=True)
            pdf.ln(7)
            pdf.set_font("Helvetica", "", 7)
        vals = [n, l.produto, l.unidade, fmt_qtd(l.necessario), fmt_qtd(l.comprado), fmt_qtd(l.diferenca), l.data_utilizacao, l.observacao]
        for v, w in zip(vals, widths):
            pdf.cell(w, 6, str(v)[:55], border=1)
        pdf.ln(6)
    pdf.output(path)


def gerar_excel(faltantes: List[LinhaConferencia], sobras: List[LinhaConferencia], xlsx: str):
    wb = Workbook()
    for title, linhas in [("Faltantes", faltantes), ("Sobras", sobras)]:
        ws = wb.active if title == "Faltantes" else wb.create_sheet(title)
        ws.title = title
        ws.append(["Produto", "Unidade", "Necessário", "Comprado", "Diferença", "Utilização", "Entrega", "Observação", "Produto OC", "Score", "Status", "Categoria"])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="9C0006" if title == "Faltantes" else "1F4E79")
            c.alignment = Alignment(horizontal="center")
        for l in linhas:
            ws.append([l.produto, l.unidade, l.necessario, l.comprado, l.diferenca, l.data_utilizacao, l.entrega, l.observacao, l.produto_oc, l.score, l.status, l.categoria])
        ws.column_dimensions["A"].width = 55
        ws.column_dimensions["H"].width = 45
        ws.column_dimensions["I"].width = 55
    wb.save(xlsx)


def executar_conferencia_oc(relatorio_consumo_xlsx: str, ordem_compra_pdf: str, pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, object]:
    os.makedirs(pasta_saida, exist_ok=True)
    itens_nec, periodo_consumo = extrair_itens_necessarios(relatorio_consumo_xlsx)
    itens_oc, periodo_oc = extrair_itens_oc(ordem_compra_pdf)
    faltantes, sobras = realizar_conferencia(itens_nec, itens_oc)
    pdf_falt = os.path.join(pasta_saida, "relatorio_itens_faltantes.pdf")
    pdf_sobra = os.path.join(pasta_saida, "relatorio_itens_sobras.pdf")
    xlsx = os.path.join(pasta_saida, "conferencia_oc.xlsx")
    gerar_pdf_conferencia(faltantes, pdf_falt, "RELATÓRIO DE ITENS FALTANTES", periodo_consumo, periodo_oc, "faltantes", logo_path)
    gerar_pdf_conferencia(sobras, pdf_sobra, "RELATÓRIO DE ITENS COM SOBRA / EXCEDENTE", periodo_consumo, periodo_oc, "sobras", logo_path)
    gerar_excel(faltantes, sobras, xlsx)
    return {"pdf_faltantes": pdf_falt, "pdf_sobras": pdf_sobra, "xlsx": xlsx, "faltantes": len(faltantes), "sobras": len(sobras), "itens_necessarios": len(itens_nec), "itens_oc": len(itens_oc), "total_linhas": len(faltantes)+len(sobras)}
