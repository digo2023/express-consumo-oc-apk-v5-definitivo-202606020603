# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from collections import defaultdict
from typing import Dict, Iterable, List, Optional, Tuple

from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from fpdf import FPDF


class ErroAnalitico(Exception):
    pass


@dataclass
class ItemAnalitico:
    data: str
    turno: str
    servico: str
    codigo: str
    item: str
    un: str
    qtd: float
    categoria: str


DIAS_PT = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]
UNIDADES = {"KG", "LT", "UN", "PC", "CX"}


def sem_acento(txt: object) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", str(txt or "")) if unicodedata.category(c) != "Mn")


def br_float(valor: object) -> float:
    s = str(valor or "").strip().replace(" ", "")
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def fmt_qtd(valor: float) -> str:
    return f"{float(valor):,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_periodo(texto: str) -> Tuple[datetime, datetime]:
    m = re.search(r"(\d{2}/\d{2}/\d{4})\s*(?:a|até|-|A)\s*(\d{2}/\d{2}/\d{4})", texto or "", re.I)
    if not m:
        raise ErroAnalitico("Período inválido. Use o formato: 11/06/2026 a 17/06/2026")
    ini = datetime.strptime(m.group(1), "%d/%m/%Y")
    fim = datetime.strptime(m.group(2), "%d/%m/%Y")
    if fim < ini:
        raise ErroAnalitico("A data final não pode ser menor que a data inicial.")
    return ini, fim


def data_no_periodo(data: str, ini: datetime, fim: datetime) -> bool:
    try:
        d = datetime.strptime(data, "%d/%m/%Y")
        return ini <= d <= fim
    except Exception:
        return False


def nome_dia(data: str) -> str:
    try:
        return DIAS_PT[datetime.strptime(data, "%d/%m/%Y").weekday()]
    except Exception:
        return ""


def label_turnos(turnos: Iterable[str]) -> str:
    ts = {str(t).upper() for t in turnos}
    if ts == {"A", "B", "C"}:
        return "Todos os turnos: A Almoço, B Janta e C Ceia"
    mapa = {"A": "A Almoço", "B": "B Janta", "C": "C Ceia"}
    return ", ".join(mapa.get(t, t) for t in sorted(ts))


def normalizar_turno_servico(linha: str) -> Tuple[str, str]:
    s = sem_acento(linha).upper()
    if "CEIA" in s:
        return "C", "Ceia"
    if "JANT" in s:
        return "B", "Janta"
    if "ALMOC" in s or "ALMOCO" in s:
        return "A", "Almoço"
    return "", ""


def categoria_item(codigo: str, item: str) -> str:
    s = sem_acento(item).upper()
    c = codigo.strip()
    termos_prot = [
        "CARNE", "FRANGO", "BOVINA", "SUINA", "LINGUICA", "LINGUICA", "CALABRESA",
        "HAMBURGUER", "SASSAMI", "PEIXE", "PESCADA", "OVO", "QUEIJO", "MUSSARELA",
        "BACON", "KIBE", "FEIJOADA", "PANCETA", "SOBREPALETA"
    ]
    if c.startswith("1.01.") or c.startswith("1.11.") or c.startswith("1.02.03.") or any(t in s for t in termos_prot):
        return "PROTEÍNAS"
    if c.startswith("1.17.") or any(t in s for t in ["ALFACE", "TOMATE", "CEBOLA", "BANANA", "MACA", "MAÇA", "LARANJA", "BATATA", "CENOURA", "MAMAO", "MAMÃO", "COUVE", "ABACAXI"]):
        return "HORTIFRUTI"
    return "NÃO PERECÍVEIS"


def limpar_item(nome: str) -> str:
    s = sem_acento(nome).upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s


def extrair_texto_pdf(caminho_pdf: str) -> str:
    try:
        reader = PdfReader(caminho_pdf)
        partes = []
        for page in reader.pages:
            partes.append(page.extract_text() or "")
        texto = "\n".join(partes)
    except Exception as exc:
        raise ErroAnalitico(f"Não consegui ler o PDF do analítico: {exc}")
    if len(texto.strip()) < 200:
        raise ErroAnalitico("O PDF parece não ter texto pesquisável. Gere o PDF original do sistema, não uma foto/print.")
    return texto


def extrair_itens_pdf(analitico_pdf: str, periodo: str, turnos: Iterable[str]) -> Tuple[List[ItemAnalitico], Dict[str, object]]:
    ini, fim = parse_periodo(periodo)
    turnos_set = {str(t).upper() for t in turnos}
    texto = extrair_texto_pdf(analitico_pdf)
    linhas = [l.strip() for l in texto.splitlines() if l.strip()]

    data_atual = ""
    turno_atual = ""
    servico_atual = ""
    itens: List[ItemAnalitico] = []

    # Produto + Qtde Prevista + Per Capita + Unidade.
    # Ex: 1.01.02.071.00 CARNE BOVINA BIFE DE PATINHO 90G 45,00000 0,09000 KG
    padrao_item = re.compile(
        r"^(\d\.\d{2}\.\d{2}\.\d{3}\.\d{2})\s+(.+?)\s+([0-9.]+,[0-9]+)\s+(KG|LT|UN|PC|CX)\s*([0-9.]+,[0-9]+)\b",
        re.I,
    )

    for linha in linhas:
        mdata = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", linha)
        if mdata and re.search(r"segunda|terça|terca|quarta|quinta|sexta|sábado|sabado|domingo", sem_acento(linha), re.I):
            data_atual = mdata.group(1)

        t, serv = normalizar_turno_servico(linha)
        if t:
            turno_atual = t
            servico_atual = serv

        m = padrao_item.search(linha)
        if not m:
            continue
        codigo, nome, qtd_prevista_txt, un, _percapita = m.groups()
        if not data_atual or not data_no_periodo(data_atual, ini, fim):
            continue
        if turno_atual not in turnos_set:
            continue
        qtd = br_float(qtd_prevista_txt)
        if qtd <= 0:
            continue
        item = limpar_item(nome)
        cat = categoria_item(codigo, item)
        itens.append(ItemAnalitico(data_atual, turno_atual, servico_atual, codigo, item, un.upper(), qtd, cat))

    if len(itens) < 20:
        raise ErroAnalitico(
            f"Extração muito baixa ({len(itens)} registros). Verifique se o período digitado bate com o PDF e se o arquivo é a Requisição Analítica original."
        )

    datas = sorted({i.data for i in itens}, key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
    prots = [i for i in itens if i.categoria == "PROTEÍNAS"]
    meta = {
        "arquivo_base": os.path.basename(analitico_pdf),
        "periodo": f"{ini.strftime('%d/%m/%Y')} a {fim.strftime('%d/%m/%Y')}",
        "periodo_titulo": f"{ini.strftime('%d/%m/%Y')} A {fim.strftime('%d/%m/%Y')}",
        "turnos": label_turnos(turnos_set),
        "datas": datas,
        "registros": len(itens),
        "registros_proteinas": len(prots),
        "proteinas_unicas": len({(p.item, p.un) for p in prots}),
        "criterio": "Soma a coluna Qtde. Prevista do analítico por data, turno, item e unidade.",
    }
    return itens, meta


def consolidar(itens: List[ItemAnalitico]) -> List[Dict[str, object]]:
    acc: Dict[Tuple[str, str, str], Dict[str, object]] = {}
    for i in itens:
        key = (i.categoria, i.item, i.un)
        if key not in acc:
            acc[key] = {"categoria": i.categoria, "item": i.item, "un": i.un, "total": 0.0, "codigos": set()}
        acc[key]["total"] = float(acc[key]["total"]) + i.qtd
        acc[key]["codigos"].add(i.codigo)
    out = []
    for v in acc.values():
        out.append({**v, "codigos": ", ".join(sorted(v["codigos"]))})
    return sorted(out, key=lambda x: (str(x["categoria"]), str(x["item"])))


def detalhes_proteinas(itens: List[ItemAnalitico]) -> Dict[Tuple[str, str], List[ItemAnalitico]]:
    d: Dict[Tuple[str, str], List[ItemAnalitico]] = defaultdict(list)
    for i in itens:
        if i.categoria == "PROTEÍNAS":
            d[(i.item, i.un)].append(i)
    return dict(sorted(d.items(), key=lambda kv: kv[0][0]))


class PDFReport(FPDF):
    def __init__(self, titulo_rodape: str):
        super().__init__(orientation="L", unit="mm", format="A4")
        self.titulo_rodape = titulo_rodape
        self.set_auto_page_break(auto=True, margin=12)

    def footer(self):
        self.set_y(-10)
        self.set_font("Helvetica", "", 8)
        self.cell(0, 5, f"{datetime.now().strftime('%d/%m/%Y')} - By Maicon", align="R")


def cell_line(pdf: FPDF, cols, widths, fill=False, bold=False, h=7):
    pdf.set_font("Helvetica", "B" if bold else "", 8)
    for txt, w in zip(cols, widths):
        pdf.cell(w, h, str(txt)[:90], border=1, fill=fill)
    pdf.ln(h)


def gerar_excel(itens: List[ItemAnalitico], consolidados: List[Dict[str, object]], meta: Dict[str, object], xlsx_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Consolidado"
    headers = ["Categoria", "Codigos", "Item", "UN", "Total"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E79")
        c.alignment = Alignment(horizontal="center")
    for r in consolidados:
        ws.append([r["categoria"], r["codigos"], r["item"], r["un"], float(r["total"])])
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 8
    ws.column_dimensions["E"].width = 14

    ws2 = wb.create_sheet("Detalhado")
    ws2.append(["Data", "Dia", "Turno", "Servico", "Codigo", "Item", "Categoria", "UN", "Qtde"])
    for c in ws2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="9C0006")
    for i in itens:
        ws2.append([i.data, nome_dia(i.data), i.turno, i.servico, i.codigo, i.item, i.categoria, i.un, i.qtd])
    ws2.column_dimensions["F"].width = 55

    ws3 = wb.create_sheet("Resumo")
    for k, v in meta.items():
        ws3.append([str(k), ", ".join(v) if isinstance(v, list) else str(v)])
    wb.save(xlsx_path)


def gerar_pdf(itens: List[ItemAnalitico], consolidados: List[Dict[str, object]], meta: Dict[str, object], pdf_path: str):
    pdf = PDFReport("consumo semanal")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 17)
    pdf.cell(0, 10, f"RELATÓRIO DE CONSUMO SEMANAL - {meta['periodo_titulo']}", align="C", ln=1)
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 7, f"Quantidade total necessária por produto, considerando: {meta['turnos']}.", align="C", ln=1)
    pdf.ln(3)

    info = [
        ("Arquivo base", meta["arquivo_base"]),
        ("Período conferido", meta["periodo"]),
        ("Turnos conferidos", meta["turnos"]),
        ("Datas conferidas", ", ".join(meta["datas"])),
        ("Registros no período/turnos", meta["registros"]),
        ("Registros de proteínas", meta["registros_proteinas"]),
        ("Proteínas únicas", meta["proteinas_unicas"]),
        ("Critério", meta["criterio"]),
    ]
    for k, v in info:
        pdf.set_font("Helvetica", "B", 8)
        pdf.set_fill_color(220, 235, 245)
        pdf.cell(55, 7, str(k), border=1, fill=True)
        pdf.set_font("Helvetica", "", 8)
        pdf.cell(220, 7, str(v)[:160], border=1)
        pdf.ln(7)

    prots = [r for r in consolidados if r["categoria"] == "PROTEÍNAS"]
    pdf.ln(5)
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 8, "1. RESUMO TOTAL DAS PROTEÍNAS", ln=1)
    pdf.set_fill_color(156, 0, 6)
    pdf.set_text_color(255, 255, 255)
    cell_line(pdf, ["PROTEÍNA", "UN", f"TOTAL {meta['periodo_titulo']}"], [190, 25, 55], True, True)
    pdf.set_text_color(0, 0, 0)
    for r in prots:
        cell_line(pdf, [r["item"], r["un"], fmt_qtd(float(r["total"]))], [190, 25, 55])

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 8, "2. DIAS DE USO DAS PROTEÍNAS - ITEM POR ITEM", ln=1)
    grupos = detalhes_proteinas(itens)
    for (item, un), linhas in grupos.items():
        total = sum(x.qtd for x in linhas)
        if pdf.get_y() > 175:
            pdf.add_page()
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(0, 7, f"{item} - Total: {fmt_qtd(total)} {un}", ln=1)
        pdf.set_fill_color(245, 205, 205)
        cell_line(pdf, ["DATA", "DIA DA SEMANA", "TURNO", "QTDE", "UN"], [38, 65, 25, 35, 20], True, True, h=6)
        for x in sorted(linhas, key=lambda a: (datetime.strptime(a.data, "%d/%m/%Y"), a.turno)):
            cell_line(pdf, [x.data, nome_dia(x.data), x.turno, fmt_qtd(x.qtd), x.un], [38, 65, 25, 35, 20], h=6)
        pdf.ln(2)

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 8, "3. LISTA COMPLETA CONSOLIDADA POR CATEGORIA", ln=1)
    for cat in ["PROTEÍNAS", "NÃO PERECÍVEIS", "HORTIFRUTI"]:
        rows = [r for r in consolidados if r["categoria"] == cat]
        if not rows:
            continue
        if pdf.get_y() > 175:
            pdf.add_page()
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 8, f"{cat} - Total de itens: {len(rows)}", ln=1)
        pdf.set_fill_color(31, 78, 121)
        pdf.set_text_color(255, 255, 255)
        cell_line(pdf, ["ITEM", "UN", "TOTAL"], [200, 25, 45], True, True, h=6)
        pdf.set_text_color(0, 0, 0)
        for r in rows:
            if pdf.get_y() > 188:
                pdf.add_page()
                pdf.set_fill_color(31, 78, 121)
                pdf.set_text_color(255, 255, 255)
                cell_line(pdf, ["ITEM", "UN", "TOTAL"], [200, 25, 45], True, True, h=6)
                pdf.set_text_color(0, 0, 0)
            cell_line(pdf, [r["item"], r["un"], fmt_qtd(float(r["total"]))], [200, 25, 45], h=6)
        pdf.ln(3)

    pdf.output(pdf_path)


def gerar_relatorio_consumo(itens: List[ItemAnalitico], meta: Dict[str, object], pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, object]:
    os.makedirs(pasta_saida, exist_ok=True)
    consolidados = consolidar(itens)
    pdf = os.path.join(pasta_saida, "relatorio_consumo_semanal.pdf")
    xlsx = os.path.join(pasta_saida, "relatorio_consumo_semanal.xlsx")
    gerar_pdf(itens, consolidados, meta, pdf)
    gerar_excel(itens, consolidados, meta, xlsx)
    return {"pdf": pdf, "xlsx": xlsx, "itens": len(consolidados)}


def executar_geracao_consumo(analitico_pdf: str, periodo: str, turnos: Iterable[str], pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, object]:
    itens, meta = extrair_itens_pdf(analitico_pdf, periodo, turnos)
    arquivos = gerar_relatorio_consumo(itens, meta, pasta_saida, logo_path=logo_path)
    return {**arquivos, "meta": meta, "itens_extraidos": len(itens), "itens_consolidados": arquivos["itens"]}
