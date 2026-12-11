"""
Gerador reprodutivel da solucao de Gestao de Chamados de TI e SLA.

Gera automaticamente:
- planilha/gestao_chamados_ti_sla.xlsx (4 abas, formulas OOXML dinamicas,
  formatacao condicional e 3 graficos nativos)
- bi/base_chamados_bi.csv (UTF-8 com BOM, delimitador ';')
- assets/dashboard_preview.png (painel executivo 1600x920 a 150 DPI)

Uso:
    python scripts/gerar_planilha_helpdesk.py
"""

from __future__ import annotations

import csv
import random
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent.parent
PLANILHA_PATH = BASE_DIR / "planilha" / "gestao_chamados_ti_sla.xlsx"
CSV_PATH = BASE_DIR / "bi" / "base_chamados_bi.csv"
PREVIEW_PATH = BASE_DIR / "assets" / "dashboard_preview.png"

SEED = 42
TOTAL_CHAMADOS = 120

CATEGORIAS = [
    "Rede/VPN",
    "Hardware",
    "Software/ERP",
    "Acessos/AD",
    "E-mail",
    "Impressoras",
]
PESOS_CATEGORIAS = [0.22, 0.17, 0.24, 0.18, 0.11, 0.08]

PRIORIDADES = ["Crítica", "Alta", "Média", "Baixa"]
PESOS_PRIORIDADES = [0.12, 0.24, 0.42, 0.22]

PARAMETROS_SLA = [
    ("Crítica", 2, "Nível 3 / Coordenação", "Indisponibilidade total de serviço crítico ou parada operacional."),
    ("Alta", 4, "Nível 2 / Especialista", "Degradação severa com impacto em múltiplos usuários ou área chave."),
    ("Média", 12, "Nível 1 / Analista Pleno", "Incidente localizado com solução de contorno disponível."),
    ("Baixa", 24, "Nível 1 / Suporte Padrão", "Requisições simples, dúvidas operacionais ou ajustes sem urgência."),
]
SLA_POR_PRIORIDADE = {p: h for p, h, _, _ in PARAMETROS_SLA}

TECNICOS = [
    "Lucas Ferreira",
    "Mariana Costa",
    "Rafael Oliveira",
    "Camila Santos",
    "Thiago Almeida",
]
# Probabilidade base de cumprimento de SLA por tecnico (diferenciacao realista)
PERF_TECNICOS = {
    "Lucas Ferreira": 0.91,
    "Mariana Costa": 0.94,
    "Rafael Oliveira": 0.84,
    "Camila Santos": 0.88,
    "Thiago Almeida": 0.77,
}
PESOS_TECNICOS = [0.22, 0.21, 0.20, 0.19, 0.18]

MESES = [
    ("2026-07", "Jul/2026", 2026, 7, 31, 18),
    ("2026-08", "Ago/2026", 2026, 8, 31, 20),
    ("2026-09", "Set/2026", 2026, 9, 30, 19),
    ("2026-10", "Out/2026", 2026, 10, 31, 21),
    ("2026-11", "Nov/2026", 2026, 11, 30, 22),
    ("2026-12", "Dez/2026", 2026, 12, 28, 20),
]


def gerar_chamados(seed: int = SEED) -> list[dict[str, Any]]:
    """Gera 120 chamados deterministicos e realistas de Jul/2026 a Dez/2026."""
    rng = random.Random(seed)
    chamados: list[dict[str, Any]] = []
    seq = 1

    for mes_ref, mes_label, ano, mes, max_dia, qtd in MESES:
        for _ in range(qtd):
            categoria = rng.choices(CATEGORIAS, weights=PESOS_CATEGORIAS, k=1)[0]
            prioridade = rng.choices(PRIORIDADES, weights=PESOS_PRIORIDADES, k=1)[0]
            tecnico = rng.choices(TECNICOS, weights=PESOS_TECNICOS, k=1)[0]

            dia = rng.randint(1, max_dia)
            hora = rng.randint(8, 17)
            minuto = rng.choice([0, 10, 15, 20, 30, 40, 45, 50])
            dt_abertura = datetime(ano, mes, dia, hora, minuto)

            # Define status realista: backlog concentrado nos meses finais
            if mes_ref in ("2026-07", "2026-08", "2026-09", "2026-10"):
                status = "Resolvido"
            elif mes_ref == "2026-11":
                status = "Resolvido" if rng.random() < 0.91 else "Em Andamento"
            else:
                r = rng.random()
                if r < 0.55:
                    status = "Resolvido"
                elif r < 0.80:
                    status = "Em Andamento"
                else:
                    status = "Aberto"

            meta_sla = SLA_POR_PRIORIDADE[prioridade]
            dt_fechamento: datetime | None = None
            tempo_horas: float | None = None
            status_sla = "Em Andamento"

            if status == "Resolvido":
                prob_no_prazo = PERF_TECNICOS[tecnico]
                if prioridade == "Crítica":
                    prob_no_prazo -= 0.06
                elif prioridade == "Baixa":
                    prob_no_prazo += 0.04

                if rng.random() < prob_no_prazo:
                    # Resolvido dentro do SLA
                    fator = rng.uniform(0.22, 0.94)
                else:
                    # Estouro de SLA realista
                    fator = rng.uniform(1.08, 1.85)

                minutos_duracao = max(18, int(round(meta_sla * fator * 60)))
                dt_fechamento = dt_abertura + timedelta(minutes=minutos_duracao)
                tempo_horas = round((dt_fechamento - dt_abertura).total_seconds() / 3600.0, 1)
                status_sla = "No Prazo" if tempo_horas <= meta_sla else "Fora do Prazo"

            chamados.append(
                {
                    "ID_Chamado": f"CH-2026-{seq:04d}",
                    "Mes_Ref": mes_ref,
                    "Mes_Label": mes_label,
                    "Categoria": categoria,
                    "Prioridade": prioridade,
                    "Tecnico": tecnico,
                    "Data_Abertura": dt_abertura,
                    "Data_Fechamento": dt_fechamento,
                    "Status": status,
                    "Meta_SLA_Horas": meta_sla,
                    "Tempo_Resolucao_Horas": tempo_horas,
                    "Status_SLA": status_sla,
                }
            )
            seq += 1

    # Ordena cronologicamente por data de abertura e renumera IDs
    chamados.sort(key=lambda c: c["Data_Abertura"])
    for idx, ch in enumerate(chamados, start=1):
        ch["ID_Chamado"] = f"CH-2026-{idx:04d}"

    assert len(chamados) == TOTAL_CHAMADOS
    return chamados


def exportar_csv(chamados: list[dict[str, Any]], caminho: Path) -> None:
    """Exporta base consolidada em UTF-8 com BOM e separador ';' para Power BI e Qlik."""
    caminho.parent.mkdir(parents=True, exist_ok=True)
    colunas = [
        "ID_Chamado",
        "Mes_Ref",
        "Categoria",
        "Prioridade",
        "Tecnico",
        "Data_Abertura",
        "Data_Fechamento",
        "Status",
        "Meta_SLA_Horas",
        "Tempo_Resolucao_Horas",
        "Status_SLA",
    ]
    with caminho.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=";", lineterminator="\n")
        writer.writerow(colunas)
        for ch in chamados:
            writer.writerow(
                [
                    ch["ID_Chamado"],
                    ch["Mes_Ref"],
                    ch["Categoria"],
                    ch["Prioridade"],
                    ch["Tecnico"],
                    ch["Data_Abertura"].strftime("%Y-%m-%d %H:%M:%S"),
                    ch["Data_Fechamento"].strftime("%Y-%m-%d %H:%M:%S") if ch["Data_Fechamento"] else "",
                    ch["Status"],
                    f"{ch['Meta_SLA_Horas']:.1f}",
                    f"{ch['Tempo_Resolucao_Horas']:.1f}" if ch["Tempo_Resolucao_Horas"] is not None else "",
                    ch["Status_SLA"],
                ]
            )


def _borda_fina(cor: str = "D8E0EB") -> Border:
    lado = Side(style="thin", color=cor)
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def _borda_card(cor_topo: str, cor_borda: str = "D8E0EB") -> Border:
    fino = Side(style="thin", color=cor_borda)
    topo = Side(style="medium", color=cor_topo)
    return Border(left=fino, right=fino, top=topo, bottom=fino)


def _aplicar_estilo_celula(
    cell: Any,
    *,
    font: Font | None = None,
    fill: PatternFill | None = None,
    alignment: Alignment | None = None,
    border: Border | None = None,
    number_format: str | None = None,
) -> None:
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if number_format is not None:
        cell.number_format = number_format


def gerar_planilha_excel(chamados: list[dict[str, Any]], caminho: Path) -> None:
    """Constroi o arquivo .xlsx executivo com 4 abas e formulas OOXML puras."""
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # Paleta executiva
    cor_navy = "1B2A4A"
    cor_sub_header = "243B6B"
    cor_cinza_fundo = "F4F6FA"
    cor_branco = "FFFFFF"
    cor_zebra = "F8FAFC"
    cor_texto = "1E293B"
    cor_muted = "64748B"
    cor_borda = "D8E0EB"
    cor_total = "E9EFF7"

    fill_navy = PatternFill("solid", fgColor=cor_navy)
    fill_sub = PatternFill("solid", fgColor=cor_sub_header)
    fill_branco = PatternFill("solid", fgColor=cor_branco)
    fill_zebra = PatternFill("solid", fgColor=cor_zebra)
    fill_total = PatternFill("solid", fgColor=cor_total)
    fill_fundo = PatternFill("solid", fgColor=cor_cinza_fundo)

    font_banner_titulo = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    font_banner_sub = Font(name="Calibri", size=10, color="CBD5E1")
    font_secao = Font(name="Calibri", size=11, bold=True, color=cor_navy)
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_td = Font(name="Calibri", size=10, color=cor_texto)
    font_td_bold = Font(name="Calibri", size=10, bold=True, color=cor_texto)
    font_kpi_label = Font(name="Calibri", size=8.5, bold=True, color=cor_muted)
    font_kpi_valor = Font(name="Calibri", size=18, bold=True, color=cor_navy)
    font_kpi_sub = Font(name="Calibri", size=8.5, color=cor_muted)

    borda_padrao = _borda_fina(cor_borda)
    borda_total = Border(
        top=Side(style="thin", color=cor_navy),
        bottom=Side(style="double", color=cor_navy),
        left=Side(style="thin", color=cor_borda),
        right=Side(style="thin", color=cor_borda),
    )

    n_rows = len(chamados)
    ultima_linha = n_rows + 1  # 121

    # =========================================================================
    # ABA 1: Dashboard
    # =========================================================================
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False
    ws_dash.sheet_properties.tabColor = cor_navy

    # Fundo suave na area visivel do painel
    for r in range(1, 39):
        for c in range(1, 16):
            ws_dash.cell(row=r, column=c).fill = fill_fundo

    # Larguras de coluna equilibradas (B:G bloco esquerdo, H espacador, I:N bloco direito)
    larguras_dash = {
        "A": 3,
        "B": 18,
        "C": 11,
        "D": 12,
        "E": 11,
        "F": 11,
        "G": 11,
        "H": 3,
        "I": 11,
        "J": 12,
        "K": 11,
        "L": 12,
        "M": 13,
        "N": 11,
        "O": 3,
    }
    for col_letra, largura in larguras_dash.items():
        ws_dash.column_dimensions[col_letra].width = largura

    ws_dash.row_dimensions[1].height = 10
    ws_dash.row_dimensions[2].height = 30
    ws_dash.row_dimensions[3].height = 20
    ws_dash.row_dimensions[4].height = 12
    ws_dash.row_dimensions[5].height = 20
    ws_dash.row_dimensions[6].height = 30
    ws_dash.row_dimensions[7].height = 18
    ws_dash.row_dimensions[8].height = 14
    ws_dash.row_dimensions[9].height = 22
    ws_dash.row_dimensions[10].height = 24
    for r in range(11, 18):
        ws_dash.row_dimensions[r].height = 21
    ws_dash.row_dimensions[18].height = 14

    # Banner executivo
    ws_dash.merge_cells("B2:N2")
    ws_dash.merge_cells("B3:N3")
    for r in (2, 3):
        for c in range(2, 15):
            ws_dash.cell(row=r, column=c).fill = fill_navy

    _aplicar_estilo_celula(
        ws_dash["B2"],
        font=font_banner_titulo,
        fill=fill_navy,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )
    ws_dash["B2"].value = "Painel de Gestão de Chamados de TI e SLA"

    _aplicar_estilo_celula(
        ws_dash["B3"],
        font=font_banner_sub,
        fill=fill_navy,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )
    ws_dash["B3"].value = "Monitoramento operacional · 6 meses de histórico"

    # 6 KPI Cards dinamicos (formulas OOXML puras referenciando Base_Chamados)
    kpis = [
        (
            "B",
            "C",
            "TOTAL DE CHAMADOS",
            f"=COUNTA(Base_Chamados!A2:A{ultima_linha})",
            "#,##0",
            "Volume consolidado",
            "2563EB",
        ),
        (
            "D",
            "E",
            "CHAMADOS RESOLVIDOS",
            f'=COUNTIF(Base_Chamados!H2:H{ultima_linha},"Resolvido")',
            "#,##0",
            "Encerrados no período",
            "10B981",
        ),
        (
            "F",
            "G",
            "CUMPRIMENTO DE SLA",
            f'=IFERROR(COUNTIF(Base_Chamados!K2:K{ultima_linha},"No Prazo")/COUNTIF(Base_Chamados!H2:H{ultima_linha},"Resolvido"),0)',
            "0.0%",
            "Meta corporativa >= 85%",
            "0284C7",
        ),
        (
            "I",
            "J",
            "TEMPO MÉDIO MTTR",
            f'=IFERROR(AVERAGEIF(Base_Chamados!H2:H{ultima_linha},"Resolvido",Base_Chamados!J2:J{ultima_linha}),0)',
            '0.0" h"',
            "Média de resolução",
            "7C3AED",
        ),
        (
            "K",
            "L",
            "CHAMADOS CRÍTICOS/ALTA",
            f'=COUNTIF(Base_Chamados!D2:D{ultima_linha},"Crítica")+COUNTIF(Base_Chamados!D2:D{ultima_linha},"Alta")',
            "#,##0",
            "Prioridade elevada",
            "DC2626",
        ),
        (
            "M",
            "N",
            "BACKLOG EM ABERTO",
            f'=COUNTIFS(Base_Chamados!H2:H{ultima_linha},"<>Resolvido")',
            "#,##0",
            "Aberto + Em andamento",
            "D97706",
        ),
    ]

    for c_ini, c_fim, titulo, formula, num_fmt, subtitulo, cor_accent in kpis:
        ws_dash.merge_cells(f"{c_ini}5:{c_fim}5")
        ws_dash.merge_cells(f"{c_ini}6:{c_fim}6")
        ws_dash.merge_cells(f"{c_ini}7:{c_fim}7")

        col_idx_ini = ws_dash[f"{c_ini}5"].column
        col_idx_fim = ws_dash[f"{c_fim}5"].column

        for r_card in (5, 6, 7):
            for c_card in range(col_idx_ini, col_idx_fim + 1):
                cell = ws_dash.cell(row=r_card, column=c_card)
                cell.fill = fill_branco
                left_side = Side(style="thin", color=cor_borda) if c_card == col_idx_ini else None
                right_side = Side(style="thin", color=cor_borda) if c_card == col_idx_fim else None
                top_side = Side(style="medium", color=cor_accent) if r_card == 5 else None
                bottom_side = Side(style="thin", color=cor_borda) if r_card == 7 else None
                cell.border = Border(left=left_side, right=right_side, top=top_side, bottom=bottom_side)

        cell_lbl = ws_dash[f"{c_ini}5"]
        cell_lbl.value = titulo
        cell_lbl.font = font_kpi_label
        cell_lbl.alignment = Alignment(horizontal="center", vertical="bottom")

        cell_val = ws_dash[f"{c_ini}6"]
        cell_val.value = formula
        cell_val.font = font_kpi_valor
        cell_val.alignment = Alignment(horizontal="center", vertical="center")
        cell_val.number_format = num_fmt

        cell_sub = ws_dash[f"{c_ini}7"]
        cell_sub.value = subtitulo
        cell_sub.font = font_kpi_sub
        cell_sub.alignment = Alignment(horizontal="center", vertical="top")

    # Titulos das tabelas
    ws_dash.merge_cells("B9:G9")
    ws_dash["B9"].value = "Desempenho por Categoria"
    ws_dash["B9"].font = font_secao
    ws_dash["B9"].alignment = Alignment(horizontal="left", vertical="center")

    ws_dash.merge_cells("I9:N9")
    ws_dash["I9"].value = "Evolução Mensal (Jul/2026 a Dez/2026)"
    ws_dash["I9"].font = font_secao
    ws_dash["I9"].alignment = Alignment(horizontal="left", vertical="center")

    # Tabela 1: Desempenho por Categoria (B10:G17)
    headers_t1 = ["Categoria", "Volume", "Resolvidos", "No Prazo", "% SLA", "MTTR (h)"]
    for offset, h_text in enumerate(headers_t1):
        c = 2 + offset
        cell = ws_dash.cell(row=10, column=c, value=h_text)
        _aplicar_estilo_celula(
            cell,
            font=font_th,
            fill=fill_sub,
            alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
            border=borda_padrao,
        )

    for idx, cat in enumerate(CATEGORIAS):
        r = 11 + idx
        row_fill = fill_branco if idx % 2 == 0 else fill_zebra
        vals = [
            cat,
            f"=COUNTIF(Base_Chamados!$C$2:$C${ultima_linha},B{r})",
            f'=COUNTIFS(Base_Chamados!$C$2:$C${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido")',
            f'=COUNTIFS(Base_Chamados!$C$2:$C${ultima_linha},B{r},Base_Chamados!$K$2:$K${ultima_linha},"No Prazo")',
            f'=IFERROR(COUNTIFS(Base_Chamados!$C$2:$C${ultima_linha},B{r},Base_Chamados!$K$2:$K${ultima_linha},"No Prazo")/COUNTIFS(Base_Chamados!$C$2:$C${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido"),0)',
            f'=IFERROR(AVERAGEIFS(Base_Chamados!$J$2:$J${ultima_linha},Base_Chamados!$C$2:$C${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido"),0)',
        ]
        fmts = [None, "#,##0", "#,##0", "#,##0", "0.0%", '0.0" h"']
        for offset, (val, fmt) in enumerate(zip(vals, fmts)):
            c = 2 + offset
            cell = ws_dash.cell(row=r, column=c, value=val)
            _aplicar_estilo_celula(
                cell,
                font=font_td_bold if offset == 0 else font_td,
                fill=row_fill,
                alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
                border=borda_padrao,
                number_format=fmt,
            )

    # Linha Total Tabela 1 (linha 17)
    totais_t1 = [
        "Total / Média",
        "=SUM(C11:C16)",
        "=SUM(D11:D16)",
        "=SUM(E11:E16)",
        "=IFERROR(E17/D17,0)",
        f'=IFERROR(AVERAGEIF(Base_Chamados!$H$2:$H${ultima_linha},"Resolvido",Base_Chamados!$J$2:$J${ultima_linha}),0)',
    ]
    fmts_t1 = [None, "#,##0", "#,##0", "#,##0", "0.0%", '0.0" h"']
    for offset, (val, fmt) in enumerate(zip(totais_t1, fmts_t1)):
        c = 2 + offset
        cell = ws_dash.cell(row=17, column=c, value=val)
        _aplicar_estilo_celula(
            cell,
            font=font_td_bold,
            fill=fill_total,
            alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
            border=borda_total,
            number_format=fmt,
        )

    # Tabela 2: Evolucao Mensal (I10:N17)
    headers_t2 = ["Ref.", "Mês", "Abertos", "Resolvidos", "Fora do SLA", "% SLA"]
    for offset, h_text in enumerate(headers_t2):
        c = 9 + offset
        cell = ws_dash.cell(row=10, column=c, value=h_text)
        _aplicar_estilo_celula(
            cell,
            font=font_th,
            fill=fill_sub,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=borda_padrao,
        )

    for idx, (mes_ref, mes_label, *_rest) in enumerate(MESES):
        r = 11 + idx
        row_fill = fill_branco if idx % 2 == 0 else fill_zebra
        vals = [
            mes_ref,
            mes_label,
            f"=COUNTIF(Base_Chamados!$B$2:$B${ultima_linha},I{r})",
            f'=COUNTIFS(Base_Chamados!$B$2:$B${ultima_linha},I{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido")',
            f'=COUNTIFS(Base_Chamados!$B$2:$B${ultima_linha},I{r},Base_Chamados!$K$2:$K${ultima_linha},"Fora do Prazo")',
            f'=IFERROR(COUNTIFS(Base_Chamados!$B$2:$B${ultima_linha},I{r},Base_Chamados!$K$2:$K${ultima_linha},"No Prazo")/L{r},0)',
        ]
        fmts = [None, None, "#,##0", "#,##0", "#,##0", "0.0%"]
        for offset, (val, fmt) in enumerate(zip(vals, fmts)):
            c = 9 + offset
            cell = ws_dash.cell(row=r, column=c, value=val)
            _aplicar_estilo_celula(
                cell,
                font=font_td_bold if offset == 1 else font_td,
                fill=row_fill,
                alignment=Alignment(horizontal="center", vertical="center"),
                border=borda_padrao,
                number_format=fmt,
            )

    totais_t2 = [
        "Total",
        "6 meses",
        "=SUM(K11:K16)",
        "=SUM(L11:L16)",
        "=SUM(M11:M16)",
        f'=IFERROR(COUNTIF(Base_Chamados!$K$2:$K${ultima_linha},"No Prazo")/L17,0)',
    ]
    fmts_t2 = [None, None, "#,##0", "#,##0", "#,##0", "0.0%"]
    for offset, (val, fmt) in enumerate(zip(totais_t2, fmts_t2)):
        c = 9 + offset
        cell = ws_dash.cell(row=17, column=c, value=val)
        _aplicar_estilo_celula(
            cell,
            font=font_td_bold,
            fill=fill_total,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=borda_total,
            number_format=fmt,
        )

    # Grafico Nativo 1: Chamados por Categoria (ancorado em B19)
    chart_cat = BarChart()
    chart_cat.type = "col"
    chart_cat.style = 10
    chart_cat.grouping = "clustered"
    chart_cat.title = "Chamados por Categoria"
    chart_cat.y_axis.title = "Quantidade"
    chart_cat.x_axis.title = None
    chart_cat.legend.position = "b"
    data_cat = Reference(ws_dash, min_col=3, max_col=4, min_row=10, max_row=16)
    cats_cat = Reference(ws_dash, min_col=2, min_row=11, max_row=16)
    chart_cat.add_data(data_cat, titles_from_data=True)
    chart_cat.set_categories(cats_cat)
    chart_cat.series[0].graphicalProperties.solidFill = "2563EB"
    chart_cat.series[1].graphicalProperties.solidFill = "10B981"
    chart_cat.width = 14.8
    chart_cat.height = 8.8
    ws_dash.add_chart(chart_cat, "B19")

    # Grafico Nativo 2: Abertos vs. Resolvidos por Mes (ancorado em I19)
    chart_mes = BarChart()
    chart_mes.type = "col"
    chart_mes.style = 10
    chart_mes.grouping = "clustered"
    chart_mes.title = "Abertos vs. Resolvidos por Mês"
    chart_mes.y_axis.title = "Chamados"
    chart_mes.x_axis.title = None
    chart_mes.legend.position = "b"
    data_mes = Reference(ws_dash, min_col=11, max_col=12, min_row=10, max_row=16)
    cats_mes = Reference(ws_dash, min_col=10, min_row=11, max_row=16)
    chart_mes.add_data(data_mes, titles_from_data=True)
    chart_mes.set_categories(cats_mes)
    chart_mes.series[0].graphicalProperties.solidFill = "2563EB"
    chart_mes.series[1].graphicalProperties.solidFill = "10B981"
    chart_mes.width = 14.8
    chart_mes.height = 8.8
    ws_dash.add_chart(chart_mes, "I19")

    # =========================================================================
    # ABA 2: Base_Chamados
    # =========================================================================
    ws_base = wb.create_sheet(title="Base_Chamados")
    ws_base.sheet_properties.tabColor = "2563EB"
    ws_base.freeze_panes = "A2"

    colunas_base = [
        "ID_Chamado",
        "Mes_Ref",
        "Categoria",
        "Prioridade",
        "Tecnico",
        "Data_Abertura",
        "Data_Fechamento",
        "Status",
        "Meta_SLA_Horas",
        "Tempo_Resolucao_Horas",
        "Status_SLA",
    ]
    ws_base.row_dimensions[1].height = 26
    for idx, col_nome in enumerate(colunas_base, start=1):
        cell = ws_base.cell(row=1, column=idx, value=col_nome)
        _aplicar_estilo_celula(
            cell,
            font=font_th,
            fill=fill_navy,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=borda_padrao,
        )

    for idx, ch in enumerate(chamados, start=2):
        ws_base.row_dimensions[idx].height = 20
        row_fill = fill_branco if idx % 2 == 0 else fill_zebra

        valores = [
            ch["ID_Chamado"],
            ch["Mes_Ref"],
            ch["Categoria"],
            ch["Prioridade"],
            ch["Tecnico"],
            ch["Data_Abertura"],
            ch["Data_Fechamento"],
            ch["Status"],
            f"=INDEX(Parametros_SLA!$B$2:$B$5,MATCH(D{idx},Parametros_SLA!$A$2:$A$5,0))",
            f'=IF(H{idx}="Resolvido",ROUND((G{idx}-F{idx})*24,1),"")',
            f'=IF(H{idx}<>"Resolvido","Em Andamento",IF(J{idx}<=I{idx},"No Prazo","Fora do Prazo"))',
        ]
        formatos = [
            None,
            None,
            None,
            None,
            None,
            "dd/mm/yyyy hh:mm",
            "dd/mm/yyyy hh:mm",
            None,
            "0.0",
            "0.0",
            None,
        ]
        alinhamentos = [
            "center",
            "center",
            "left",
            "center",
            "left",
            "center",
            "center",
            "center",
            "center",
            "center",
            "center",
        ]
        for col_i, (val, fmt, align_h) in enumerate(zip(valores, formatos, alinhamentos), start=1):
            cell = ws_base.cell(row=idx, column=col_i, value=val)
            _aplicar_estilo_celula(
                cell,
                font=font_td,
                fill=row_fill,
                alignment=Alignment(horizontal=align_h, vertical="center"),
                border=borda_padrao,
                number_format=fmt,
            )

    ws_base.auto_filter.ref = f"A1:K{ultima_linha}"

    # Formatacao condicional em Status_SLA (K2:K121)
    ws_base.conditional_formatting.add(
        f"K2:K{ultima_linha}",
        CellIsRule(
            operator="equal",
            formula=['"No Prazo"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="DCFCE7"),
            font=Font(name="Calibri", size=10, bold=True, color="166534"),
        ),
    )
    ws_base.conditional_formatting.add(
        f"K2:K{ultima_linha}",
        CellIsRule(
            operator="equal",
            formula=['"Fora do Prazo"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FEE2E2"),
            font=Font(name="Calibri", size=10, bold=True, color="991B1B"),
        ),
    )
    ws_base.conditional_formatting.add(
        f"K2:K{ultima_linha}",
        CellIsRule(
            operator="equal",
            formula=['"Em Andamento"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FEF3C7"),
            font=Font(name="Calibri", size=10, bold=True, color="92400E"),
        ),
    )

    # Formatacao condicional em Prioridade (D2:D121)
    ws_base.conditional_formatting.add(
        f"D2:D{ultima_linha}",
        CellIsRule(
            operator="equal",
            formula=['"Crítica"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FEE2E2"),
            font=Font(name="Calibri", size=10, bold=True, color="991B1B"),
        ),
    )
    ws_base.conditional_formatting.add(
        f"D2:D{ultima_linha}",
        CellIsRule(
            operator="equal",
            formula=['"Alta"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FEF3C7"),
            font=Font(name="Calibri", size=10, bold=True, color="92400E"),
        ),
    )

    larguras_base = {
        "A": 17,
        "B": 13,
        "C": 18,
        "D": 15,
        "E": 21,
        "F": 21,
        "G": 21,
        "H": 17,
        "I": 18,
        "J": 24,
        "K": 18,
    }
    for col_letra, largura in larguras_base.items():
        ws_base.column_dimensions[col_letra].width = largura

    # =========================================================================
    # ABA 3: Resumo_Tecnicos
    # =========================================================================
    ws_tec = wb.create_sheet(title="Resumo_Tecnicos")
    ws_tec.views.sheetView[0].showGridLines = False
    ws_tec.sheet_properties.tabColor = "0284C7"

    for r in range(1, 32):
        for c in range(1, 11):
            ws_tec.cell(row=r, column=c).fill = fill_fundo

    larguras_tec = {
        "A": 3,
        "B": 22,
        "C": 15,
        "D": 14,
        "E": 13,
        "F": 13,
        "G": 15,
        "H": 13,
        "I": 14,
        "J": 3,
    }
    for col_letra, largura in larguras_tec.items():
        ws_tec.column_dimensions[col_letra].width = largura

    ws_tec.row_dimensions[1].height = 10
    ws_tec.row_dimensions[2].height = 28
    ws_tec.row_dimensions[3].height = 20
    ws_tec.row_dimensions[4].height = 12
    ws_tec.row_dimensions[5].height = 24
    for r in range(6, 12):
        ws_tec.row_dimensions[r].height = 22
    ws_tec.row_dimensions[12].height = 14

    ws_tec.merge_cells("B2:I2")
    ws_tec.merge_cells("B3:I3")
    for r in (2, 3):
        for c in range(2, 10):
            ws_tec.cell(row=r, column=c).fill = fill_navy

    _aplicar_estilo_celula(
        ws_tec["B2"],
        font=font_banner_titulo,
        fill=fill_navy,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )
    ws_tec["B2"].value = "Desempenho Individual por Técnico"

    _aplicar_estilo_celula(
        ws_tec["B3"],
        font=font_banner_sub,
        fill=fill_navy,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )
    ws_tec["B3"].value = "Produtividade, cumprimento de SLA e tempo médio de resolução (MTTR)"

    headers_tec = [
        "Técnico",
        "Total Chamados",
        "Resolvidos",
        "Backlog",
        "No Prazo",
        "Fora do Prazo",
        "% SLA",
        "MTTR (h)",
    ]
    for offset, h_text in enumerate(headers_tec):
        c = 2 + offset
        cell = ws_tec.cell(row=5, column=c, value=h_text)
        _aplicar_estilo_celula(
            cell,
            font=font_th,
            fill=fill_sub,
            alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
            border=borda_padrao,
        )

    for idx, tecnico in enumerate(TECNICOS):
        r = 6 + idx
        row_fill = fill_branco if idx % 2 == 0 else fill_zebra
        vals = [
            tecnico,
            f"=COUNTIF(Base_Chamados!$E$2:$E${ultima_linha},B{r})",
            f'=COUNTIFS(Base_Chamados!$E$2:$E${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido")',
            f'=COUNTIFS(Base_Chamados!$E$2:$E${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"<>Resolvido")',
            f'=COUNTIFS(Base_Chamados!$E$2:$E${ultima_linha},B{r},Base_Chamados!$K$2:$K${ultima_linha},"No Prazo")',
            f'=COUNTIFS(Base_Chamados!$E$2:$E${ultima_linha},B{r},Base_Chamados!$K$2:$K${ultima_linha},"Fora do Prazo")',
            f"=IFERROR(F{r}/D{r},0)",
            f'=IFERROR(AVERAGEIFS(Base_Chamados!$J$2:$J${ultima_linha},Base_Chamados!$E$2:$E${ultima_linha},B{r},Base_Chamados!$H$2:$H${ultima_linha},"Resolvido"),0)',
        ]
        fmts = [None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.0%", '0.0" h"']
        for offset, (val, fmt) in enumerate(zip(vals, fmts)):
            c = 2 + offset
            cell = ws_tec.cell(row=r, column=c, value=val)
            _aplicar_estilo_celula(
                cell,
                font=font_td_bold if offset == 0 else font_td,
                fill=row_fill,
                alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
                border=borda_padrao,
                number_format=fmt,
            )

    totais_tec = [
        "Total / Média Geral",
        "=SUM(C6:C10)",
        "=SUM(D6:D10)",
        "=SUM(E6:E10)",
        "=SUM(F6:F10)",
        "=SUM(G6:G10)",
        "=IFERROR(F11/D11,0)",
        f'=IFERROR(AVERAGEIF(Base_Chamados!$H$2:$H${ultima_linha},"Resolvido",Base_Chamados!$J$2:$J${ultima_linha}),0)',
    ]
    fmts_tec = [None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.0%", '0.0" h"']
    for offset, (val, fmt) in enumerate(zip(totais_tec, fmts_tec)):
        c = 2 + offset
        cell = ws_tec.cell(row=11, column=c, value=val)
        _aplicar_estilo_celula(
            cell,
            font=font_td_bold,
            fill=fill_total,
            alignment=Alignment(horizontal="left" if offset == 0 else "center", vertical="center"),
            border=borda_total,
            number_format=fmt,
        )

    # Formatacao condicional em % SLA (H6:H10)
    ws_tec.conditional_formatting.add(
        "H6:H10",
        CellIsRule(
            operator="greaterThanOrEqual",
            formula=["0.85"],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="DCFCE7"),
            font=Font(name="Calibri", size=10, bold=True, color="166534"),
        ),
    )
    ws_tec.conditional_formatting.add(
        "H6:H10",
        CellIsRule(
            operator="lessThan",
            formula=["0.85"],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FEF3C7"),
            font=Font(name="Calibri", size=10, bold=True, color="92400E"),
        ),
    )

    # Grafico Nativo 3: Taxa de Cumprimento de SLA por Tecnico (ancorado em B13)
    chart_tec = BarChart()
    chart_tec.type = "bar"
    chart_tec.style = 10
    chart_tec.title = "Cumprimento de SLA (%) por Técnico"
    chart_tec.y_axis.title = None
    chart_tec.x_axis.title = "% SLA Cumprido"
    chart_tec.x_axis.scaling.min = 0.0
    chart_tec.x_axis.scaling.max = 1.0
    chart_tec.x_axis.number_format = "0%"
    chart_tec.legend = None
    data_tec = Reference(ws_tec, min_col=8, max_col=8, min_row=5, max_row=10)
    cats_tec = Reference(ws_tec, min_col=2, min_row=6, max_row=10)
    chart_tec.add_data(data_tec, titles_from_data=True)
    chart_tec.set_categories(cats_tec)
    chart_tec.series[0].graphicalProperties.solidFill = "0284C7"
    chart_tec.width = 21.5
    chart_tec.height = 9.2
    ws_tec.add_chart(chart_tec, "B13")

    # =========================================================================
    # ABA 4: Parametros_SLA
    # =========================================================================
    ws_param = wb.create_sheet(title="Parametros_SLA")
    ws_param.sheet_properties.tabColor = "10B981"

    headers_param = ["Prioridade", "Meta_SLA_Horas", "Nivel_Escalonamento", "Descricao_Politica"]
    ws_param.row_dimensions[1].height = 25
    for idx, h_text in enumerate(headers_param, start=1):
        cell = ws_param.cell(row=1, column=idx, value=h_text)
        _aplicar_estilo_celula(
            cell,
            font=font_th,
            fill=fill_navy,
            alignment=Alignment(horizontal="center" if idx <= 2 else "left", vertical="center"),
            border=borda_padrao,
        )

    for idx, (prio, horas, nivel, desc) in enumerate(PARAMETROS_SLA, start=2):
        ws_param.row_dimensions[idx].height = 22
        row_fill = fill_branco if idx % 2 == 0 else fill_zebra
        vals = [prio, horas, nivel, desc]
        fmts = [None, "0.0", None, None]
        aligns = ["center", "center", "left", "left"]
        for c_i, (val, fmt, al_h) in enumerate(zip(vals, fmts, aligns), start=1):
            cell = ws_param.cell(row=idx, column=c_i, value=val)
            _aplicar_estilo_celula(
                cell,
                font=font_td_bold if c_i <= 2 else font_td,
                fill=row_fill,
                alignment=Alignment(horizontal=al_h, vertical="center"),
                border=borda_padrao,
                number_format=fmt,
            )

    # Notas de politica de SLA (linhas 7 a 12)
    ws_param.merge_cells("A7:D7")
    _aplicar_estilo_celula(
        ws_param["A7"],
        font=font_secao,
        fill=fill_total,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
        border=borda_padrao,
    )
    ws_param["A7"].value = "Diretrizes da Política de SLA e Recálculo Automático"
    ws_param.row_dimensions[7].height = 24

    notas = [
        "1. Qualquer alteração nos valores da coluna Meta_SLA_Horas (B2:B5) recalcula automaticamente Base_Chamados, Resumo_Tecnicos e Dashboard.",
        "2. O tempo de resolução (MTTR) é calculado em horas corridas entre Data_Abertura e Data_Fechamento para chamados com status Resolvido.",
        "3. Um chamado é classificado como 'No Prazo' quando Tempo_Resolucao_Horas <= Meta_SLA_Horas; caso contrário, recebe 'Fora do Prazo'.",
        "4. Chamados com status 'Aberto' ou 'Em Andamento' compõem o backlog ativo e são sinalizados como 'Em Andamento' na coluna Status_SLA.",
        "5. Meta gerencial recomendada para cumprimento global de SLA: >= 85,0% no fechamento mensal.",
    ]
    for offset, texto in enumerate(notas, start=8):
        ws_param.merge_cells(f"A{offset}:D{offset}")
        ws_param.row_dimensions[offset].height = 20
        cell = ws_param[f"A{offset}"]
        cell.value = texto
        _aplicar_estilo_celula(
            cell,
            font=font_td,
            fill=fill_branco,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
            border=borda_padrao,
        )

    larguras_param = {"A": 18, "B": 18, "C": 28, "D": 68}
    for col_letra, largura in larguras_param.items():
        ws_param.column_dimensions[col_letra].width = largura

    wb.save(caminho)


def gerar_preview_dashboard(chamados: list[dict[str, Any]], caminho: Path) -> None:
    """Renderiza painel executivo dark-slate 1600x920 (150 DPI) via matplotlib."""
    caminho.parent.mkdir(parents=True, exist_ok=True)

    # Calcula metricas exatas a partir dos 120 chamados
    total = len(chamados)
    resolvidos_lista = [c for c in chamados if c["Status"] == "Resolvido"]
    resolvidos = len(resolvidos_lista)
    no_prazo = sum(1 for c in resolvidos_lista if c["Status_SLA"] == "No Prazo")
    pct_sla = (no_prazo / resolvidos * 100.0) if resolvidos else 0.0
    mttr = (
        sum(c["Tempo_Resolucao_Horas"] for c in resolvidos_lista if c["Tempo_Resolucao_Horas"] is not None)
        / resolvidos
        if resolvidos
        else 0.0
    )
    criticos_alta = sum(1 for c in chamados if c["Prioridade"] in ("Crítica", "Alta"))
    backlog = total - resolvidos

    # Agregacoes para graficos
    vol_cat: dict[str, int] = defaultdict(int)
    for c in chamados:
        vol_cat[c["Categoria"]] += 1
    cats_ord = sorted(vol_cat.items(), key=lambda x: x[1])

    mes_labels_curtos = [m[1].replace("/2026", "/26") for m in MESES]
    mes_abertos = [sum(1 for c in chamados if c["Mes_Ref"] == m[0]) for m in MESES]
    mes_resolvidos = [
        sum(1 for c in chamados if c["Mes_Ref"] == m[0] and c["Status"] == "Resolvido") for m in MESES
    ]

    sla_tec_lista = []
    for tec in TECNICOS:
        res_t = [c for c in resolvidos_lista if c["Tecnico"] == tec]
        ok_t = sum(1 for c in res_t if c["Status_SLA"] == "No Prazo")
        taxa = (ok_t / len(res_t) * 100.0) if res_t else 0.0
        sla_tec_lista.append((tec, taxa))
    sla_tec_ord = sorted(sla_tec_lista, key=lambda x: x[1])

    # Configuracao visual (1600x920 a 150 DPI)
    bg_canvas = "#111318"
    bg_card = "#181C24"
    cor_borda = "#262C38"
    cor_texto = "#F1F5F9"
    cor_muted = "#94A3B8"
    cor_grid = "#232A36"
    cor_azul = "#3B82F6"
    cor_verde = "#10B981"
    cor_ciano = "#06B6D4"
    cor_roxo = "#8B5CF6"
    cor_vermelho = "#EF4444"
    cor_ambar = "#F59E0B"

    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Segoe UI", "Arial"]

    fig = plt.figure(figsize=(1600 / 150, 920 / 150), dpi=150, facecolor=bg_canvas)

    # Eixo de fundo para header e cards KPI (coordenadas normalizadas 0..1)
    ax_bg = fig.add_axes([0, 0, 1, 1], facecolor=bg_canvas)
    ax_bg.set_xlim(0, 1)
    ax_bg.set_ylim(0, 1)
    ax_bg.axis("off")

    # Header
    ax_bg.text(
        0.028,
        0.935,
        "Painel de Gestão de Chamados de TI e SLA",
        color=cor_texto,
        fontsize=17,
        fontweight="bold",
        va="center",
    )
    ax_bg.text(
        0.028,
        0.892,
        "Monitoramento operacional  |  Jul/2026 a Dez/2026  |  Base: 120 chamados  |  Excel, Google Sheets, Power BI e Qlik",
        color=cor_muted,
        fontsize=8.8,
        va="center",
    )
    ax_bg.plot([0.028, 0.972], [0.865, 0.865], color=cor_borda, linewidth=1.0)

    # 6 KPI Cards
    kpi_cards = [
        ("TOTAL DE CHAMADOS", f"{total}", "Base 6 meses", cor_azul),
        ("CHAMADOS RESOLVIDOS", f"{resolvidos}", f"{resolvidos / total * 100:.1f}% do volume", cor_verde),
        ("CUMPRIMENTO DE SLA", f"{pct_sla:.1f}%", "Meta geral >= 85%", cor_ciano),
        ("TEMPO MÉDIO (MTTR)", f"{mttr:.1f} h", "Chamados resolvidos", cor_roxo),
        ("CRÍTICOS / ALTA", f"{criticos_alta}", f"{criticos_alta / total * 100:.1f}% do total", cor_vermelho),
        ("BACKLOG EM ABERTO", f"{backlog}", "Em andamento + Aberto", cor_ambar),
    ]

    margem_x = 0.028
    gap_x = 0.012
    largura_total = 1.0 - 2 * margem_x
    largura_card = (largura_total - 5 * gap_x) / 6.0
    y_card = 0.695
    h_card = 0.145

    for idx, (label, valor, sub, cor_top) in enumerate(kpi_cards):
        x0 = margem_x + idx * (largura_card + gap_x)
        rect = patches.FancyBboxPatch(
            (x0, y_card),
            largura_card,
            h_card,
            boxstyle="round,pad=0.002,rounding_size=0.008",
            facecolor=bg_card,
            edgecolor=cor_borda,
            linewidth=1.0,
        )
        ax_bg.add_patch(rect)
        # Barra de acento superior
        ax_bg.plot(
            [x0 + 0.004, x0 + largura_card - 0.004],
            [y_card + h_card - 0.002, y_card + h_card - 0.002],
            color=cor_top,
            linewidth=2.6,
            solid_capstyle="round",
        )
        cx = x0 + largura_card / 2.0
        ax_bg.text(cx, y_card + 0.112, label, color=cor_muted, fontsize=7.0, fontweight="bold", ha="center", va="center")
        ax_bg.text(cx, y_card + 0.064, valor, color=cor_texto, fontsize=17.5, fontweight="bold", ha="center", va="center")
        ax_bg.text(cx, y_card + 0.023, sub, color=cor_muted, fontsize=7.2, ha="center", va="center")

    # Paineis de fundo para os 3 graficos
    chart_panels = [
        (0.028, 0.065, 0.298, 0.595, "Chamados por Categoria", "Volume total por fila de atendimento"),
        (0.342, 0.065, 0.320, 0.595, "Evolução Mensal", "Abertos vs. Resolvidos (Jul/26 a Dez/26)"),
        (0.678, 0.065, 0.294, 0.595, "Taxa de SLA por Técnico", "Percentual resolvido no prazo (meta 85%)"),
    ]
    for px, py, pw, ph, titulo, subtitulo in chart_panels:
        panel = patches.FancyBboxPatch(
            (px, py),
            pw,
            ph,
            boxstyle="round,pad=0.002,rounding_size=0.010",
            facecolor=bg_card,
            edgecolor=cor_borda,
            linewidth=1.0,
        )
        ax_bg.add_patch(panel)
        ax_bg.text(px + 0.016, py + ph - 0.036, titulo, color=cor_texto, fontsize=10.5, fontweight="bold", va="center")
        ax_bg.text(px + 0.016, py + ph - 0.070, subtitulo, color=cor_muted, fontsize=7.6, va="center")

    # Helper para estilizar eixos
    def estilizar_eixo(ax: Any, grid_axis: str = "x") -> None:
        ax.set_facecolor(bg_card)
        for spine in ("top", "right"):
            ax.spines[spine].set_visible(False)
        for spine in ("left", "bottom"):
            ax.spines[spine].set_color(cor_borda)
            ax.spines[spine].set_linewidth(0.8)
        ax.tick_params(colors=cor_muted, labelsize=8.0, length=0)
        ax.grid(axis=grid_axis, color=cor_grid, linestyle="-", linewidth=0.7, zorder=0)
        ax.set_axisbelow(True)

    # Grafico 1: Chamados por Categoria
    ax1 = fig.add_axes([0.118, 0.125, 0.192, 0.435])
    estilizar_eixo(ax1, grid_axis="x")
    nomes_cat = [x[0] for x in cats_ord]
    vals_cat = [x[1] for x in cats_ord]
    bars1 = ax1.barh(nomes_cat, vals_cat, color=cor_azul, height=0.56, zorder=3)
    ax1.set_xlim(0, max(vals_cat) * 1.24)
    ax1.spines["bottom"].set_visible(False)
    ax1.xaxis.set_visible(False)
    ax1.tick_params(axis="y", colors=cor_texto, labelsize=8.2, pad=6)
    for bar, v in zip(bars1, vals_cat):
        ax1.text(
            v + 0.7,
            bar.get_y() + bar.get_height() / 2.0,
            f"{v}",
            color=cor_texto,
            fontsize=8.3,
            fontweight="bold",
            va="center",
        )

    # Grafico 2: Evolucao Mensal (Abertos vs. Resolvidos)
    ax2 = fig.add_axes([0.382, 0.135, 0.264, 0.375])
    estilizar_eixo(ax2, grid_axis="y")
    x_pos = list(range(len(mes_labels_curtos)))
    w = 0.36
    b_ab = ax2.bar([x - w / 2 for x in x_pos], mes_abertos, width=w, label="Abertos", color=cor_azul, zorder=3)
    b_res = ax2.bar([x + w / 2 for x in x_pos], mes_resolvidos, width=w, label="Resolvidos", color=cor_verde, zorder=3)
    ax2.set_xticks(x_pos)
    ax2.set_xticklabels(mes_labels_curtos, color=cor_texto, fontsize=8.0)
    ax2.set_ylim(0, max(mes_abertos) + 6)
    ax2.legend(
        loc="upper left",
        bbox_to_anchor=(-0.03, 1.15),
        ncol=2,
        frameon=False,
        fontsize=7.8,
        labelcolor=cor_muted,
    )
    for bar in b_ab:
        h = int(bar.get_height())
        ax2.text(bar.get_x() + bar.get_width() / 2.0, h + 0.5, f"{h}", color=cor_muted, fontsize=7.2, ha="center")
    for bar in b_res:
        h = int(bar.get_height())
        ax2.text(bar.get_x() + bar.get_width() / 2.0, h + 0.5, f"{h}", color=cor_texto, fontsize=7.2, ha="center")

    # Grafico 3: Taxa de SLA por Tecnico
    ax3 = fig.add_axes([0.774, 0.135, 0.180, 0.405])
    estilizar_eixo(ax3, grid_axis="x")
    nomes_tec = [x[0] for x in sla_tec_ord]
    vals_tec = [x[1] for x in sla_tec_ord]
    cores_tec = [cor_verde if v >= 85.0 else cor_ambar for v in vals_tec]
    bars3 = ax3.barh(nomes_tec, vals_tec, color=cores_tec, height=0.52, zorder=3)
    ax3.axvline(85.0, color=cor_muted, linestyle="--", linewidth=1.0, zorder=4)
    ax3.text(83.0, -0.66, "Meta 85%", color=cor_muted, fontsize=7.2, ha="right", va="top")
    ax3.set_xlim(0, 128)
    ax3.set_ylim(-0.55, len(nomes_tec) - 0.45)
    ax3.spines["bottom"].set_visible(False)
    ax3.xaxis.set_visible(False)
    ax3.tick_params(axis="y", colors=cor_texto, labelsize=8.0, pad=6)
    for bar, v in zip(bars3, vals_tec):
        ax3.text(
            v + 2.5,
            bar.get_y() + bar.get_height() / 2.0,
            f"{v:.1f}%",
            color=cor_texto,
            fontsize=8.0,
            fontweight="bold",
            va="center",
            zorder=5,
            bbox=dict(facecolor=bg_card, edgecolor="none", pad=0.8),
        )

    # Rodape discreto
    ax_bg.text(
        0.028,
        0.025,
        "Fonte: Base sintética determinística (seed=42)  |  Dados reproduzidos de planilha/gestao_chamados_ti_sla.xlsx",
        color=cor_muted,
        fontsize=7.3,
        va="center",
    )

    fig.savefig(caminho, dpi=150, facecolor=bg_canvas)
    plt.close(fig)


def main() -> None:
    chamados = gerar_chamados(SEED)
    gerar_planilha_excel(chamados, PLANILHA_PATH)
    exportar_csv(chamados, CSV_PATH)
    gerar_preview_dashboard(chamados, PREVIEW_PATH)

    resolvidos = [c for c in chamados if c["Status"] == "Resolvido"]
    no_prazo = sum(1 for c in resolvidos if c["Status_SLA"] == "No Prazo")
    mttr = sum(c["Tempo_Resolucao_Horas"] for c in resolvidos if c["Tempo_Resolucao_Horas"] is not None) / len(resolvidos)
    crit_alta = sum(1 for c in chamados if c["Prioridade"] in ("Crítica", "Alta"))
    backlog = len(chamados) - len(resolvidos)

    print("Arquivos gerados com sucesso:")
    print(f"- Planilha: {PLANILHA_PATH}")
    print(f"- CSV BI  : {CSV_PATH}")
    print(f"- Preview : {PREVIEW_PATH}")
    print("Resumo dos indicadores:")
    print(f"  Total={len(chamados)} | Resolvidos={len(resolvidos)} | SLA={no_prazo/len(resolvidos)*100:.1f}% | MTTR={mttr:.1f}h | Crit/Alta={crit_alta} | Backlog={backlog}")


if __name__ == "__main__":
    main()
