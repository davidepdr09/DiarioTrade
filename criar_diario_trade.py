import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def criar_diario_trade():
    wb = openpyxl.Workbook()

    # ==========================================
    # ABA 1: REGISTRO DE OPERAÇÕES
    # ==========================================
    ws_trades = wb.active
    ws_trades.title = "Operações"

    colunas = [
        "Data",
        "Ativo",
        "Direção",
        "Setup / Estratégia",
        "Preço Entrada",
        "Stop Loss",
        "Take Profit",
        "Preço Saída",
        "Lote / Contratos",
        "Taxas (R$)",
        "Resultado Líquido (R$)",
        "Risco:Retorno",
        "Status",
        "Emoção / Notas",
    ]

    ws_trades.append(colunas)

    # Estilização do Cabeçalho
    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for col_num in range(1, len(colunas) + 1):
        cell = ws_trades.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = thin_border

    ws_trades.row_dimensions[1].height = 30

    # Exemplo de preenchimento na linha 2 (para referência)
    exemplo = [
        "02/12/2026",
        "WINFUT",
        "Compra",
        "Pullback MME20",
        130500,
        130350,
        130800,
        130800,
        2,
        1.50,
        '=IF(E2="","",((H2-E2)*IF(C2="Compra",1,-1)*I2*0.20)-J2)',  # Fórmula ajustada para Mini Índice (R$ 0,20/pt)
        '=IFERROR(ABS((H2-E2)/(E2-F2)), 0)',
        '=IF(K2="","",IF(K2>0,"Gain",IF(K2<0,"Loss","Zero a Zero")))',
        "Segui o plano perfeitamente",
    ]
    ws_trades.append(exemplo)

    # Pré-configurando fórmulas e formatação para as próximas 200 linhas
    for row in range(2, 202):
        # Fórmulas automáticas (Nota: Ajuste o multiplicador 0.20 caso opere ações ou dólar)
        ws_trades[f"K{row}"] = (
            f'=IF(H{row}="","",((H{row}-E{row})*IF(C{row}="Compra",1,-1)*I{row}) - J{row})'
        )
        ws_trades[f"L{row}"] = (
            f'=IFERROR(ABS((H{row}-E{row})/(E{row}-F{row})), 0)'
        )
        ws_trades[f"M{row}"] = (
            f'=IF(K{row}="","",IF(K{row}>0,"Gain",IF(K{row}<0,"Loss","Zero a Zero")))'
        )

        # Formatação numérica e bordas
        ws_trades[f"A{row}"].number_format = "dd/mm/yyyy"
        for col in ["E", "F", "G", "H"]:
            ws_trades[f"{col}{row}"].number_format = "#,##0.00"
        ws_trades[f"J{row}"].number_format = "R$ #,##0.00"
        ws_trades[f"K{row}"].number_format = "R$ #,##0.00"
        ws_trades[f"L{row}"].number_format = '0.00"x"'

        for col_num in range(1, len(colunas) + 1):
            c = ws_trades.cell(row=row, column=col_num)
            c.border = thin_border
            if col_num != 14:  # Não centralizar as notas
                c.alignment = Alignment(horizontal="center")

    # Mantendo a fórmula específica do Mini Índice apenas na linha 2 de exemplo
    ws_trades["K2"] = (
        '=IF(H2="","",((H2-E2)*IF(C2="Compra",1,-1)*I2*0.20)-J2)'
    )

    # Formatação Condicional (Verde para Gain, Vermelho para Loss)
    green_fill = PatternFill(
        start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
    )
    green_font = Font(color="006100", bold=True)
    red_fill = PatternFill(
        start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
    )
    red_font = Font(color="9C0006", bold=True)

    ws_trades.conditional_formatting.add(
        "K2:K201",
        CellIsRule(
            operator="greaterThan",
            formula=["0"],
            fill=green_fill,
            font=green_font,
        ),
    )
    ws_trades.conditional_formatting.add(
        "K2:K201",
        CellIsRule(
            operator="lessThan", formula=["0"], fill=red_fill, font=red_font
        ),
    )
    ws_trades.conditional_formatting.add(
        "M2:M201",
        CellIsRule(
            operator="equal",
            formula=['"Gain"'],
            fill=green_fill,
            font=green_font,
        ),
    )
    ws_trades.conditional_formatting.add(
        "M2:M201",
        CellIsRule(
            operator="equal", formula=['"Loss"'], fill=red_fill, font=red_font
        ),
    )

    # ==========================================
    # ABA 2: DASHBOARD / RESUMO
    # ==========================================
    ws_dash = wb.create_sheet(title="Dashboard")

    ws_dash["B2"] = "RESUMO DE PERFORMANCE"
    ws_dash["B2"].font = Font(size=14, bold=True, color="1F4E78")

    metricas = [
        ("Resultado Total Líquido", "=SUM(Operações!K2:K201)", "R$ #,##0.00"),
        ("Total de Operações", "=COUNTA(Operações!H2:H201)", "0"),
        ("Operações Vencedoras (Gain)", '=COUNTIF(Operações!M2:M201, "Gain")', "0"),
        ("Operações Perdedoras (Loss)", '=COUNTIF(Operações!M2:M201, "Loss")', "0"),
        ("Taxa de Acerto (Win Rate)", "=IFERROR(C6/C5, 0)", "0.0%"),
        (
            "Média de Ganho (R$)",
            '=IFERROR(AVERAGEIF(Operações!K2:K201, ">0"), 0)',
            "R$ #,##0.00",
        ),
        (
            "Média de Perda (R$)",
            '=IFERROR(AVERAGEIF(Operações!K2:K201, "<0"), 0)',
            "R$ #,##0.00",
        ),
        (
            "Payoff (Média Ganho / Perda)",
            "=IFERROR(ABS(C9/C10), 0)",
            '0.00"x"',
        ),
    ]

    for idx, (nome, formula, formato) in enumerate(metricas, start=4):
        cell_nome = ws_dash[f"B{idx}"]
        cell_val = ws_dash[f"C{idx}"]

        cell_nome.value = nome
        cell_nome.font = Font(bold=True)
        cell_nome.fill = PatternFill(
            start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"
        )
        cell_nome.border = thin_border

        cell_val.value = formula
        cell_val.number_format = formato
        cell_val.alignment = Alignment(horizontal="right")
        cell_val.border = thin_border

    # Ajuste automático da largura das colunas nas duas abas
    for ws in [ws_trades, ws_dash]:
        ws.views.sheetView[0].showGridLines = True
        for col in ws.columns:
            max_length = 0
            column = get_column_letter(col[0].column)
            for cell in col:
                try:
                    if cell.value and not str(cell.value).startswith("="):
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            ws.column_dimensions[column].width = max(max_length + 5, 16)

    # Congelar painel do cabeçalho na aba Operações
    ws_trades.freeze_panes = "A2"

    nome_arquivo = "Diario_de_Trade.xlsx"
    wb.save(nome_arquivo)
    print(f"Planilha '{nome_arquivo}' criada com sucesso!")


if __name__ == "__main__":
    criar_diario_trade()
