import os
import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


def encontrar_linha_cabecalho(caminho_csv, encoding="latin1"):
    with open(caminho_csv, "r", encoding=encoding, errors="replace") as f:
        for i, linha in enumerate(f):
            if "Ativo" in linha and (
                "Abertura" in linha or "Preço Compra" in linha
            ):
                return i
    return 0


def limpar_numero(valor):
    if pd.isna(valor) or str(valor).strip() in ["", "-"]:
        return 0.0
    texto = str(valor).replace("R$", "").replace("%", "").strip()
    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def gerar_diario_automatico(
    arquivo_csv="operacoes_profit.csv", arquivo_saida="Diario_Trade_Profit.xlsx"
):
    if not os.path.exists(arquivo_csv):
        print(
            f"Erro: Arquivo '{arquivo_csv}' não encontrado na pasta do projeto."
        )
        return

    encoding_usado = "latin1"
    linha_inicio = encontrar_linha_cabecalho(arquivo_csv, encoding_usado)

    df = pd.read_csv(
        arquivo_csv,
        sep=";",
        skiprows=linha_inicio,
        encoding=encoding_usado,
        on_bad_lines="skip",
    )

    df.columns = [c.strip() for c in df.columns]
    df = df[df["Ativo"].notna() & (df["Ativo"].astype(str).str.strip() != "")]

    col_ativo = next((c for c in df.columns if "Ativo" in c), None)
    col_abertura = next((c for c in df.columns if "Abertura" in c), None)
    col_fechamento = next((c for c in df.columns if "Fechamento" in c), None)
    col_tempo = next(
        (c for c in df.columns if "Tempo" in c or "Duração" in c), None
    )
    col_qtd = next(
        (c for c in df.columns if "Qtd" in c or "Quantidade" in c), None
    )
    col_lado = next((c for c in df.columns if "Lado" in c or "Tipo" in c), None)
    col_p_compra = next(
        (c for c in df.columns if "Preço Compra" in c or "Compra" in c), None
    )
    col_p_venda = next(
        (c for c in df.columns if "Preço Venda" in c or "Venda" in c), None
    )
    col_res_op = next(
        (
            c
            for c in df.columns
            if "Res. Operação" in c or ("Resultado" in c and "%" not in c)
        ),
        None,
    )

    wb = openpyxl.Workbook()

    # Estilos padrão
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
    green_fill = PatternFill(
        start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
    )
    green_font = Font(color="006100", bold=True)
    red_fill = PatternFill(
        start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
    )
    red_font = Font(color="9C0006", bold=True)

    # ==========================================
    # ABA 1: OPERAÇÕES DETALHADAS
    # ==========================================
    ws_trades = wb.active
    ws_trades.title = "Operações"

    cabecalho_excel = [
        "Data",  # Coluna A: Data pura para o Excel agrupar os dias
        "Ativo",  # Coluna B
        "Data/Hora Abertura",  # Coluna C
        "Data/Hora Fechamento",  # Coluna D
        "Duração",  # Coluna E
        "Direção",  # Coluna F
        "Qtd / Contratos",  # Coluna G
        "Preço Compra",  # Coluna H
        "Preço Venda",  # Coluna I
        "Resultado (R$)",  # Coluna J
        "Status",  # Coluna K
        "Setup (Preencher)",  # Coluna L
        "Emoção / Observações",  # Coluna M
    ]
    ws_trades.append(cabecalho_excel)

    for col_num in range(1, len(cabecalho_excel) + 1):
        cell = ws_trades.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws_trades.row_dimensions[1].height = 28

    datas_unicas = []

    for _, row in df.iterrows():
        ativo = str(row[col_ativo]).strip() if col_ativo else ""
        abertura = str(row[col_abertura]).strip() if col_abertura else ""
        fechamento = str(row[col_fechamento]).strip() if col_fechamento else ""
        tempo = str(row[col_tempo]).strip() if col_tempo else ""
        qtd = limpar_numero(row[col_qtd]) if col_qtd else 0
        p_compra = limpar_numero(row[col_p_compra]) if col_p_compra else 0
        p_venda = limpar_numero(row[col_p_venda]) if col_p_venda else 0
        resultado = limpar_numero(row[col_res_op]) if col_res_op else 0

        # Extrai apenas a data (DD/MM/AAAA) da abertura
        data_pura = abertura.split(" ")[0] if " " in abertura else abertura
        if data_pura and data_pura not in datas_unicas:
            datas_unicas.append(data_pura)

        if col_lado and pd.notna(row[col_lado]):
            direcao = str(row[col_lado]).strip()
        else:
            direcao = "Compra" if abertura <= fechamento else "Indefinido"

        excel_row = ws_trades.max_row + 1
        ws_trades.append([
            data_pura,
            ativo,
            abertura,
            fechamento,
            tempo,
            direcao,
            qtd,
            p_compra,
            p_venda,
            resultado,
            f'=IF(J{excel_row}>0,"Gain",IF(J{excel_row}<0,"Loss","Zero a Zero"))',
            "",
            "",
        ])

        ws_trades[f"G{excel_row}"].number_format = "#,##0"
        ws_trades[f"H{excel_row}"].number_format = "#,##0.00"
        ws_trades[f"I{excel_row}"].number_format = "#,##0.00"
        ws_trades[f"J{excel_row}"].number_format = "R$ #,##0.00"

        for c_idx in range(1, len(cabecalho_excel) + 1):
            c = ws_trades.cell(row=excel_row, column=c_idx)
            c.border = thin_border
            if c_idx <= 11:
                c.alignment = Alignment(horizontal="center")

    ultima_linha = ws_trades.max_row

    if ultima_linha >= 2:
        ws_trades.conditional_formatting.add(
            f"J2:J{ultima_linha}",
            CellIsRule(
                operator="greaterThan",
                formula=["0"],
                fill=green_fill,
                font=green_font,
            ),
        )
        ws_trades.conditional_formatting.add(
            f"J2:J{ultima_linha}",
            CellIsRule(
                operator="lessThan",
                formula=["0"],
                fill=red_fill,
                font=red_font,
            ),
        )
        ws_trades.conditional_formatting.add(
            f"K2:K{ultima_linha}",
            CellIsRule(
                operator="equal",
                formula=['"Gain"'],
                fill=green_fill,
                font=green_font,
            ),
        )
        ws_trades.conditional_formatting.add(
            f"K2:K{ultima_linha}",
            CellIsRule(
                operator="equal",
                formula=['"Loss"'],
                fill=red_fill,
                font=red_font,
            ),
        )

    # ==========================================
    # ABA 2: RESUMO DIÁRIO (ACUMULADO POR DIA)
    # ==========================================
    ws_diario = wb.create_sheet(title="Resumo Diário")

    cabecalho_diario = [
        "Data",
        "Total Trades",
        "Gains",
        "Losses",
        "Win Rate (%)",
        "Resultado do Dia (R$)",
        "Saldo Acumulado (R$)",
    ]
    ws_diario.append(cabecalho_diario)

    for col_num in range(1, len(cabecalho_diario) + 1):
        cell = ws_diario.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws_diario.row_dimensions[1].height = 28

    # Cria uma linha para cada dia único usando fórmulas do próprio Excel
    # Usamos intervalo até linha 5000 para você poder adicionar trades manualmente depois se quiser
    for i, dia in enumerate(datas_unicas, start=2):
        ws_diario[f"A{i}"] = dia
        ws_diario[f"B{i}"] = f"=COUNTIF(Operações!$A$2:$A$5000, A{i})"
        ws_diario[f"C{i}"] = (
            f'=COUNTIFS(Operações!$A$2:$A$5000, A{i}, Operações!$K$2:$K$5000, "Gain")'
        )
        ws_diario[f"D{i}"] = (
            f'=COUNTIFS(Operações!$A$2:$A$5000, A{i}, Operações!$K$2:$K$5000, "Loss")'
        )
        ws_diario[f"E{i}"] = f"=IFERROR(C{i}/B{i}, 0)"
        ws_diario[f"F{i}"] = (
            f"=SUMIF(Operações!$A$2:$A$5000, A{i}, Operações!$J$2:$J$5000)"
        )

                # Fórmula de Saldo Acumulado (soma o dia atual com o acumulado anterior)
        if i == 2:
            ws_diario[f"G{i}"] = f"=F{i}"
        else:
            ws_diario[f"G{i}"] = f"=G{i-1}+F{i}"

        # Formatação das células do Resumo Diário
        ws_diario[f"B{i}"].number_format = "0"
        ws_diario[f"C{i}"].number_format = "0"
        ws_diario[f"D{i}"].number_format = "0"
        ws_diario[f"E{i}"].number_format = "0.0%"
        ws_diario[f"F{i}"].number_format = "R$ #,##0.00"
        ws_diario[f"G{i}"].number_format = "R$ #,##0.00"

        for c_idx in range(1, len(cabecalho_diario) + 1):
            c = ws_diario.cell(row=i, column=c_idx)
            c.border = thin_border
            c.alignment = Alignment(horizontal="center")

    ultima_linha_diario = ws_diario.max_row
    if ultima_linha_diario >= 2:
        ws_diario.conditional_formatting.add(
            f"F2:G{ultima_linha_diario}",
            CellIsRule(
                operator="greaterThan",
                formula=["0"],
                fill=green_fill,
                font=green_font,
            ),
        )
        ws_diario.conditional_formatting.add(
            f"F2:G{ultima_linha_diario}",
            CellIsRule(
                operator="lessThan",
                formula=["0"],
                fill=red_fill,
                font=red_font,
            ),
        )

    # ==========================================
    # ABA 3: DASHBOARD GERAL
    # ==========================================
    ws_dash = wb.create_sheet(title="Dashboard")
    ws_dash["B2"] = "DASHBOARD DE PERFORMANCE (PROFIT)"
    ws_dash["B2"].font = Font(size=14, bold=True, color="1F4E78")

    metricas = [
        ("Resultado Total (R$)", "=SUM(Operações!J2:J5000)", "R$ #,##0.00"),
        ("Total de Dias Operados", "=COUNTA('Resumo Diário'!A2:A5000)", "0"),
        ("Dias Positivos", """=COUNTIF('Resumo Diário'!F2:F5000, ">0")""", "0"),
        ("Dias Negativos", """=COUNTIF('Resumo Diário'!F2:F5000, "<0")""", "0"),
        ("Total de Operações", "=COUNTA(Operações!B2:B5000)", "0"),
        ("Operações Gain", '=COUNTIF(Operações!K2:K5000, "Gain")', "0"),
        ("Operações Loss", '=COUNTIF(Operações!K2:K5000, "Loss")', "0"),
        ("Taxa de Acerto (Win Rate)", "=IFERROR(C9/C8, 0)", "0.0%"),
        (
            "Média de Ganho por Trade",
            '=IFERROR(AVERAGEIF(Operações!J2:J5000, ">0"), 0)',
            "R$ #,##0.00",
        ),
        (
            "Média de Perda por Trade",
            '=IFERROR(AVERAGEIF(Operações!J2:J5000, "<0"), 0)',
            "R$ #,##0.00",
        ),
        ("Payoff", "=IFERROR(ABS(C12/C13), 0)", '0.00"x"'),
        (
            "Fator de Lucro",
            '=IFERROR(SUMIF(Operações!J2:J5000, ">0") / ABS(SUMIF(Operações!J2:J5000, "<0")), 0)',
            "0.00",
        ),
    ]

    for idx, (nome, formula, formato) in enumerate(metricas, start=4):
        c_nome = ws_dash[f"B{idx}"]
        c_val = ws_dash[f"C{idx}"]

        c_nome.value = nome
        c_nome.font = Font(bold=True)
        c_nome.fill = PatternFill(
            start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"
        )
        c_nome.border = thin_border

        c_val.value = formula
        c_val.number_format = formato
        c_val.alignment = Alignment(horizontal="right")
        c_val.border = thin_border

    # Ajuste automático da largura das colunas nas 3 abas
    for ws in [ws_trades, ws_diario, ws_dash]:
        ws.views.sheetView[0].showGridLines = True
        for col in ws.columns:
            max_length = 0
            column = get_column_letter(col[0].column)
            for cell in col:
                if cell.value and not str(cell.value).startswith("="):
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[column].width = max(max_length + 5, 16)

    ws_trades.freeze_panes = "A2"
    ws_diario.freeze_panes = "A2"

    wb.save(arquivo_saida)
    print(
        f"Sucesso! '{arquivo_saida}' gerado com {ultima_linha - 1} operações agrupadas em {len(datas_unicas)} dias."
    )


if __name__ == "__main__":
    gerar_diario_automatico()
