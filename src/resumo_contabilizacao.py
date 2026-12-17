from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


RUBRICA_RESUMO_META = {
    "ABONOFAMILIA": ("ABONO FAMÍLIA", "empenho", "Empenho Específico"),
    "SALARIOFAMILIAINSSCONTR": ("SALÁRIO FAMÍLIA (INSS/CONTR.)", "empenho", "OP Extra"),
    "AFASTMATERNIDADESALMATERN": ("AFAST. MATERNIDADE (SAL. MATERN.)", "empenho", "Empenho Específico"),
    "AFASTMATERNIDADEINSSCONTR": ("AFAST. MATERNIDADE (INSS/CONTR.)", "empenho", "OP Extra"),
    "AUXILIODOENCALICENCASAUDE": ("AUXÍLIO DOENÇA (LICENÇA SAÚDE)", "empenho", "Empenho Específico"),
    "FERIAS13ABONOCONSTITUCIONAL": ("FÉRIAS 1/3 (ABONO CONSTITUCIONAL)", "empenho", "Empenho Específico"),
    "PARCELAPROP13SLR": ("PARCELA PROP. (13ºSLR)", "empenho", "Empenho Específico"),
    "PARCELAPROP13OSLR": ("PARCELA PROP. (13ºSLR)", "empenho", "Empenho Específico"),
    "HORAEXTRA": ("HORA EXTRA", "empenho", "Empenho Específico"),
    "INDENIZERESTITUICOESTRAB": ("INDENIZ. E RESTITUIÇÕES TRAB.", "empenho", "Empenho Específico"),
    "AUXILIONATALIDADE": ("AUXÍLIO NATALIDADE", "empenho", "Empenho Específico"),
    "PARCELAANT13": ("PARCELA ANT. 13º", "nao_empenhar", "Não Empenhar"),
    "PARCELAANT13O": ("PARCELA ANT. 13º", "nao_empenhar", "Não Empenhar"),
    "RESSARCIMENTO": ("RESSARCIMENTO", "nao_empenhar", "Não Empenhar"),
    "DEDUCAOART37X": ("DEDUÇÃO ART. 37, X", "nao_empenhar", "Não Empenhar"),
    "DIFERENCACARGAHORARIA": ("DIFERENÇA CARGA HORÁRIA", "nao_empenhar", "Não Empenhar"),
    "DESCONTODIASHORAS": ("DESCONTO DIAS/HORAS", "nao_empenhar", "Não Empenhar"),
    "FALTASFALTASHORAS": ("FALTAS/FALTAS HORAS", "nao_empenhar", "Não Empenhar"),
}

ORDEM_EMPENHO = [
    ("ABONO FAMÍLIA", "Empenho Específico"),
    ("SALÁRIO FAMÍLIA (INSS/CONTR.)", "OP Extra"),
    ("AFAST. MATERNIDADE (SAL. MATERN.)", "Empenho Específico"),
    ("AFAST. MATERNIDADE (INSS/CONTR.)", "OP Extra"),
    ("AUXÍLIO DOENÇA (LICENÇA SAÚDE)", "Empenho Específico"),
    ("FÉRIAS 1/3 (ABONO CONSTITUCIONAL)", "Empenho Específico"),
    ("PARCELA PROP. (13ºSLR)", "Empenho Específico"),
    ("HORA EXTRA", "Empenho Específico"),
    ("INDENIZ. E RESTITUIÇÕES TRAB.", "Empenho Específico"),
    ("AUXÍLIO NATALIDADE", "Empenho Específico"),
]

ORDEM_NAO_EMPENHAR = [
    ("PARCELA ANT. 13º", "Não Empenhar"),
    ("RESSARCIMENTO", "Não Empenhar"),
    ("DEDUÇÃO ART. 37, X", "Não Empenhar"),
    ("DIFERENÇA CARGA HORÁRIA", "Não Empenhar"),
    ("DESCONTO DIAS/HORAS", "Não Empenhar"),
    ("FALTAS/FALTAS HORAS", "Não Empenhar"),
]


def criar_aba_resumo_contabilizacao(wb, sheet_title: str, competencia: str, tracker: dict):
    """
    Cria ou recria a aba 'Resumo Contabilização' com fórmulas dinâmicas de somatório
    para cada verba lançada e conferência geral da folha contabilizada.
    """
    nome_aba = "Resumo Contabilização"
    if nome_aba in wb.sheetnames:
        del wb[nome_aba]

    ws = wb.create_sheet(title=nome_aba)
    ws.views.sheetView[0].showGridLines = True

    s_ref = sheet_title.replace("'", "''")

    def sum_formula(cells):
        if not cells:
            return 0
        refs = ",".join(f"'{s_ref}'!{c}" for c in cells)
        return f"=SUM({refs})"

    thin = Side(border_style="thin", color="CBD5E1")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_navy = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_section = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_header = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    fill_total = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_conf = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_section = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_header = Font(name="Calibri", size=10, bold=True, color="1E293B")
    font_body = Font(name="Calibri", size=10, bold=False, color="0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")

    align_left = Alignment(horizontal="left", vertical="center")
    align_center = Alignment(horizontal="center", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    money_fmt = "R$ #,##0.00"
    int_fmt = "0"

    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 24

    # Banner superior
    titulo_texto = "RESUMO GERAL DAS VERBAS LANÇADAS NA CONTABILIZAÇÃO"
    if competencia:
        titulo_texto += f" - {competencia}"
    ws.merge_cells("A1:D1")
    ws["A1"] = titulo_texto
    ws["A1"].font = font_title
    ws["A1"].fill = fill_navy
    ws["A1"].alignment = align_center
    ws.row_dimensions[1].height = 28

    def write_section_title(row_idx, texto):
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=4)
        cell = ws.cell(row=row_idx, column=1, value=texto)
        cell.font = font_section
        cell.fill = fill_section
        cell.alignment = align_left
        for c in range(1, 5):
            ws.cell(row=row_idx, column=c).fill = fill_section
            ws.cell(row=row_idx, column=c).border = border_cell
        ws.row_dimensions[row_idx].height = 22

    def write_table_headers(row_idx, col1="VERBA / RUBRICA", col2="QTD. BLOCOS", col3="TIPO", col4="VALOR TOTAL (R$)"):
        headers = [col1, col2, col3, col4]
        alignments = [align_left, align_center, align_center, align_right]
        for idx, (text, al) in enumerate(zip(headers, alignments), start=1):
            c = ws.cell(row=row_idx, column=idx, value=text)
            c.font = font_header
            c.fill = fill_header
            c.alignment = al
            c.border = border_cell
        ws.row_dimensions[row_idx].height = 20

    def write_data_row(row_idx, label, qtd, tipo, valor, bold=False, fill=None, num_fmt=money_fmt):
        c1 = ws.cell(row=row_idx, column=1, value=label)
        c2 = ws.cell(row=row_idx, column=2, value=qtd)
        c3 = ws.cell(row=row_idx, column=3, value=tipo)
        c4 = ws.cell(row=row_idx, column=4, value=valor)

        fnt = font_bold if bold else font_body
        c1.font = fnt
        c2.font = fnt
        c3.font = fnt
        c4.font = fnt

        c1.alignment = align_left
        c2.alignment = align_center
        c3.alignment = align_center
        c4.alignment = align_right

        if qtd is not None:
            c2.number_format = int_fmt
        c4.number_format = num_fmt

        for c in (c1, c2, c3, c4):
            c.border = border_cell
            if fill is not None:
                c.fill = fill
        ws.row_dimensions[row_idx].height = 19

    row = 3

    # --------------------------------------------------
    # Seção 1: VERBAS LANÇADAS — EMPENHOS E OP EXTRA
    # --------------------------------------------------
    write_section_title(row, "1. VERBAS LANÇADAS — EMPENHOS E OP EXTRA")
    row += 1
    write_table_headers(row)
    row += 1

    sec1_start = row
    verbas_empenho = tracker.get("verbas_empenho", {})
    for label, tipo in ORDEM_EMPENHO:
        cells = verbas_empenho.get(label, [])
        if cells:
            write_data_row(row, label, len(cells), tipo, sum_formula(cells))
            row += 1

    emp_cells = tracker.get("empenho_principal_cells", [])
    write_data_row(
        row,
        "FOLHA BRUTA PARA EMPENHO",
        len(emp_cells),
        "Empenho Principal",
        sum_formula(emp_cells)
    )
    sec1_end = row
    row += 1

    row_sub_a = row
    write_data_row(
        row_sub_a,
        "TOTAL EMPENHADO / OP EXTRA (A)",
        None,
        "Subtotal",
        f"=SUM(D{sec1_start}:D{sec1_end})",
        bold=True,
        fill=fill_total
    )
    row += 2

    # --------------------------------------------------
    # Seção 2: VERBAS LANÇADAS — NÃO EMPENHAR
    # --------------------------------------------------
    write_section_title(row, "2. VERBAS LANÇADAS — NÃO EMPENHAR (DEDUÇÕES DA BRUTA)")
    row += 1
    write_table_headers(row)
    row += 1

    sec2_start = row
    verbas_nao_emp = tracker.get("verbas_nao_empenhar", {})
    launched_nao_emp = 0
    for label, tipo in ORDEM_NAO_EMPENHAR:
        cells = verbas_nao_emp.get(label, [])
        if cells:
            write_data_row(row, label, len(cells), tipo, sum_formula(cells))
            row += 1
            launched_nao_emp += 1

    if launched_nao_emp == 0:
        write_data_row(row, "Nenhuma verba lançada", 0, "Não Empenhar", 0)
        sec2_end = row
        row += 1
        row_sub_b = row
        write_data_row(
            row_sub_b,
            "TOTAL NÃO EMPENHAR (B)",
            None,
            "Subtotal",
            0,
            bold=True,
            fill=fill_total
        )
    else:
        sec2_end = row - 1
        row_sub_b = row
        write_data_row(
            row_sub_b,
            "TOTAL NÃO EMPENHAR (B)",
            None,
            "Subtotal",
            f"=SUM(D{sec2_start}:D{sec2_end})",
            bold=True,
            fill=fill_total
        )
    row += 2

    # --------------------------------------------------
    # Seção 3: CONFERÊNCIA GERAL DA CONTABILIZAÇÃO
    # --------------------------------------------------
    write_section_title(row, "3. CONFERÊNCIA GERAL DA CONTABILIZAÇÃO")
    row += 1
    write_table_headers(row, col1="INDICADOR", col2="QTD. BLOCOS", col3="ORIGEM / FÓRMULA", col4="VALOR TOTAL (R$)")
    row += 1

    bruta_cells = tracker.get("folha_bruta_cells", [])
    desc_cells = tracker.get("desconto_cells", [])
    liq_cells = tracker.get("folha_liquida_cells", [])

    row_bruta = row
    write_data_row(row_bruta, "FOLHA BRUTA TOTAL (Planilha)", len(bruta_cells), "Soma dos blocos", sum_formula(bruta_cells), bold=True)
    row += 1

    row_conf_bruta = row
    write_data_row(row_conf_bruta, "CONFERÊNCIA BRUTA (A + B)", None, "Total Empenhado + Não Empenhar", f"=D{row_sub_a}+D{row_sub_b}")
    row += 1

    row_diff_bruta = row
    write_data_row(row_diff_bruta, "DIFERENÇA BRUTA (Deve ser R$ 0,00)", None, "Bruta - Conferência (A+B)", f"=ROUND(D{row_bruta}-D{row_conf_bruta},2)", bold=True, fill=fill_conf)
    row += 1

    row_desc_tot = row
    write_data_row(row_desc_tot, "DESCONTO TOTAL (Consignados / Retenções)", len(desc_cells), "Soma coluna Desconto", sum_formula(desc_cells), bold=True)
    row += 1

    row_desc_geral = row
    write_data_row(row_desc_geral, "TOTAL GERAL DE DESCONTOS (B + Desconto Total)", None, "Não Empenhar + Retenções", f"=D{row_sub_b}+D{row_desc_tot}")
    row += 1

    row_liq = row
    write_data_row(row_liq, "FOLHA LÍQUIDA TOTAL (Planilha)", len(liq_cells), "Soma dos blocos", sum_formula(liq_cells), bold=True)
    row += 1

    row_conf_liq = row
    write_data_row(row_conf_liq, "CONFERÊNCIA LÍQUIDA (A - Desconto Total)", None, "Empenhado - Retenções", f"=D{row_sub_a}-D{row_desc_tot}")
    row += 1

    row_diff_liq = row
    write_data_row(row_diff_liq, "DIFERENÇA LÍQUIDA (Deve ser R$ 0,00)", None, "Líquida - Conferência", f"=ROUND(D{row_liq}-D{row_conf_liq},2)", bold=True, fill=fill_conf)
