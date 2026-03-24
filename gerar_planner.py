import calendar
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIGURAÇÕES — edite aqui
# ============================================================
MES = 7       # Número do mês (1 = Janeiro, 7 = Julho, etc.)
ANO = 2026

HABITOS = [
    "Acordar antes das 8h",
    "Meditar",
    "Skincare e protetor",
    "Vitaminas e creatina",
    "Academia",
    "Leitura de 20min",
    "Arrumar dieta dia seguinte",
    "3L de água",
    "Arrumar quarto",
    "Lavar louça",
    "Tomar Whey",
    "Skincare da noite",
    "Diário da gratidão",
]
# ============================================================

DIAS_SEMANA_ABREV = ["DOM", "SEG", "TER", "QUA", "QUI", "SEX", "SAB"]
MESES_PT = {
    1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
    5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
    9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"
}

# Cores
COR_MES_BG        = "6B2D2D"   # marrom escuro
COR_SEMANA_BG     = "8B4040"   # marrom médio
COR_DIA_NOME_BG   = "A05050"   # marrom claro
COR_DIA_NUM_BG    = "D4A090"   # rosê/salmão
COR_HABITO_BG     = "FAF0EE"   # creme claro
COR_STATS_BG      = "DDCCCA"   # cinza rosado
COR_STATS_LABEL   = "3C1515"   # marrom bem escuro
COR_CHECKBOX      = "C47A6A"   # marrom médio para checkbox
COR_BRANCO        = "FFFFFF"
COR_BORDA         = "9B6B5A"

CHECKBOX_VAZIO    = "☐"

def cor_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def thin_border(cor=COR_BORDA):
    side = Side(style="thin", color=cor)
    return Border(left=side, right=side, top=side, bottom=side)

def build_planner():
    nome_mes = MESES_PT[MES]
    _, total_dias = calendar.monthrange(ANO, MES)
    # weekday() retorna 0=segunda, 6=domingo; calendar: 0=seg
    primeiro_dia_weekday = calendar.monthrange(ANO, MES)[0]  # 0=seg..6=dom
    # converter para índice DOM=0
    # calendar: 0=seg,1=ter,2=qua,3=qui,4=sex,5=sab,6=dom
    # nosso array: 0=dom,1=seg,...,6=sab
    cal_to_our = [1, 2, 3, 4, 5, 6, 0]
    primeiro_idx = cal_to_our[primeiro_dia_weekday]

    # Gerar lista de dias com nome do dia da semana
    dias = []
    for d in range(1, total_dias + 1):
        wd_cal = (primeiro_dia_weekday + (d - 1)) % 7
        wd_our = cal_to_our[wd_cal]
        dias.append((d, DIAS_SEMANA_ABREV[wd_our]))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nome_mes

    NUM_COLS = 1 + total_dias  # coluna A + uma por dia

    # ── Linha 1: Mês + Semanas ───────────────────────────────
    ws.row_dimensions[1].height = 36

    # Célula do mês
    cel_mes = ws.cell(row=1, column=1, value=nome_mes)
    cel_mes.fill = cor_fill(COR_MES_BG)
    cel_mes.font = Font(bold=True, color=COR_BRANCO, size=18)
    cel_mes.alignment = Alignment(horizontal="center", vertical="center")
    cel_mes.border = thin_border()

    # Agrupamento por semanas
    semana_num = 1
    d = 0
    while d < total_dias:
        inicio_col = 2 + d
        fim = min(d + 7, total_dias)
        fim_col = 1 + fim
        label = f"SEMANA {semana_num}"
        cel = ws.cell(row=1, column=inicio_col, value=label)
        cel.fill = cor_fill(COR_SEMANA_BG)
        cel.font = Font(bold=True, color=COR_BRANCO, size=11)
        cel.alignment = Alignment(horizontal="center", vertical="center")
        cel.border = thin_border()
        if fim_col > inicio_col:
            ws.merge_cells(
                start_row=1, start_column=inicio_col,
                end_row=1, end_column=fim_col
            )
        d = fim
        semana_num += 1

    # ── Linha 2: "HÁBITOS DIÁRIOS" + dias da semana ─────────
    ws.row_dimensions[2].height = 28

    cel_hab = ws.cell(row=2, column=1, value="HÁBITOS DIÁRIOS")
    cel_hab.fill = cor_fill(COR_DIA_NOME_BG)
    cel_hab.font = Font(bold=True, color=COR_BRANCO, size=10)
    cel_hab.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cel_hab.border = thin_border()

    for i, (dia_num, dia_nome) in enumerate(dias):
        col = 2 + i
        cel = ws.cell(row=2, column=col, value=dia_nome)
        cel.fill = cor_fill(COR_DIA_NOME_BG)
        cel.font = Font(bold=True, color=COR_BRANCO, size=8)
        cel.alignment = Alignment(horizontal="center", vertical="center")
        cel.border = thin_border()

    # ── Linha 3: Números dos dias ────────────────────────────
    ws.row_dimensions[3].height = 20

    ws.cell(row=3, column=1).fill = cor_fill(COR_MES_BG)
    ws.cell(row=3, column=1).border = thin_border()

    for i, (dia_num, _) in enumerate(dias):
        col = 2 + i
        cel = ws.cell(row=3, column=col, value=dia_num)
        cel.fill = cor_fill(COR_DIA_NUM_BG)
        cel.font = Font(bold=True, color=COR_STATS_LABEL, size=8)
        cel.alignment = Alignment(horizontal="center", vertical="center")
        cel.border = thin_border()

    # ── Linhas de hábitos ────────────────────────────────────
    ROW_HABITO_START = 4
    for h_idx, habito in enumerate(HABITOS):
        row = ROW_HABITO_START + h_idx
        ws.row_dimensions[row].height = 20

        # Nome do hábito
        cel = ws.cell(row=row, column=1, value=habito)
        cel.fill = cor_fill(COR_HABITO_BG)
        cel.font = Font(color=COR_STATS_LABEL, size=9)
        cel.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cel.border = thin_border()

        # Checkboxes
        for i in range(total_dias):
            col = 2 + i
            cel = ws.cell(row=row, column=col, value=CHECKBOX_VAZIO)
            cel.fill = cor_fill(COR_HABITO_BG)
            cel.font = Font(color=COR_CHECKBOX, size=10)
            cel.alignment = Alignment(horizontal="center", vertical="center")
            cel.border = thin_border()

    # ── Linhas de estatísticas ───────────────────────────────
    ROW_STATS_LABEL  = ROW_HABITO_START + len(HABITOS)
    ROW_COMPLETAS    = ROW_STATS_LABEL + 1
    ROW_INCOMPLETAS  = ROW_STATS_LABEL + 2
    ROW_PORCENT      = ROW_STATS_LABEL + 3

    for r in [ROW_STATS_LABEL, ROW_COMPLETAS, ROW_INCOMPLETAS, ROW_PORCENT]:
        ws.row_dimensions[r].height = 18

    # Rótulo "Estatísticas automáticas:"
    cel = ws.cell(row=ROW_STATS_LABEL, column=1, value="Estatísticas automáticas:")
    cel.fill = cor_fill(COR_STATS_BG)
    cel.font = Font(bold=True, color=COR_STATS_LABEL, size=9)
    cel.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cel.border = thin_border()
    ws.merge_cells(
        start_row=ROW_STATS_LABEL, start_column=1,
        end_row=ROW_STATS_LABEL, end_column=NUM_COLS
    )

    labels_stats = ["Completas", "Incompletas", "Porcentagem completa"]
    rows_stats = [ROW_COMPLETAS, ROW_INCOMPLETAS, ROW_PORCENT]

    for label, row in zip(labels_stats, rows_stats):
        cel = ws.cell(row=row, column=1, value=label)
        cel.fill = cor_fill(COR_STATS_BG)
        cel.font = Font(color=COR_STATS_LABEL, size=9, italic=True)
        cel.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        cel.border = thin_border()

    # Fórmulas por coluna de dia
    hab_start_row = ROW_HABITO_START
    hab_end_row   = ROW_HABITO_START + len(HABITOS) - 1

    for i in range(total_dias):
        col = 2 + i
        col_letter = get_column_letter(col)
        hab_range = f"{col_letter}{hab_start_row}:{col_letter}{hab_end_row}"

        # Completas: conta células com ✔ (usuário pode marcar manualmente)
        # Usamos COUNTA - COUNTIF("☐") para contar marcados
        cel_c = ws.cell(row=ROW_COMPLETAS, column=col)
        cel_c.value = f'=COUNTA({hab_range})-COUNTIF({hab_range},"☐")'
        cel_c.fill = cor_fill(COR_STATS_BG)
        cel_c.font = Font(color=COR_STATS_LABEL, size=9)
        cel_c.alignment = Alignment(horizontal="center", vertical="center")
        cel_c.border = thin_border()

        # Incompletas: conta células com ☐
        cel_i = ws.cell(row=ROW_INCOMPLETAS, column=col)
        cel_i.value = f'=COUNTIF({hab_range},"☐")'
        cel_i.fill = cor_fill(COR_STATS_BG)
        cel_i.font = Font(color=COR_STATS_LABEL, size=9)
        cel_i.alignment = Alignment(horizontal="center", vertical="center")
        cel_i.border = thin_border()

        # Porcentagem
        cel_p = ws.cell(row=ROW_PORCENT, column=col)
        cel_p.value = (
            f'=IF(COUNTA({hab_range})=0,0,
            f'(COUNTA({hab_range})-COUNTIF({hab_range},"☐"))/COUNTA({hab_range}))'
        )
        cel_p.number_format = "0%"
        cel_p.fill = cor_fill(COR_STATS_BG)
        cel_p.font = Font(color=COR_STATS_LABEL, size=9)
        cel_p.alignment = Alignment(horizontal="center", vertical="center")
        cel_p.border = thin_border()

    # ── Largura das colunas ──────────────────────────────────
    ws.column_dimensions["A"].width = 26
    for i in range(total_dias):
        col_letter = get_column_letter(2 + i)
        ws.column_dimensions[col_letter].width = 4.2

    # ── Congelar painel na coluna A ──────────────────────────
    ws.freeze_panes = "B1"

    # ── Salvar ───────────────────────────────────────────────
    nome_mes_lower = nome_mes.lower().replace("ç", "c").replace("ã", "a").replace("é", "e").replace("ê", "e").replace("ó", "o").replace("á", "a")
    nome_arquivo = f"planner_{nome_mes_lower}_{ANO}.xlsx"
    wb.save(nome_arquivo)
    print(f"✅ Planner gerado com sucesso: {nome_arquivo}")


if __name__ == "__main__":
    build_planner()