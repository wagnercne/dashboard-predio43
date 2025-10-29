# Script para gerar planilha Excel de cálculo de consumo elétrico por apartamento
# Gera 6 abas (Apt1..Apt6) com entradas e fórmulas e uma aba Resumo

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, numbers, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

OUT_FILE = r'c:\DEV\PROJETOS\FREELANCER\DASHBOARD\EXCEL\PREDIO 43\consumo_predio43_final.xlsx'

# Definindo cores e estilos
COR_PRIMARIA = "ED3C41"  # Vermelho (sem #)
COR_SECUNDARIA = "3E4095"  # Azul (sem #)
COR_FUNDO_CLARO = "F8F9FA"  # Cinza muito claro (sem #)
COR_TEXTO_BRANCO = "FFFFFF"  # Branco (sem #)
COR_BORDA = "CCCCCC"  # Cinza claro (sem #)

# Estilos pré-definidos
fill_header = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
fill_subheader = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
fill_input = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # Amarelo claro
fill_calculation = PatternFill(start_color=COR_FUNDO_CLARO, end_color=COR_FUNDO_CLARO, fill_type="solid")

font_header = Font(name="Calibri", size=14, bold=True, color=COR_TEXTO_BRANCO)
font_subheader = Font(name="Calibri", size=12, bold=True, color=COR_TEXTO_BRANCO)
font_label = Font(name="Calibri", size=11, bold=True)
font_normal = Font(name="Calibri", size=11)

border_thin = Border(
    left=Side(style='thin', color=COR_BORDA),
    right=Side(style='thin', color=COR_BORDA),
    top=Side(style='thin', color=COR_BORDA),
    bottom=Side(style='thin', color=COR_BORDA)
)

def make_apartment_sheet(wb, i):
    title = f"Apt{i}"
    ws = wb.create_sheet(title=title)

    # Fundo da página
    for row in range(1, 30):
        for col in ['A', 'B', 'C']:
            ws[f'{col}{row}'].fill = PatternFill(start_color="FAFBFC", end_color="FAFBFC", fill_type="solid")
    
    # Configurar dimensões das colunas
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 5

    # Cabeçalho principal
    ws.merge_cells('A1:B3')
    ws['A1'] = f"Apartamento {i} - Cálculo de Consumo"
    ws['A1'].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws['A1'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 25
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 25
    
    # Aplicar borda no cabeçalho
    for row in range(1, 4):
        for col in ['A', 'B']:
            ws[f'{col}{row}'].border = Border(
                left=Side(style='thick', color=COR_PRIMARIA),
                right=Side(style='thick', color=COR_PRIMARIA),
                top=Side(style='thick', color=COR_PRIMARIA),
                bottom=Side(style='thick', color=COR_PRIMARIA)
            )

    # Entradas (apenas consumo específico do apartamento)
    entradas = [
        ("kWh Consumidos", 0),
    ]

    start_row = 5
    # Subheader para entradas
    ws[f'A{start_row-1}'] = "Dados de Entrada"
    ws[f'A{start_row-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A{start_row-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'A{start_row-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'A{start_row-1}:B{start_row-1}')
    ws.row_dimensions[start_row-1].height = 30
    
    for col in ['A', 'B']:
        ws[f'{col}{start_row-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    for idx, (label, default) in enumerate(entradas, start=0):
        r = start_row + idx
        ws[f'A{r}'] = label
        ws[f'B{r}'] = default
        
        # Estilização das entradas
        ws[f'A{r}'].font = Font(name="Calibri", size=11, bold=True, color=COR_PRIMARIA)
        ws[f'A{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        ws[f'B{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        ws[f'B{r}'].font = Font(name="Calibri", size=11)
        ws[f'A{r}'].alignment = Alignment(horizontal='left', vertical='center')
        ws[f'B{r}'].alignment = Alignment(horizontal='center', vertical='center')
        
        # Bordas
        ws[f'A{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'B{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        
        ws.row_dimensions[r].height = 25
        
        # formatação
        if 'kWh' in label and 'Consumidos' in label:
            ws[f'B{r}'].number_format = '0.00'
        else:
            ws[f'B{r}'].number_format = 'R$ #,##0.00'

    # Cálculos (usamos referências às células de entrada + valores da aba Resumo)
    calc_start = start_row + len(entradas) + 2  # linha 8
    
    # Subheader para cálculos
    ws[f'A{calc_start-1}'] = "Cálculos Automáticos"
    ws[f'A{calc_start-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A{calc_start-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'A{calc_start-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'A{calc_start-1}:B{calc_start-1}')
    ws.row_dimensions[calc_start-1].height = 30
    
    for col in ['A', 'B']:
        ws[f'{col}{calc_start-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    ws[f'A{calc_start-1}'].alignment = Alignment(horizontal='center')
    ws.merge_cells(f'A{calc_start-1}:B{calc_start-1}')
    
    for col in ['A', 'B']:
        ws[f'{col}{calc_start-1}'].border = border_thin
    
    labels_calc = [
        ("TUSD - Total", f"=B{start_row}*\'📋 Resumo\'!$B$6"),
        ("TE - Total", f"=B{start_row}*\'📋 Resumo\'!$B$7"),
        ("Bandeira - Parte", f"=\'📋 Resumo\'!$B$8/7"),
        ("Subtotal", f"=SUM(B{calc_start}:B{calc_start+2})"),
        ("Juros de Mora - Parte", f"=\'📋 Resumo\'!$B$9/7"),
        ("Multa por Atraso - Parte", f"=\'📋 Resumo\'!$B$10/7"),
        ("Atualização Monetária - Parte", f"=\'📋 Resumo\'!$B$11/7"),
        ("Contribuição Custeio - Parte", f"=\'📋 Resumo\'!$B$12/7"),
        ("Total a Pagar", f"=SUM(B{calc_start+4}:B{calc_start+7})+B{calc_start+3}"),
    ]

    for idx, (label, formula) in enumerate(labels_calc, start=0):
        r = calc_start + idx
        ws[f'A{r}'] = label
        ws[f'B{r}'] = formula
        
        # Estilização dos cálculos
        if 'Total a Pagar' in label:
            ws[f'A{r}'].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            ws[f'B{r}'].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            ws[f'A{r}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
            ws[f'B{r}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
        elif 'Subtotal' in label:
            ws[f'A{r}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
            ws[f'B{r}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
            ws[f'A{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
            ws[f'B{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        else:
            ws[f'A{r}'].font = Font(name="Calibri", size=11)
            ws[f'B{r}'].font = Font(name="Calibri", size=11)
            if idx % 2 == 0:
                ws[f'A{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
                ws[f'B{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            else:
                ws[f'A{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
                ws[f'B{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        
        # Bordas
        ws[f'A{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'B{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        
        ws.row_dimensions[r].height = 25
        
        # Formatação monetária
        if 'Total' in label or 'Subtotal' in label or 'Parte' in label:
            ws[f'B{r}'].number_format = 'R$ #,##0.00'

    # Alinhamento
    for row in ws.iter_rows():
        for cell in row:
            if cell.column == 1:  # Coluna A
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:  # Coluna B
                cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Ocultar linhas de grade
    ws.sheet_view.showGridLines = False
    
    return ws

    # Direitos autorais
    copyright_row = calc_start + len(labels_calc) + 2
    ws.merge_cells(f'A{copyright_row}:B{copyright_row}')
    ws[f'A{copyright_row}'] = '© 2025 WM Soluções em TI'
    ws[f'A{copyright_row}'].font = Font(name="Calibri", size=8, bold=True, color=COR_PRIMARIA)
    ws[f'A{copyright_row}'].alignment = Alignment(horizontal='center')
    ws[f'A{copyright_row}'].fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")
    
    # Bordas no copyright
    for col in ['A', 'B']:
        ws[f'{col}{copyright_row}'].border = border_thin

    # Ocultar linhas de grade
    ws.sheet_view.showGridLines = False

    # Freeze top rows
    ws.freeze_panes = 'A3'

    return ws


def make_summary_sheet(wb, n_apts=6):
    # Criar ou usar a segunda aba como Resumo
    ws = wb.create_sheet(title='📋 Resumo', index=1)
    
    # Fundo da página
    for row in range(1, 40):
        for col in ['A', 'B', 'C']:
            ws[f'{col}{row}'].fill = PatternFill(start_color="FAFBFC", end_color="FAFBFC", fill_type="solid")
    
    # Configurar dimensões das colunas
    ws.column_dimensions['A'].width = 40
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 5
    
    # Cabeçalho principal
    ws.merge_cells('A1:B3')
    ws['A1'] = 'Resumo de Consumo - Prédio 43'
    ws['A1'].font = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    ws['A1'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 25
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 25
    
    for row in range(1, 4):
        for col in ['A', 'B']:
            ws[f'{col}{row}'].border = Border(
                left=Side(style='thick', color=COR_PRIMARIA),
                right=Side(style='thick', color=COR_PRIMARIA),
                top=Side(style='thick', color=COR_PRIMARIA),
                bottom=Side(style='thick', color=COR_PRIMARIA)
            )

    # Seção de valores fixos
    ws[f'A5'] = 'Valores Fixos (aplicados a todos os apartamentos)'
    ws[f'A5'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A5'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'A5'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells('A5:B5')
    ws.row_dimensions[5].height = 30
    
    for col in ['A', 'B']:
        ws[f'{col}5'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    shared_values = [
        ("TUSD (R$/kWh)", 0.0),
        ("TE (R$/kWh)", 0.0),
        ("Bandeira Total (R$)", 0.0),
        ("Juros de Mora Total (R$)", 0.0),
        ("Multa por Atraso Total (R$)", 0.0),
        ("Atualização Monetária Total (R$)", 0.0),
        ("Contribuição Custeio Total (R$)", 0.0),
    ]
    
    start_shared = 6
    for idx, (label, default) in enumerate(shared_values, start=0):
        r = start_shared + idx
        ws[f'A{r}'] = label
        ws[f'B{r}'] = default
        
        # Estilização
        ws[f'A{r}'].font = Font(name="Calibri", size=11, bold=True, color=COR_PRIMARIA)
        ws[f'A{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        ws[f'B{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        ws[f'B{r}'].font = Font(name="Calibri", size=11)
        ws[f'A{r}'].alignment = Alignment(horizontal='left', vertical='center')
        ws[f'B{r}'].alignment = Alignment(horizontal='center', vertical='center')
        
        # Bordas
        ws[f'A{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'B{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        
        ws.row_dimensions[r].height = 25
        
        # Formatação
        if 'kWh' in label:
            ws[f'B{r}'].number_format = 'R$ #,##0.0000'
        else:
            ws[f'B{r}'].number_format = 'R$ #,##0.00'

    # Seção de controle de consumo total
    consumption_start = start_shared + len(shared_values) + 2  # linha 15
    ws[f'A{consumption_start-1}'] = 'Controle de Consumo Total (Prédio + Administração)'
    ws[f'A{consumption_start-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A{consumption_start-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'A{consumption_start-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'A{consumption_start-1}:B{consumption_start-1}')
    ws.row_dimensions[consumption_start-1].height = 30
    
    for col in ['A', 'B']:
        ws[f'{col}{consumption_start-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Campo para Total Geral de kWh
    total_kwh_row = consumption_start
    ws[f'A{total_kwh_row}'] = 'Total Geral de kWh (Informar aqui)'
    ws[f'B{total_kwh_row}'] = 0.0
    
    ws[f'A{total_kwh_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_PRIMARIA)
    ws[f'A{total_kwh_row}'].fill = PatternFill(start_color="FFF2E8", end_color="FFF2E8", fill_type="solid")
    ws[f'B{total_kwh_row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    ws[f'B{total_kwh_row}'].font = Font(name="Calibri", size=11, bold=True)
    ws[f'A{total_kwh_row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'B{total_kwh_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{total_kwh_row}'].number_format = '0.00'
    ws.row_dimensions[total_kwh_row].height = 25
    
    for col in ['A', 'B']:
        ws[f'{col}{total_kwh_row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Consumo dos apartamentos (calculado automaticamente)
    apts_kwh_row = total_kwh_row + 1
    ws[f'A{apts_kwh_row}'] = 'Total kWh Apartamentos (Automático)'
    ws[f'B{apts_kwh_row}'] = '=SUM(Apt1!B5,Apt2!B5,Apt3!B5,Apt4!B5,Apt5!B5,Apt6!B5)'
    
    ws[f'A{apts_kwh_row}'].font = Font(name="Calibri", size=11, color=COR_SECUNDARIA)
    ws[f'A{apts_kwh_row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    ws[f'B{apts_kwh_row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    ws[f'B{apts_kwh_row}'].font = Font(name="Calibri", size=11)
    ws[f'A{apts_kwh_row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'B{apts_kwh_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{apts_kwh_row}'].number_format = '0.00'
    ws.row_dimensions[apts_kwh_row].height = 25
    
    for col in ['A', 'B']:
        ws[f'{col}{apts_kwh_row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Consumo da administração (calculado automaticamente)
    admin_kwh_row = apts_kwh_row + 1
    ws[f'A{admin_kwh_row}'] = 'kWh Administração (Automático)'
    ws[f'B{admin_kwh_row}'] = f'=B{total_kwh_row}-B{apts_kwh_row}'
    
    ws[f'A{admin_kwh_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_PRIMARIA)
    ws[f'A{admin_kwh_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{admin_kwh_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{admin_kwh_row}'].font = Font(name="Calibri", size=11, bold=True)
    ws[f'A{admin_kwh_row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'B{admin_kwh_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{admin_kwh_row}'].number_format = '0.00'
    ws.row_dimensions[admin_kwh_row].height = 25
    
    for col in ['A', 'B']:
        ws[f'{col}{admin_kwh_row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )

    # Seção de totais por apartamento
    start_row = admin_kwh_row + 3  # linha 20 agora
    ws[f'A{start_row-1}'] = 'Total por Apartamento'
    ws[f'A{start_row-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A{start_row-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'A{start_row-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'A{start_row-1}:B{start_row-1}')
    ws.row_dimensions[start_row-1].height = 30
    
    for col in ['A', 'B']:
        ws[f'{col}{start_row-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    for i in range(1, n_apts+1):
        r = start_row + (i-1)
        ws[f'A{r}'] = f'Apartamento {i}'
        # referencia ao Total a Pagar em cada aba (linha 16 - calc_start + 8)
        ws[f'B{r}'] = f"='Apt{i}'!B16"  # linha 16 = linha do Total a Pagar
        
        # Estilização
        ws[f'A{r}'].font = Font(name="Calibri", size=11, bold=True, color=COR_PRIMARIA)
        if i % 2 == 0:
            ws[f'A{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws[f'B{r}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        else:
            ws[f'A{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
            ws[f'B{r}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        
        ws[f'B{r}'].font = Font(name="Calibri", size=11)
        ws[f'B{r}'].number_format = 'R$ #,##0.00'
        ws[f'A{r}'].alignment = Alignment(horizontal='left', vertical='center')
        ws[f'B{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[r].height = 25
        
        # Bordas
        ws[f'A{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'B{r}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )

    # Adicionar linha da Administração
    admin_row = start_row + n_apts
    ws[f'A{admin_row}'] = 'Administração'
    # Calcular total da administração: (consumo_admin * TUSD) + (consumo_admin * TE) + (custos_fixos / 7)
    ws[f'B{admin_row}'] = f'=(B{admin_kwh_row}*B6)+(B{admin_kwh_row}*B7)+(B8+B9+B10+B11+B12)/7'
    
    # Estilização da administração
    ws[f'A{admin_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
    ws[f'A{admin_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{admin_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{admin_row}'].font = Font(name="Calibri", size=11, bold=True)
    ws[f'B{admin_row}'].number_format = 'R$ #,##0.00'
    ws[f'A{admin_row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'B{admin_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[admin_row].height = 25
    
    # Bordas da administração
    ws[f'A{admin_row}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    ws[f'B{admin_row}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )

    # Total do prédio (agora incluindo administração)
    total_row = admin_row + 2
    ws[f'A{total_row}'] = 'Total do Prédio (6 Apartamentos + Administração)'
    ws[f'B{total_row}'] = f"=SUM(B{start_row}:B{admin_row})"
    
    # Estilização especial para o total
    ws[f'A{total_row}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'B{total_row}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'A{total_row}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws[f'B{total_row}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws[f'B{total_row}'].number_format = 'R$ #,##0.00'
    ws[f'A{total_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{total_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[total_row].height = 35
    
    # Bordas especiais para o total
    border_thick = Border(
        left=Side(style='thick', color=COR_PRIMARIA),
        right=Side(style='thick', color=COR_PRIMARIA),
        top=Side(style='thick', color=COR_PRIMARIA),
        bottom=Side(style='thick', color=COR_PRIMARIA)
    )
    ws[f'A{total_row}'].border = border_thick
    ws[f'B{total_row}'].border = border_thick

    # Ajustes visuais
    ws.column_dimensions['A'].width = 40
    ws.column_dimensions['B'].width = 25
    
    # Alinhamento
    for row in ws.iter_rows():
        for cell in row:
            if cell.column == 1:  # Coluna A
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:  # Coluna B
                cell.alignment = Alignment(horizontal='right', vertical='center')

    # Direitos autorais no Resumo
    copyright_row = total_row + 3
    ws.merge_cells(f'A{copyright_row}:B{copyright_row}')
    ws[f'A{copyright_row}'] = '© 2025 WM Soluções em TI - Sistema de Gestão de Consumo Elétrico'
    ws[f'A{copyright_row}'].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws[f'A{copyright_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'A{copyright_row}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws.row_dimensions[copyright_row].height = 30
    
    # Bordas no copyright
    for col in ['A', 'B']:
        ws[f'{col}{copyright_row}'].border = Border(
            top=Side(style='thick', color=COR_PRIMARIA),
            bottom=Side(style='thick', color=COR_PRIMARIA),
            left=Side(style='thick', color=COR_PRIMARIA),
            right=Side(style='thick', color=COR_PRIMARIA)
        )

    # Ocultar linhas de grade
    ws.sheet_view.showGridLines = False

    return ws

def make_about_sheet(wb):
    # Criar aba Sobre
    ws = wb.create_sheet(title='ℹ️ Sobre')
    
    # Configurar dimensões das colunas
    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 60
    ws.column_dimensions['C'].width = 3
    
    # Fundo da página
    for row in range(1, 40):
        for col in ['A', 'B', 'C']:
            ws[f'{col}{row}'].fill = PatternFill(start_color="FAFBFC", end_color="FAFBFC", fill_type="solid")
    
    # Cabeçalho principal
    ws.merge_cells('B2:B4')
    ws['B2'] = 'WM Soluções em TI'
    ws['B2'].font = Font(name="Calibri", size=24, bold=True, color="FFFFFF")
    ws['B2'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws['B2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 20
    
    # Bordas no cabeçalho
    for row in [2, 3, 4]:
        ws[f'B{row}'].border = Border(
            left=Side(style='thick', color=COR_PRIMARIA),
            right=Side(style='thick', color=COR_PRIMARIA),
            top=Side(style='thick', color=COR_PRIMARIA),
            bottom=Side(style='thick', color=COR_PRIMARIA)
        )
    
    # Container principal para informações
    container_start = 6
    container_end = 28
    
    # Criar container com borda
    for row in range(container_start, container_end + 1):
        ws[f'B{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC") if row == container_start else Side(style='hair', color="EEEEEE"),
            bottom=Side(style='thin', color="CCCCCC") if row == container_end else Side(style='hair', color="EEEEEE")
        )
        if row % 2 == 0:
            ws[f'B{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        else:
            ws[f'B{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    
    # Informações da empresa
    info_start = 7
    company_info = [
        ('📧 Sistema:', 'Dashboard de Gestão de Consumo Elétrico'),
        ('🏢 Empresa:', 'WM Soluções em TI'),
        ('👨‍💻 Desenvolvedor:', 'Wagner Bomfim'),
        ('📱 WhatsApp:', '(19) 98181-8832'),
        ('📧 Email:', 'wagner@wmsolucoesemti.com.br'),
        ('� Data:', '2025'),
        ('⚡ Funcionalidade:', 'Controle automatizado de custos de energia elétrica'),
        ('🎯 Objetivo:', 'Facilitar a gestão e análise do consumo por apartamento'),
        ('💡 Tecnologia:', 'Microsoft Excel com automação Python (openpyxl)'),
        ('🔧 Recursos:', 'Dashboard interativo, KPIs, cálculos automáticos'),
        ('📊 Visualização:', 'Layout moderno inspirado em Power BI'),
    ]
    
    for idx, (label, value) in enumerate(company_info):
        row = info_start + idx
        ws[f'B{row}'] = f'  {label} {value}'
        
        if 'Sistema:' in label:
            ws[f'B{row}'].font = Font(name="Calibri", size=13, bold=True, color=COR_SECUNDARIA)
        elif 'Empresa:' in label:
            ws[f'B{row}'].font = Font(name="Calibri", size=13, bold=True, color=COR_PRIMARIA)
        elif 'Desenvolvedor:' in label or 'WhatsApp:' in label or 'Email:' in label:
            ws[f'B{row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
        else:
            ws[f'B{row}'].font = Font(name="Calibri", size=11)
        
        ws[f'B{row}'].alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[row].height = 22
    
    # Seção de instruções
    instructions_start = info_start + len(company_info) + 3
    
    # Cabeçalho das instruções
    ws[f'B{instructions_start}'] = '  📋 COMO USAR O SISTEMA'
    ws[f'B{instructions_start}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'B{instructions_start}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'B{instructions_start}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'B{instructions_start}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='hair', color="EEEEEE")
    )
    ws.row_dimensions[instructions_start].height = 25
    
    instructions = [
        '1️⃣ Acesse a aba "📋 Resumo" e preencha os valores fixos',
        '2️⃣ Em cada aba "Apt1" a "Apt6", informe apenas o consumo em kWh',
        '3️⃣ Visualize os resultados automaticamente no "📊 Dashboard"',
        '4️⃣ Analise KPIs, comparações e breakdown de custos',
        '5️⃣ Todos os cálculos são atualizados em tempo real',
    ]
    
    for idx, instruction in enumerate(instructions):
        row = instructions_start + 1 + idx
        ws[f'B{row}'] = f'    {instruction}'
        ws[f'B{row}'].font = Font(name="Calibri", size=11)
        ws[f'B{row}'].alignment = Alignment(horizontal='left', vertical='center')
        ws[f'B{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='hair', color="EEEEEE"),
            bottom=Side(style='thin', color="CCCCCC") if idx == len(instructions) - 1 else Side(style='hair', color="EEEEEE")
        )
        ws.row_dimensions[row].height = 22
        
        # Cores alternadas
        if idx % 2 == 0:
            ws[f'B{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        else:
            ws[f'B{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    
    # Copyright final
    copyright_row = instructions_start + len(instructions) + 3
    ws[f'B{copyright_row}'] = '© 2025 WM Soluções em TI - Todos os direitos reservados'
    ws[f'B{copyright_row}'].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws[f'B{copyright_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{copyright_row}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws[f'B{copyright_row}'].border = Border(
        left=Side(style='thick', color=COR_PRIMARIA),
        right=Side(style='thick', color=COR_PRIMARIA),
        top=Side(style='thick', color=COR_PRIMARIA),
        bottom=Side(style='thick', color=COR_PRIMARIA)
    )
    ws.row_dimensions[copyright_row].height = 35
    
    # Contato adicional
    contact_row = copyright_row + 2
    ws[f'B{contact_row}'] = '📱 WhatsApp: (19) 98181-8832 | 📧 wagner@wmsolucoesemti.com.br'
    ws[f'B{contact_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
    ws[f'B{contact_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{contact_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{contact_row}'].border = Border(
        left=Side(style='thin', color=COR_SECUNDARIA),
        right=Side(style='thin', color=COR_SECUNDARIA),
        top=Side(style='thin', color=COR_SECUNDARIA),
        bottom=Side(style='thin', color=COR_SECUNDARIA)
    )
    ws.row_dimensions[contact_row].height = 28
    
    # Proteger a planilha "Sobre" contra modificações
    ws.protection.sheet = True
    ws.protection.password = "WMSolucoes2025"  # Senha para desproteger se necessário
    ws.protection.formatCells = False  # Permitir formatação de células
    ws.protection.formatColumns = False  # Permitir formatação de colunas
    ws.protection.formatRows = False  # Permitir formatação de linhas
    ws.protection.insertColumns = False  # Bloquear inserção de colunas
    ws.protection.insertRows = False  # Bloquear inserção de linhas
    ws.protection.insertHyperlinks = False  # Bloquear inserção de hyperlinks
    ws.protection.deleteColumns = False  # Bloquear exclusão de colunas
    ws.protection.deleteRows = False  # Bloquear exclusão de linhas
    ws.protection.selectLockedCells = True  # Permitir seleção de células bloqueadas
    ws.protection.selectUnlockedCells = True  # Permitir seleção de células desbloqueadas
    ws.protection.sort = False  # Bloquear ordenação
    ws.protection.autoFilter = False  # Bloquear auto filtro
    ws.protection.pivotTables = False  # Bloquear tabelas dinâmicas
    ws.protection.objects = False  # Bloquear objetos
    ws.protection.scenarios = False  # Bloquear cenários
    
    # Ocultar linhas de grade
    ws.sheet_view.showGridLines = False
    
    return ws

def make_dashboard_sheet(wb, n_apts=6):
    # Criar aba Dashboard como primeira aba
    ws = wb.create_sheet(title='📊 Dashboard', index=0)
    
    # Fundo da página
    for row in range(1, 40):
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
            ws[f'{col}{row}'].fill = PatternFill(start_color="FAFBFC", end_color="FAFBFC", fill_type="solid")
    
    # Configurar dimensões das colunas para layout dashboard
    ws.column_dimensions['A'].width = 2   # Margem esquerda
    ws.column_dimensions['B'].width = 25  # Indicadores
    ws.column_dimensions['C'].width = 25  # Indicadores
    ws.column_dimensions['D'].width = 25  # Indicadores
    ws.column_dimensions['E'].width = 25  # Indicadores
    ws.column_dimensions['F'].width = 25  # Indicadores
    ws.column_dimensions['G'].width = 2   # Margem direita
    
    # Cabeçalho principal do dashboard
    ws.merge_cells('B1:F3')
    ws['B1'] = '⚡ DASHBOARD DE CONSUMO ELÉTRICO - PRÉDIO 43'
    ws['B1'].font = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    ws['B1'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 25
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 25
    
    # Aplicar bordas no cabeçalho
    for row in range(1, 4):
        for col in ['B', 'C', 'D', 'E', 'F']:
            ws[f'{col}{row}'].border = Border(
                left=Side(style='thick', color=COR_PRIMARIA),
                right=Side(style='thick', color=COR_PRIMARIA),
                top=Side(style='thick', color=COR_PRIMARIA),
                bottom=Side(style='thick', color=COR_PRIMARIA)
            )

    # Seção KPIs principais (linha 5-8)
    kpi_row = 6
    ws.merge_cells(f'B{kpi_row-1}:F{kpi_row-1}')
    ws[f'B{kpi_row-1}'] = '📈 INDICADORES PRINCIPAIS'
    ws[f'B{kpi_row-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'B{kpi_row-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'B{kpi_row-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[kpi_row-1].height = 30
    
    # Aplicar bordas no título dos KPIs
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws[f'{col}{kpi_row-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # KPI 1: Total do Prédio
    ws.merge_cells(f'B{kpi_row}:C{kpi_row+1}')
    ws[f'B{kpi_row}'] = '💰 TOTAL GERAL'
    ws[f'B{kpi_row}'].font = Font(name="Calibri", size=13, bold=True, color=COR_PRIMARIA)
    ws[f'B{kpi_row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    ws[f'B{kpi_row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'B{kpi_row+2}'] = '=\'📋 Resumo\'!B28'  # Referência ao total do prédio (agora com administração)
    ws[f'B{kpi_row+2}'].font = Font(name="Calibri", size=18, bold=True, color=COR_PRIMARIA)
    ws[f'B{kpi_row+2}'].number_format = 'R$ #,##0.00'
    ws[f'B{kpi_row+2}'].alignment = Alignment(horizontal='center')
    ws[f'B{kpi_row+2}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # KPI 2: Maior Consumidor
    ws.merge_cells(f'D{kpi_row}:E{kpi_row+1}')
    ws[f'D{kpi_row}'] = '🔝 MAIOR CONSUMO'
    ws[f'D{kpi_row}'].font = Font(name="Calibri", size=13, bold=True, color=COR_SECUNDARIA)
    ws[f'D{kpi_row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    ws[f'D{kpi_row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'D{kpi_row+2}'] = '=MAX(\'📋 Resumo\'!B20:B26)'  # Agora incluindo administração
    ws[f'D{kpi_row+2}'].font = Font(name="Calibri", size=18, bold=True, color=COR_SECUNDARIA)
    ws[f'D{kpi_row+2}'].number_format = 'R$ #,##0.00'
    ws[f'D{kpi_row+2}'].alignment = Alignment(horizontal='center')
    ws[f'D{kpi_row+2}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # Aplicar bordas nos KPIs
    for row in range(kpi_row, kpi_row+3):
        for col in ['B', 'C', 'D', 'E']:
            ws[f'{col}{row}'].border = Border(
                left=Side(style='thin', color="CCCCCC"),
                right=Side(style='thin', color="CCCCCC"),
                top=Side(style='thin', color="CCCCCC"),
                bottom=Side(style='thin', color="CCCCCC")
            )

    # Seção de gráfico de consumo por apartamento (linha 11-20)
    chart_start = 11
    ws.merge_cells(f'B{chart_start-1}:C{chart_start-1}')
    ws[f'B{chart_start-1}'] = '📊 CONSUMO POR APARTAMENTO'
    ws[f'B{chart_start-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'B{chart_start-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'B{chart_start-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[chart_start-1].height = 30
    
    # Aplicar bordas no título da seção
    for col in ['B', 'C']:
        ws[f'{col}{chart_start-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Criar dados para o gráfico
    ws[f'B{chart_start}'] = 'Apartamento'
    ws[f'C{chart_start}'] = 'Valor (R$)'
    
    # Cabeçalhos do gráfico
    ws[f'B{chart_start}'].font = Font(name="Calibri", size=12, bold=True, color=COR_PRIMARIA)
    ws[f'C{chart_start}'].font = Font(name="Calibri", size=12, bold=True, color=COR_PRIMARIA)
    ws[f'B{chart_start}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    ws[f'C{chart_start}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    ws[f'B{chart_start}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    ws[f'C{chart_start}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    
    # Dados dos apartamentos
    for i in range(1, n_apts+1):
        row = chart_start + i
        ws[f'B{row}'] = f'Apt {i}'
        ws[f'C{row}'] = f'=\'📋 Resumo\'!B{19+i}'  # Referência correta: Apt1=B20, Apt2=B21, etc.
        ws[f'C{row}'].number_format = 'R$ #,##0.00'
        
        # Estilização alternada
        if i % 2 == 0:
            ws[f'B{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws[f'C{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        else:
            ws[f'B{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
            ws[f'C{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        
        # Bordas
        ws[f'B{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'C{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Adicionar linha da Administração no dashboard
    admin_dashboard_row = chart_start + n_apts + 1
    ws[f'B{admin_dashboard_row}'] = 'Administração'
    ws[f'C{admin_dashboard_row}'] = f'=\'📋 Resumo\'!B{19+n_apts+1}'  # Referência ao total da administração
    ws[f'C{admin_dashboard_row}'].number_format = 'R$ #,##0.00'
    
    # Estilização da administração
    ws[f'B{admin_dashboard_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'C{admin_dashboard_row}'].fill = PatternFill(start_color="E8F5E8", end_color="E8F5E8", fill_type="solid")
    ws[f'B{admin_dashboard_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
    ws[f'C{admin_dashboard_row}'].font = Font(name="Calibri", size=11, bold=True, color=COR_SECUNDARIA)
    
    # Bordas da administração
    ws[f'B{admin_dashboard_row}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    ws[f'C{admin_dashboard_row}'].border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    
    # Seção de breakdown de custos (linha 25-35)
    breakdown_start = 25
    ws.merge_cells(f'B{breakdown_start-1}:C{breakdown_start-1}')
    ws[f'B{breakdown_start-1}'] = '💡 BREAKDOWN DE CUSTOS'
    ws[f'B{breakdown_start-1}'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws[f'B{breakdown_start-1}'].fill = PatternFill(start_color=COR_SECUNDARIA, end_color=COR_SECUNDARIA, fill_type="solid")
    ws[f'B{breakdown_start-1}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[breakdown_start-1].height = 30
    
    # Aplicar bordas no título da seção
    for col in ['B', 'C']:
        ws[f'{col}{breakdown_start-1}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Criar tabela de breakdown
    breakdown_items = [
        ('📊 Componente', '💰 Valor Total'),
        ('TUSD Total', '=SUM(Apt1!B8,Apt2!B8,Apt3!B8,Apt4!B8,Apt5!B8,Apt6!B8)+(\'📋 Resumo\'!B17*\'📋 Resumo\'!B6)'),
        ('TE Total', '=SUM(Apt1!B9,Apt2!B9,Apt3!B9,Apt4!B9,Apt5!B9,Apt6!B9)+(\'📋 Resumo\'!B17*\'📋 Resumo\'!B7)'),
        ('Bandeira', '=\'📋 Resumo\'!B8'),
        ('Juros de Mora', '=\'📋 Resumo\'!B9'),
        ('Multa por Atraso', '=\'📋 Resumo\'!B10'),
        ('Atualização Monetária', '=\'📋 Resumo\'!B11'),
        ('Contribuição Custeio', '=\'📋 Resumo\'!B12'),
    ]
    
    for idx, (item, value) in enumerate(breakdown_items):
        row = breakdown_start + idx
        ws[f'B{row}'] = item
        ws[f'C{row}'] = value
        
        if idx == 0:  # Cabeçalho
            ws[f'B{row}'].font = Font(name="Calibri", size=12, bold=True, color=COR_PRIMARIA)
            ws[f'C{row}'].font = Font(name="Calibri", size=12, bold=True, color=COR_PRIMARIA)
            ws[f'B{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
            ws[f'C{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        else:
            ws[f'B{row}'].font = Font(name="Calibri", size=11)
            ws[f'C{row}'].font = Font(name="Calibri", size=11)
            ws[f'C{row}'].number_format = 'R$ #,##0.00'
            
            # Cores alternadas
            if idx % 2 == 0:
                ws[f'B{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
                ws[f'C{row}'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            else:
                ws[f'B{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
                ws[f'C{row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        
        # Bordas
        ws[f'B{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
        ws[f'C{row}'].border = Border(
            left=Side(style='thin', color="CCCCCC"),
            right=Side(style='thin', color="CCCCCC"),
            top=Side(style='thin', color="CCCCCC"),
            bottom=Side(style='thin', color="CCCCCC")
        )
    
    # Rodapé com informações e direitos autorais
    footer_row = 38
    ws.merge_cells(f'B{footer_row}:F{footer_row}')
    ws[f'B{footer_row}'] = f'📅 Dashboard atualizado automaticamente • Prédio 43 • {n_apts} apartamentos + administração'
    ws[f'B{footer_row}'].font = Font(name="Calibri", size=10, italic=True, color="666666")
    ws[f'B{footer_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{footer_row}'].fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    ws.row_dimensions[footer_row].height = 25
    
    # Direitos autorais
    copyright_row = 40
    ws.merge_cells(f'B{copyright_row}:F{copyright_row}')
    ws[f'B{copyright_row}'] = '© 2025 WM Soluções em TI - Todos os direitos reservados'
    ws[f'B{copyright_row}'].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws[f'B{copyright_row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'B{copyright_row}'].fill = PatternFill(start_color=COR_PRIMARIA, end_color=COR_PRIMARIA, fill_type="solid")
    ws.row_dimensions[copyright_row].height = 30
    
    # Bordas no copyright
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws[f'{col}{copyright_row}'].border = Border(
            top=Side(style='thick', color=COR_PRIMARIA),
            bottom=Side(style='thick', color=COR_PRIMARIA),
            left=Side(style='thick', color=COR_PRIMARIA),
            right=Side(style='thick', color=COR_PRIMARIA)
        )
    
    # Ocultar linhas de grade
    ws.sheet_view.showGridLines = False
    
    return ws
    ws[f'B{total_row}'].font = Font(bold=True)

    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 20
    return ws


def main():
    wb = Workbook()
    # remover sheet padrão criada
    default = wb.active
    wb.remove(default)

    # criar dashboard primeiro
    make_dashboard_sheet(wb, 6)

    # criar folhas dos apartamentos
    for i in range(1,7):
        make_apartment_sheet(wb, i)

    # criar resumo
    make_summary_sheet(wb, 6)

    # criar aba sobre
    make_about_sheet(wb)

    # garantir pasta existe
    out_dir = os.path.dirname(OUT_FILE)
    if not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    wb.save(OUT_FILE)
    print(f"Arquivo gerado: {OUT_FILE}")

if __name__ == '__main__':
    main()
