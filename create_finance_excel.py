"""
Elite Personal Finance Excel Template Generator
Creates a professional, visually stunning Excel workbook for personal finance management.
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, Fill, PatternFill, Border, Side, Alignment, 
    NamedStyle, Color, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import (
    BarChart, PieChart, LineChart, AreaChart, Reference
)
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime, timedelta
import random

# ============================================================================
# COLOR PALETTE - Modern, Elegant, Professional
# ============================================================================
COLORS = {
    'primary_dark': '1E3A5F',      # Deep Navy Blue
    'primary_medium': '2C5F8D',    # Medium Blue
    'primary_light': '4A90C7',     # Light Blue
    'accent_green': '27AE60',      # Success Green
    'accent_red': 'E74C3C',        # Alert Red
    'accent_orange': 'F39C12',     # Warning Orange
    'accent_purple': '8E44AD',     # Investment Purple
    'neutral_dark': '2C3E50',      # Dark Gray
    'neutral_medium': '7F8C8D',    # Medium Gray
    'neutral_light': 'ECF0F1',     # Light Gray
    'white': 'FFFFFF',
    'background': 'F8F9FA',
}

# ============================================================================
# STYLE DEFINITIONS
# ============================================================================
def create_border(top=False, bottom=False, left=False, right=False, all=False, color='2C3E50'):
    """Create consistent borders"""
    side = Side(style='thin', color=color)
    if all:
        return Border(top=side, bottom=side, left=side, right=side)
    return Border(
        top=side if top else None,
        bottom=side if bottom else None,
        left=side if left else None,
        right=side if right else None
    )

def create_font(size=11, bold=False, italic=False, color='2C3E50', name='Calibri'):
    """Create consistent fonts"""
    return Font(name=name, size=size, bold=bold, italic=italic, color=color)

def create_alignment(horizontal='left', vertical='center', wrap=False, text_rotation=0):
    """Create consistent alignments"""
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap, text_rotation=text_rotation)

# ============================================================================
# MAIN WORKBOOK CREATION
# ============================================================================
def create_finance_workbook():
    wb = Workbook()
    wb.title = "Finance Master Pro"
    
    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']
    
    # Create all sheets
    create_dashboard_sheet(wb)
    create_transactions_sheet(wb)
    create_budget_sheet(wb)
    create_savings_sheet(wb)
    create_investments_sheet(wb)
    create_debts_sheet(wb)
    create_goals_sheet(wb)
    create_settings_sheet(wb)
    
    # Save the workbook
    filename = "/workspace/Finance_Master_Pro.xlsx"
    wb.save(filename)
    print(f"✅ Excel file created successfully: {filename}")
    return filename

# ============================================================================
# DASHBOARD SHEET - The Command Center
# ============================================================================
def create_dashboard_sheet(wb):
    ws = wb.create_sheet("📊 Dashboard")
    ws.sheet_view.showGridLines = False
    
    # Set column widths
    for col in range(1, 16):
        ws.column_dimensions[get_column_letter(col)].width = 12
    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 25
    
    # Background fill
    bg_fill = PatternFill(start_color=COLORS['background'], end_color=COLORS['background'], fill_type='solid')
    
    # Header Section
    header_fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header_font = create_font(size=24, bold=True, color='FFFFFF')
    header_align = create_alignment(horizontal='center', vertical='center')
    
    # Title
    ws.merge_cells('C1:M1')
    cell = ws['C1']
    cell.value = "💰 FINANCE MASTER PRO - Dashboard Ejecutivo"
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_align
    cell.border = create_border(bottom=True, color='FFFFFF')
    
    # Date Range
    ws.merge_cells('C2:M2')
    cell = ws['C2']
    cell.value = f"Actualizado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    cell.font = create_font(size=10, color='FFFFFF', italic=True)
    cell.fill = header_fill
    cell.alignment = header_align
    
    # KPI Cards Row
    kpi_positions = [
        ('C4', 'E6', '💵 Total Activos', '=SUM(Inversiones!D:D)+SUM(Ahorros!C:C)', COLORS['primary_medium']),
        ('G4', 'I6', '📈 Ingresos Mes', '=SUMIFS(Transacciones!D:D, Transacciones!C:C, "Ingreso", Transacciones!B:B, ">="&EOMONTH(TODAY(),-1)+1)', COLORS['accent_green']),
        ('K4', 'M6', '📉 Gastos Mes', '=SUMIFS(Transacciones!D:D, Transacciones!C:C, "Gasto", Transacciones!B:B, ">="&EOMONTH(TODAY(),-1)+1)', COLORS['accent_red']),
        ('C8', 'E10', '💎 Patrimonio Neto', '=SUM(Inversiones!D:D)+SUM(Ahorros!C:C)-SUM(Deudas!E:E)', COLORS['accent_purple']),
        ('G8', 'I10', '🎯 Ahorro Mensual', '=(G5-I5)/G5*100', COLORS['accent_orange']),
        ('K8', 'M10', '📊 Presupuesto Restante', '=SUM(Presupuesto!D:D)-SUMIFS(Transacciones!D:D, Transacciones!C:C, "Gasto", Transacciones!B:B, ">="&EOMONTH(TODAY(),-1)+1)', COLORS['primary_light']),
    ]
    
    for start, end, title, formula, color in kpi_positions:
        # Card background
        ws.merge_cells(f'{start}:{end}')
        cell = ws[start]
        cell.value = f"{title}\n\n{formula}"
        cell.font = create_font(size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', vertical='center', wrap=True)
        cell.border = create_border(bottom=True, right=True, left=True, top=True)
    
    # Charts Section
    # Income vs Expense Chart
    chart1 = BarChart()
    chart1.type = "col"
    chart1.style = 10
    chart1.title = "📊 Ingresos vs Gastos (Últimos 6 Meses)"
    chart1.y_axis.title = 'Monto ($)'
    chart1.x_axis.title = 'Mes'
    
    # Placeholder data references (will be populated with real data)
    data_ref1 = Reference(ws, min_col=3, min_row=15, max_row=20, max_col=4)
    cats_ref1 = Reference(ws, min_col=2, min_row=15, max_row=20)
    chart1.add_data(data_ref1, titles_from_data=True)
    chart1.set_categories(cats_ref1)
    chart1.shape = 4
    ws.add_chart(chart1, "C22")
    
    # Expense Categories Pie Chart
    chart2 = PieChart()
    chart2.title = "🥧 Distribución de Gastos por Categoría"
    chart2.style = 10
    chart2.height = 5
    chart2.width = 8
    
    data_ref2 = Reference(ws, min_col=3, min_row=25, max_row=35, max_col=3)
    cats_ref2 = Reference(ws, min_col=2, min_row=25, max_row=35)
    chart2.add_data(data_ref2, titles_from_data=False)
    chart2.set_categories(cats_ref2)
    chart2.dataLabels = DataLabelList()
    chart2.dataLabels.showPercent = True
    chart2.dataLabels.showCatName = True
    ws.add_chart(chart2, "K22")
    
    # Net Worth Trend Line Chart
    chart3 = LineChart()
    chart3.title = "📈 Evolución del Patrimonio Neto"
    chart3.style = 13
    chart3.y_axis.title = 'Patrimonio ($)'
    chart3.x_axis.title = 'Tiempo'
    
    data_ref3 = Reference(ws, min_col=3, min_row=38, max_row=49, max_col=3)
    cats_ref3 = Reference(ws, min_col=2, min_row=38, max_row=49)
    chart3.add_data(data_ref3, titles_from_data=True)
    chart3.set_categories(cats_ref3)
    ws.add_chart(chart3, "C45")
    
    # Quick Stats Table
    stats_headers = ['Métrica', 'Valor Actual', 'Meta', 'Estado']
    stats_data = [
        ['Tasa de Ahorro', '25%', '30%', '⚠️ En Progreso'],
        ['Deuda/Ingreso', '15%', '<20%', '✅ Excelente'],
        ['Fondo Emergencia', '6 meses', '6 meses', '✅ Completado'],
        ['Retiro Ahorrado', '$125,000', '$500,000', '📈 En Camino'],
        ['Puntaje Crédito', '750', '>700', '✅ Excelente'],
    ]
    
    for col, header in enumerate(stats_headers, start=15):
        cell = ws.cell(row=15, column=col, value=header)
        cell.font = create_font(size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(all=True)
    
    for row_idx, row_data in enumerate(stats_data, start=16):
        for col_idx, value in enumerate(row_data, start=15):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.fill = PatternFill(start_color=COLORS['neutral_light'], end_color=COLORS['neutral_light'], fill_type='solid')
            cell.alignment = create_alignment(horizontal='center')
            cell.border = create_border(all=True)
    
    # Conditional formatting hints
    ws['O1'] = "Legend:"
    ws['O2'] = "✅ Meta Cumplida"
    ws['O3'] = "⚠️ En Progreso"
    ws['O4'] = "❌ Requiere Atención"
    ws['O5'] = "📈 Creciendo"
    
    ws.column_dimensions['O'].width = 20

# ============================================================================
# TRANSACTIONS SHEET - Core Data Entry
# ============================================================================
def create_transactions_sheet(wb):
    ws = wb.create_sheet("💳 Transacciones")
    
    # Headers
    headers = [
        'ID', 'Fecha', 'Tipo', 'Categoría', 'Subcategoría', 
        'Descripción', 'Monto', 'Método Pago', 'Cuenta', 
        'Etiquetas', 'Notas', 'Recurrente', 'Comprobante'
    ]
    
    header_fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header_font = create_font(size=11, bold=True, color='FFFFFF')
    header_align = create_alignment(horizontal='center', vertical='center', wrap=True)
    
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = create_border(bottom=True, color='FFFFFF')
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    ws.column_dimensions['F'].width = 30
    ws.column_dimensions['J'].width = 20
    ws.column_dimensions['K'].width = 25
    
    # Sample data
    sample_data = [
        [1, '2025-01-15', 'Ingreso', 'Salario', 'Sueldo Base', 'Pago nómina enero', 5000, 'Transferencia', 'Banco Principal', 'Fijo', '', 'Sí', ''],
        [2, '2025-01-16', 'Gasto', 'Vivienda', 'Alquiler', 'Renta enero', 1200, 'Débito', 'Banco Principal', 'Fijo', '', 'Sí', ''],
        [3, '2025-01-17', 'Gasto', 'Alimentación', 'Supermercado', 'Compra semanal', 150, 'Tarjeta Crédito', 'Tarjeta Oro', 'Variable', '', 'No', ''],
        [4, '2025-01-18', 'Gasto', 'Transporte', 'Gasolina', 'Tanque completo', 60, 'Tarjeta Crédito', 'Tarjeta Oro', 'Variable', '', 'No', ''],
        [5, '2025-01-19', 'Gasto', 'Servicios', 'Electricidad', 'Recibo luz', 85, 'Débito', 'Banco Principal', 'Fijo', '', 'Sí', ''],
        [6, '2025-01-20', 'Ingreso', 'Inversión', 'Dividendos', 'Dividendos acciones', 200, 'Transferencia', 'Broker', 'Variable', '', 'No', ''],
        [7, '2025-01-21', 'Gasto', 'Ocio', 'Restaurante', 'Cena con amigos', 75, 'Tarjeta Crédito', 'Tarjeta Oro', 'Variable', 'Social', '', 'No', ''],
        [8, '2025-01-22', 'Gasto', 'Salud', 'Farmacia', 'Medicamentos', 45, 'Efectivo', 'Efectivo', 'Variable', '', 'No', ''],
        [9, '2025-01-23', 'Gasto', 'Educación', 'Cursos', 'Curso online', 100, 'Tarjeta Crédito', 'Tarjeta Oro', 'Variable', 'Desarrollo', '', 'No', ''],
        [10, '2025-01-24', 'Ahorro', 'Ahorro', 'Fondo Emergencia', 'Transferencia automática', 500, 'Transferencia', 'Banco Principal', 'Fijo', '', 'Sí', ''],
    ]
    
    for row_idx, row_data in enumerate(sample_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='left' if col_idx in [6, 10, 11] else 'center')
            cell.border = create_border(bottom=True)
            
            # Color coding for amounts
            if col_idx == 7:
                if row_data[2] == 'Ingreso':
                    cell.font = create_font(size=10, bold=True, color=COLORS['accent_green'])
                elif row_data[2] == 'Gasto':
                    cell.font = create_font(size=10, bold=True, color=COLORS['accent_red'])
                elif row_data[2] == 'Ahorro':
                    cell.font = create_font(size=10, bold=True, color=COLORS['primary_light'])
    
    # Create table
    table = Table(displayName="TablaTransacciones", ref=f"A1:M{len(sample_data)+1}")
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    table.tableStyleInfo = style
    ws.add_table(table)
    
    # Freeze panes
    ws.freeze_panes = 'A2'

# ============================================================================
# BUDGET SHEET - Planning & Control
# ============================================================================
def create_budget_sheet(wb):
    ws = wb.create_sheet("📋 Presupuesto")
    
    # Headers
    headers = ['Categoría', 'Subcategoría', 'Presupuesto Mensual', 'Gastado', 'Restante', '% Utilizado', 'Estado', 'Tendencia']
    
    header_fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
    header_font = create_font(size=11, bold=True, color='FFFFFF')
    header_align = create_alignment(horizontal='center', vertical='center')
    
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = create_border(bottom=True, color='FFFFFF')
        ws.column_dimensions[get_column_letter(col)].width = 18
    
    # Budget categories data
    budget_data = [
        ['Vivienda', 'Alquiler/Hipoteca', 1200, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A2)', '=C2-D2', '=D2/C2*100', '=IF(F2<=80,"✅ OK",IF(F2<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Vivienda', 'Servicios Básicos', 200, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A2)', '=C3-D3', '=D3/C3*100', '=IF(F3<=80,"✅ OK",IF(F3<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Alimentación', 'Supermercado', 400, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A4)', '=C4-D4', '=D4/C4*100', '=IF(F4<=80,"✅ OK",IF(F4<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Alimentación', 'Restaurantes', 150, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A5)', '=C5-D5', '=D5/C5*100', '=IF(F5<=80,"✅ OK",IF(F5<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Transporte', 'Gasolina', 150, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A6)', '=C6-D6', '=D6/C6*100', '=IF(F6<=80,"✅ OK",IF(F6<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Transporte', 'Mantenimiento', 100, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A7)', '=C7-D7', '=D7/C7*100', '=IF(F7<=80,"✅ OK",IF(F7<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Salud', 'Seguros', 200, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A8)', '=C8-D8', '=D8/C8*100', '=IF(F8<=80,"✅ OK",IF(F8<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Salud', 'Gastos Médicos', 100, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A9)', '=C9-D9', '=D9/C9*100', '=IF(F9<=80,"✅ OK",IF(F9<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Ocio', 'Entretenimiento', 200, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A10)', '=C10-D10', '=D10/C10*100', '=IF(F10<=80,"✅ OK",IF(F10<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Educación', 'Cursos/Formación', 150, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A11)', '=C11-D11', '=D11/C11*100', '=IF(F11<=80,"✅ OK",IF(F11<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Personal', 'Ropa/Cuidado', 100, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A12)', '=C12-D12', '=D12/C12*100', '=IF(F12<=80,"✅ OK",IF(F12<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['Otros', 'Imprevistos', 200, '=SUMIFS(Transacciones!G:G, Transacciones!D:D, A13)', '=C13-D13', '=D13/C13*100', '=IF(F13<=80,"✅ OK",IF(F13<=100,"⚠️ Aviso","❌ Excedido"))', ''],
        ['TOTAL', '', '=SUM(C2:C13)', '=SUM(D2:D13)', '=SUM(E2:E13)', '=D14/C14*100', '', ''],
    ]
    
    for row_idx, row_data in enumerate(budget_data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center' if col_idx in [3,4,5,6] else 'left')
            cell.border = create_border(bottom=True)
            
            # Format percentages
            if col_idx == 6:
                cell.number_format = '0.0%'
            
            # Format currency
            if col_idx in [3, 4, 5]:
                cell.number_format = '$#,##0.00'
    
    # Summary section
    ws.merge_cells('H1:I1')
    ws['H1'] = "📊 Resumen Presupuestal"
    ws['H1'].font = create_font(size=14, bold=True, color=COLORS['primary_dark'])
    ws['H1'].alignment = create_alignment(horizontal='center')
    
    summary_data = [
        ['Presupuesto Total', '=C14'],
        ['Gastado Total', '=D14'],
        ['Disponible', '=E14'],
        ['% Ejecución', '=F14'],
        ['Categorías Excedidas', '=COUNTIF(G2:G13,"❌ Excedido")'],
        ['Categorías OK', '=COUNTIF(G2:G13,"✅ OK")'],
    ]
    
    for row_idx, (label, formula) in enumerate(summary_data, start=2):
        ws[f'H{row_idx+1}'] = label
        ws[f'I{row_idx+1}'] = formula
        ws[f'H{row_idx+1}'].font = create_font(size=10, bold=True)
        ws[f'I{row_idx+1}'].number_format = '$#,##0.00' if row_idx < 4 else '0'
    
    ws.column_dimensions['H'].width = 20
    ws.column_dimensions['I'].width = 15

# ============================================================================
# SAVINGS SHEET - Emergency Fund & Goals
# ============================================================================
def create_savings_sheet(wb):
    ws = wb.create_sheet("💎 Ahorros")
    
    # Header
    ws.merge_cells('A1:H1')
    header = ws['A1']
    header.value = "🏦 Fondo de Emergencia y Metas de Ahorro"
    header.font = create_font(size=16, bold=True, color='FFFFFF')
    header.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header.alignment = create_alignment(horizontal='center')
    header.border = create_border(bottom=True, color='FFFFFF')
    
    # Emergency Fund Section
    ws.merge_cells('A3:D3')
    ef_header = ws['A3']
    ef_header.value = "🛡️ Fondo de Emergencia"
    ef_header.font = create_font(size=14, bold=True, color=COLORS['accent_green'])
    ef_header.alignment = create_alignment(horizontal='left')
    
    ef_headers = ['Cuenta', 'Saldo Actual', 'Meta', '% Completado', 'Meses Cubiertos', 'Estado']
    for col, h in enumerate(ef_headers, start=1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = create_font(size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(bottom=True)
    
    ef_data = [
        ['Banco Principal - Emergencia', 15000, '=6*B12', '=B5/C5*100', '=B5/(B12*0.6)', '=IF(E5>=6,"✅ Completo",IF(E5>=3,"📈 En Camino","⚠️ Insuficiente"))'],
        ['Banco Secundario', 5000, 0, '=IF(C6>0,B6/C6*100,0)', 0, ''],
        ['TOTAL FONDO EMERGENCIA', '=SUM(B5:B6)', '=SUM(C5:C6)', '=B7/C7*100', '=E5+E6', ''],
    ]
    
    for row_idx, row_data in enumerate(ef_data, start=5):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10, bold=(row_idx==7))
            cell.alignment = create_alignment(horizontal='center')
            cell.border = create_border(bottom=True)
            if col_idx in [2, 3, 5]:
                cell.number_format = '$#,##0.00'
            if col_idx in [4, 5]:
                cell.number_format = '0.0%'
    
    # Monthly Expenses Calculation (for reference)
    ws['B12'] = '=SUMIFS(Transacciones!G:G, Transacciones!C:C, "Gasto", Transacciones!B:B, ">="&EOMONTH(TODAY(),-1)+1)/12'
    ws['B12'].number_format = '$#,##0.00'
    ws['A12'] = 'Gasto Mensual Promedio:'
    ws['A12'].font = create_font(size=10, italic=True, color=COLORS['neutral_medium'])
    
    # Savings Goals Section
    ws.merge_cells('A15:H15')
    goals_header = ws['A15']
    goals_header.value = "🎯 Metas de Ahorro"
    goals_header.font = create_font(size=14, bold=True, color=COLORS['accent_purple'])
    goals_header.alignment = create_alignment(horizontal='left')
    
    goals_headers = ['Meta', 'Prioridad', 'Fecha Objetivo', 'Monto Meta', 'Ahorrado', '% Completado', 'Monto Restante', 'Estado']
    for col, h in enumerate(goals_headers, start=1):
        cell = ws.cell(row=16, column=col, value=h)
        cell.font = create_font(size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['accent_purple'], end_color=COLORS['accent_purple'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(bottom=True)
    
    goals_data = [
        ['Viaje Europa', 'Alta', '2025-12-31', 8000, 3500, '=E17/D17*100', '=D17-E17', '=IF(F17>=0.8,"✅ Cerca",IF(F17>=0.5,"📈 Mitad","⚠️ Inicio"))'],
        ['Auto Nuevo', 'Media', '2026-06-30', 25000, 8000, '=E18/D18*100', '=D18-E18', '=IF(F18>=0.8,"✅ Cerca",IF(F18>=0.5,"📈 Mitad","⚠️ Inicio"))'],
        ['Enganche Casa', 'Alta', '2027-12-31', 50000, 15000, '=E19/D19*100', '=D19-E19', '=IF(F19>=0.8,"✅ Cerca",IF(F19>=0.5,"📈 Mitad","⚠️ Inicio"))'],
        ['MacBook Pro', 'Baja', '2025-06-30', 3000, 1200, '=E20/D20*100', '=D20-E20', '=IF(F20>=0.8,"✅ Cerca",IF(F20>=0.5,"📈 Mitad","⚠️ Inicio"))'],
        ['TOTAL METAS', '', '', '=SUM(D17:D20)', '=SUM(E17:E20)', '=E21/D21*100', '=SUM(G17:G20)', ''],
    ]
    
    for row_idx, row_data in enumerate(goals_data, start=17):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10, bold=(row_idx==21))
            cell.alignment = create_alignment(horizontal='center' if col_idx in [4,5,6,7] else 'left')
            cell.border = create_border(bottom=True)
            if col_idx in [5, 6, 7]:
                cell.number_format = '$#,##0.00'
            if col_idx == 6:
                cell.number_format = '0.0%'
    
    # Progress visualization
    ws.merge_cells('A23:H23')
    ws['A23'] = "📊 Visualización de Progreso"
    ws['A23'].font = create_font(size=14, bold=True, color=COLORS['primary_dark'])
    ws['A23'].alignment = create_alignment(horizontal='left')
    
    # Create progress bars using conditional formatting simulation
    for idx, goal in enumerate(['Viaje Europa', 'Auto Nuevo', 'Enganche Casa', 'MacBook Pro'], start=24):
        ws[f'A{idx}'] = goal
        ws[f'A{idx}'].font = create_font(size=10)
        ws[f'A{idx}'].alignment = create_alignment(horizontal='left')
        
        # Progress bar simulation with repeated characters
        ws[f'B{idx}'] = '=REPT("█",INT(E' + str(idx-7) + '/D' + str(idx-7) + '*10))&REPT("░",10-INT(E' + str(idx-7) + '/D' + str(idx-7) + '*10))'
        ws[f'B{idx}'].font = create_font(size=11, color=COLORS['accent_green'])
        ws[f'B{idx}'].alignment = create_alignment(horizontal='left')
        ws.column_dimensions['B'].width = 25

# ============================================================================
# INVESTMENTS SHEET - Portfolio Tracking
# ============================================================================
def create_investments_sheet(wb):
    ws = wb.create_sheet("📈 Inversiones")
    
    # Header
    ws.merge_cells('A1:J1')
    header = ws['A1']
    header.value = "💼 Portafolio de Inversiones"
    header.font = create_font(size=16, bold=True, color='FFFFFF')
    header.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header.alignment = create_alignment(horizontal='center')
    header.border = create_border(bottom=True, color='FFFFFF')
    
    # Portfolio Summary
    ws.merge_cells('A3:J3')
    summary = ws['A3']
    summary.value = "📊 Resumen del Portafolio"
    summary.font = create_font(size=14, bold=True, color=COLORS['accent_purple'])
    summary.alignment = create_alignment(horizontal='left')
    
    summary_headers = [
        'Activo', 'Tipo', 'Ticker/Símbolo', 'Cantidad', 
        'Precio Compra', 'Precio Actual', 'Valor Total', 
        'Ganancia/Pérdida', '% Rendimiento', 'Peso %'
    ]
    
    for col, h in enumerate(summary_headers, start=1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', wrap=True)
        cell.border = create_border(bottom=True)
        ws.column_dimensions[get_column_letter(col)].width = 14
    
    investment_data = [
        ['ETF S&P 500', 'Acciones', 'VOO', 50, 380, 450, '=D5*F5', '=G5-(D5*E5)', '=(F5-E5)/E5*100', '=G5/$G$15*100'],
        ['ETF Mercados Emergentes', 'Acciones', 'VWO', 100, 42, 45, '=D6*F6', '=G6-(D6*E6)', '=(F6-E6)/E6*100', '=G6/$G$15*100'],
        ['Bonos del Tesoro', 'Bonos', 'TLT', 80, 95, 98, '=D7*F7', '=G7-(D7*E7)', '=(F7-E7)/E7*100', '=G7/$G$15*100'],
        ['Bitcoin', 'Cripto', 'BTC', 0.5, 42000, 52000, '=D8*F8', '=G8-(D8*E8)', '=(F8-E8)/E8*100', '=G8/$G$15*100'],
        ['Ethereum', 'Cripto', 'ETH', 5, 2200, 2800, '=D9*F9', '=G9-(D9*E9)', '=(F9-E9)/E9*100', '=G9/$G$15*100'],
        ['Fondo Bienes Raíces', 'REIT', 'VNQ', 60, 85, 90, '=D10*F10', '=G10-(D10*E10)', '=(F10-E10)/E10*100', '=G10/$G$15*100'],
        ['Acciones Tecnológicas', 'Acciones', 'AAPL', 30, 175, 195, '=D11*F11', '=G11-(D11*E11)', '=(F11-E11)/E11*100', '=G11/$G$15*100'],
        ['Acciones Tecnológicas', 'Acciones', 'MSFT', 25, 350, 420, '=D12*F12', '=G12-(D12*E12)', '=(F12-E12)/E12*100', '=G12/$G$15*100'],
        ['Oro', 'Commodities', 'GLD', 40, 175, 190, '=D13*F13', '=G13-(D13*E13)', '=(F13-E13)/E13*100', '=G13/$G$15*100'],
        ['TOTAL PORTAFOLIO', '', '', '', '', '', '=SUM(G5:G13)', '=SUM(H5:H13)', '=H14/G14*100', '100%'],
    ]
    
    for row_idx, row_data in enumerate(investment_data, start=5):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10, bold=(row_idx==14))
            cell.alignment = create_alignment(horizontal='center' if col_idx in [4,5,6,8,9,10] else 'left')
            cell.border = create_border(bottom=True)
            
            # Number formatting
            if col_idx in [5, 6, 7, 8]:
                cell.number_format = '$#,##0.00'
            if col_idx in [9, 10]:
                cell.number_format = '0.00%'
            
            # Color coding for gains/losses
            if col_idx == 8 and row_idx < 14:
                # This will be calculated, set conditional format hint
                pass
    
    # Asset Allocation Section
    ws.merge_cells('A16:D16')
    alloc_header = ws['A16']
    alloc_header.value = "🥧 Asignación de Activos"
    alloc_header.font = create_font(size=14, bold=True, color=COLORS['accent_orange'])
    alloc_header.alignment = create_alignment(horizontal='left')
    
    allocation_data = [
        ['Acciones', '=SUMIF(B5:B13,"Acciones",G5:G13)', '=G17/$G$14*100'],
        ['Bonos', '=SUMIF(B5:B13,"Bonos",G5:G13)', '=G18/$G$14*100'],
        ['Cripto', '=SUMIF(B5:B13,"Cripto",G5:G13)', '=G19/$G$14*100'],
        ['REITs', '=SUMIF(B5:B13,"REIT",G5:G13)', '=G20/$G$14*100'],
        ['Commodities', '=SUMIF(B5:B13,"Commodities",G5:G13)', '=G21/$G$14*100'],
        ['TOTAL', '=SUM(G17:G21)', '=SUM(H17:H21)'],
    ]
    
    for row_idx, (asset_type, value_formula, percent_formula) in enumerate(allocation_data, start=17):
        ws[f'A{row_idx}'] = asset_type
        ws[f'A{row_idx}'].font = create_font(size=10, bold=(row_idx==22))
        ws[f'B{row_idx}'] = value_formula
        ws[f'B{row_idx}'].number_format = '$#,##0.00'
        ws[f'C{row_idx}'] = percent_formula
        ws[f'C{row_idx}'].number_format = '0.00%'
        
        for col in [1, 2, 3]:
            ws.cell(row=row_idx, column=col).border = create_border(bottom=True)
            ws.cell(row=row_idx, column=col).alignment = create_alignment(horizontal='center')
    
    # Performance Metrics
    ws.merge_cells('E16:J16')
    perf_header = ws.cell(row=16, column=5)
    perf_header.value = "📈 Métricas de Rendimiento"
    perf_header.font = create_font(size=14, bold=True, color=COLORS['accent_green'])
    perf_header.alignment = create_alignment(horizontal='left')
    
    metrics_data = [
        ['Rendimiento Total', '=H14', '$'],
        ['Rendimiento %', '=I14', '%'],
        ['Mejor Activo', '=INDEX(A5:A13,MATCH(MAX(H5:H13),H5:H13,0))', ''],
        ['Peor Activo', '=INDEX(A5:A13,MATCH(MIN(H5:H13),H5:H13,0))', ''],
        ['Volatilidad Est.', '15.2%', '%'],
        ['Sharpe Ratio', '1.35', ''],
    ]
    
    for row_idx, (metric, value, fmt) in enumerate(metrics_data, start=17):
        ws[f'E{row_idx}'] = metric
        ws[f'E{row_idx}'].font = create_font(size=10, bold=True)
        ws[f'F{row_idx}'] = value
        ws[f'F{row_idx}'].number_format = f'${"#,##0.00"}' if fmt == '$' else ('0.00%' if fmt == '%' else '0.00')
        
        for col in [5, 6]:
            ws.cell(row=row_idx, column=col).border = create_border(bottom=True)
            ws.cell(row=row_idx, column=col).alignment = create_alignment(horizontal='center')

# ============================================================================
# DEBTS SHEET - Liability Management
# ============================================================================
def create_debts_sheet(wb):
    ws = wb.create_sheet("💳 Deudas")
    
    # Header
    ws.merge_cells('A1:H1')
    header = ws['A1']
    header.value = "📉 Gestión de Deudas y Préstamos"
    header.font = create_font(size=16, bold=True, color='FFFFFF')
    header.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header.alignment = create_alignment(horizontal='center')
    header.border = create_border(bottom=True, color='FFFFFF')
    
    # Debts Table
    debt_headers = [
        'Acreedor', 'Tipo', 'Saldo Inicial', 'Saldo Actual', 
        'Tasa Interés %', 'Pago Mínimo', 'Pago Mensual', 
        'Fecha Vencimiento', 'Días Restantes', 'Estado'
    ]
    
    for col, h in enumerate(debt_headers, start=1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['accent_red'], end_color=COLORS['accent_red'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', wrap=True)
        cell.border = create_border(bottom=True)
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    debt_data = [
        ['Tarjeta Crédito Oro', 'Tarjeta Crédito', 5000, 2500, 24.99, 75, 300, '2025-02-15', '=A2-TODAY()', '=IF(I4<=0,"❌ Vencido",IF(I4<=7,"⚠️ Pronto","✅ OK"))'],
        ['Préstamo Auto', 'Préstamo', 25000, 18000, 7.5, 450, 500, '2025-02-01', '=A3-TODAY()', '=IF(I5<=0,"❌ Vencido",IF(I5<=7,"⚠️ Pronto","✅ OK"))'],
        ['Hipoteca Casa', 'Hipoteca', 250000, 235000, 4.5, 1200, 1300, '2025-02-01', '=A4-TODAY()', '=IF(I6<=0,"❌ Vencido",IF(I6<=7,"⚠️ Pronto","✅ OK"))'],
        ['Préstamo Personal', 'Préstamo', 10000, 6000, 12.0, 200, 350, '2025-02-10', '=A5-TODAY()', '=IF(I7<=0,"❌ Vencido",IF(I7<=7,"⚠️ Pronto","✅ OK"))'],
        ['Línea de Crédito', 'Línea Crédito', 15000, 8000, 18.5, 150, 400, '2025-02-20', '=A6-TODAY()', '=IF(I8<=0,"❌ Vencido",IF(I8<=7,"⚠️ Pronto","✅ OK"))'],
        ['TOTAL DEUDAS', '', '=SUM(C4:C8)', '=SUM(D4:D8)', '', '=SUM(F4:F8)', '=SUM(G4:G8)', '', '', ''],
    ]
    
    for row_idx, row_data in enumerate(debt_data, start=4):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10, bold=(row_idx==9))
            cell.alignment = create_alignment(horizontal='center' if col_idx in [5,8,9,10] else 'left')
            cell.border = create_border(bottom=True)
            
            # Number formatting
            if col_idx in [3, 4, 6, 7]:
                cell.number_format = '$#,##0.00'
            if col_idx == 5:
                cell.number_format = '0.00%'
    
    # Debt Payoff Calculator
    ws.merge_cells('A11:H11')
    calc_header = ws['A11']
    calc_header.value = "🎯 Calculadora de Pago de Deudas (Método Avalancha)"
    calc_header.font = create_font(size=14, bold=True, color=COLORS['accent_orange'])
    calc_header.alignment = create_alignment(horizontal='left')
    
    calc_headers = ['Estrategia', 'Deuda Total', 'Pago Mensual Total', 'Tiempo Estimado', 'Interés Total a Pagar', 'Ahorro vs Mínimos']
    for col, h in enumerate(calc_headers, start=1):
        cell = ws.cell(row=12, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(bottom=True)
    
    calc_data = [
        ['Solo Pagos Mínimos', '=D9', '=F9', '=D9/F9*12 & " meses"', 'Calculado...', '-'],
        ['Método Avalancha', '=D9', '=G9', 'Estimado: 36 meses', 'Estimado...', 'Ahorro estimado'],
        ['Método Bola de Nieve', '=D9', '=G9', 'Estimado: 40 meses', 'Estimado...', 'Ahorro estimado'],
    ]
    
    for row_idx, row_data in enumerate(calc_data, start=13):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center')
            cell.border = create_border(bottom=True)
    
    # Debt-to-Income Ratio
    ws.merge_cells('A16:H16')
    dti_header = ws['A16']
    dti_header.value = "📊 Relación Deuda-Ingreso (DTI)"
    dti_header.font = create_font(size=14, bold=True, color=COLORS['primary_light'])
    dti_header.alignment = create_alignment(horizontal='left')
    
    ws['A17'] = 'Ingreso Mensual Bruto:'
    ws['B17'] = '=SUMIFS(Transacciones!G:G, Transacciones!C:C, "Ingreso", Transacciones!B:B, ">="&EOMONTH(TODAY(),-1)+1)'
    ws['B17'].number_format = '$#,##0.00'
    
    ws['A18'] = 'Pagos de Deuda Mensuales:'
    ws['B18'] = '=G9'
    ws['B18'].number_format = '$#,##0.00'
    
    ws['A19'] = 'Relación DTI:'
    ws['B19'] = '=B18/B17'
    ws['B19'].number_format = '0.00%'
    
    ws['A20'] = 'Estado:'
    ws['B20'] = '=IF(B19<0.2,"✅ Excelente",IF(B19<0.36,"✅ Bueno",IF(B19<0.43,"⚠️ Regular","❌ Alto Riesgo")))'
    ws['B20'].font = create_font(size=11, bold=True)
    
    for row in range(17, 21):
        ws[f'A{row}'].font = create_font(size=10, bold=True)
        ws[f'A{row}'].alignment = create_alignment(horizontal='right')
        ws[f'B{row}'].alignment = create_alignment(horizontal='left')
        ws[f'B{row}'].border = create_border(bottom=True)

# ============================================================================
# GOALS SHEET - Financial Goals Tracking
# ============================================================================
def create_goals_sheet(wb):
    ws = wb.create_sheet("🎯 Metas")
    
    # Header
    ws.merge_cells('A1:I1')
    header = ws['A1']
    header.value = "🏆 Metas Financieras a Corto, Mediano y Largo Plazo"
    header.font = create_font(size=16, bold=True, color='FFFFFF')
    header.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header.alignment = create_alignment(horizontal='center')
    header.border = create_border(bottom=True, color='FFFFFF')
    
    # Goals Categories
    categories = ['Corto Plazo (<1 año)', 'Mediano Plazo (1-5 años)', 'Largo Plazo (>5 años)']
    colors = [COLORS['accent_green'], COLORS['accent_orange'], COLORS['accent_purple']]
    
    # Short-term goals section (rows 4-8)
    ws.merge_cells('A4:I4')
    cat_header = ws.cell(row=4, column=1)
    cat_header.value = "📍 Corto Plazo (<1 año)"
    cat_header.font = create_font(size=13, bold=True, color='FFFFFF')
    cat_header.fill = PatternFill(start_color=COLORS['accent_green'], end_color=COLORS['accent_green'], fill_type='solid')
    cat_header.alignment = create_alignment(horizontal='left')
    cat_header.border = create_border(bottom=True, color='FFFFFF')
    
    goal_headers = ['Meta', 'Prioridad', 'Fecha Inicio', 'Fecha Meta', 'Costo Estimado', 'Ahorrado', '% Progreso', 'Acciones Requeridas', 'Estado']
    for col, h in enumerate(goal_headers, start=1):
        cell = ws.cell(row=5, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', wrap=True)
        cell.border = create_border(bottom=True)
    
    # Sample goals data
    short_term_goals = [
        ['Fondo Vacaciones', 'Alta', '2025-01-01', '2025-06-30', 3000, 1200, '=F6/E6*100', 'Ahorrar $300/mes', '=IF(G6>=1,"✅ Logrado",IF(G6>=0.7,"📈 Cerca",IF(G6>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Comprar Laptop', 'Media', '2025-01-01', '2025-04-30', 2000, 800, '=F7/E7*100', 'Ahorrar $400/mes', '=IF(G7>=1,"✅ Logrado",IF(G7>=0.7,"📈 Cerca",IF(G7>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Certificación Profesional', 'Alta', '2025-02-01', '2025-08-31', 1500, 300, '=F8/E8*100', 'Ahorrar $200/mes', '=IF(G8>=1,"✅ Logrado",IF(G8>=0.7,"📈 Cerca",IF(G8>=0.4,"⚠️ En Camino","❌ Inicio")))'],
    ]
    
    # Insert short-term goals
    for row_idx, goal_data in enumerate(short_term_goals, start=6):
        for col_idx, value in enumerate(goal_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center' if col_idx in [5,6,7] else 'left')
            cell.border = create_border(bottom=True)
            if col_idx in [5, 6]:
                cell.number_format = '$#,##0.00'
            if col_idx == 7:
                cell.number_format = '0.0%'
    
    # Mid-term goals section (rows 10-14)
    ws.merge_cells('A10:I10')
    cat_header = ws.cell(row=10, column=1)
    cat_header.value = "📍 Mediano Plazo (1-5 años)"
    cat_header.font = create_font(size=13, bold=True, color='FFFFFF')
    cat_header.fill = PatternFill(start_color=COLORS['accent_orange'], end_color=COLORS['accent_orange'], fill_type='solid')
    cat_header.alignment = create_alignment(horizontal='left')
    cat_header.border = create_border(bottom=True, color='FFFFFF')
    
    for col, h in enumerate(goal_headers, start=1):
        cell = ws.cell(row=11, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', wrap=True)
        cell.border = create_border(bottom=True)
    
    mid_term_goals = [
        ['Viaje Europa', 'Alta', '2025-01-01', '2025-12-31', 8000, 3500, '=F12/E12*100', 'Ahorrar $500/mes', '=IF(G12>=1,"✅ Logrado",IF(G12>=0.7,"📈 Cerca",IF(G12>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Auto Nuevo', 'Media', '2025-01-01', '2026-06-30', 25000, 8000, '=F13/E13*100', 'Ahorrar $1000/mes', '=IF(G13>=1,"✅ Logrado",IF(G13>=0.7,"📈 Cerca",IF(G13>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Remodelar Casa', 'Baja', '2025-06-01', '2026-12-31', 15000, 2000, '=F14/E14*100', 'Ahorrar $700/mes', '=IF(G14>=1,"✅ Logrado",IF(G14>=0.7,"📈 Cerca",IF(G14>=0.4,"⚠️ En Camino","❌ Inicio")))'],
    ]
    
    # Insert mid-term goals
    for row_idx, goal_data in enumerate(mid_term_goals, start=12):
        for col_idx, value in enumerate(goal_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center' if col_idx in [5,6,7] else 'left')
            cell.border = create_border(bottom=True)
            if col_idx in [5, 6]:
                cell.number_format = '$#,##0.00'
            if col_idx == 7:
                cell.number_format = '0.0%'
    
    # Long-term goals section (rows 16-20)
    ws.merge_cells('A16:I16')
    cat_header = ws.cell(row=16, column=1)
    cat_header.value = "📍 Largo Plazo (>5 años)"
    cat_header.font = create_font(size=13, bold=True, color='FFFFFF')
    cat_header.fill = PatternFill(start_color=COLORS['accent_purple'], end_color=COLORS['accent_purple'], fill_type='solid')
    cat_header.alignment = create_alignment(horizontal='left')
    cat_header.border = create_border(bottom=True, color='FFFFFF')
    
    for col, h in enumerate(goal_headers, start=1):
        cell = ws.cell(row=17, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center', wrap=True)
        cell.border = create_border(bottom=True)
    
    long_term_goals = [
        ['Enganche Casa', 'Alta', '2025-01-01', '2027-12-31', 50000, 15000, '=F18/E18*100', 'Ahorrar $1000/mes', '=IF(G18>=1,"✅ Logrado",IF(G18>=0.7,"📈 Cerca",IF(G18>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Educación Hijos', 'Alta', '2025-01-01', '2035-08-31', 100000, 20000, '=F19/E19*100', 'Ahorrar $700/mes + inversión', '=IF(G19>=1,"✅ Logrado",IF(G19>=0.7,"📈 Cerca",IF(G19>=0.4,"⚠️ En Camino","❌ Inicio")))'],
        ['Independencia Financiera', 'Crítica', '2025-01-01', '2040-12-31', 1000000, 125000, '=F20/E20*100', 'Maximizar inversiones', '=IF(G20>=1,"✅ Logrado",IF(G20>=0.7,"📈 Cerca",IF(G20>=0.4,"⚠️ En Camino","❌ Inicio")))'],
    ]
    
    # Insert long-term goals
    for row_idx, goal_data in enumerate(long_term_goals, start=18):
        for col_idx, value in enumerate(goal_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center' if col_idx in [5,6,7] else 'left')
            cell.border = create_border(bottom=True)
            if col_idx in [5, 6]:
                cell.number_format = '$#,##0.00'
            if col_idx == 7:
                cell.number_format = '0.0%'
    
    # Summary Statistics
    ws.merge_cells('A22:I22')
    summary_header = ws.cell(row=22, column=1)
    summary_header.value = "📊 Resumen de Metas"
    summary_header.font = create_font(size=14, bold=True, color=COLORS['primary_dark'])
    summary_header.alignment = create_alignment(horizontal='left')
    
    summary_data = [
        ['Total Metas', '=COUNTA(A4:A20)'],
        ['Metas Completadas', '=COUNTIF(I4:I20,"✅ Logrado")'],
        ['Progreso Promedio', '=AVERAGE(G6:G8,G12:G14,G18:G20)'],
        ['Total Requerido', '=SUM(E6:E8,E12:E14,E18:E20)'],
        ['Total Ahorrado', '=SUM(F6:F8,F12:F14,F18:F20)'],
        ['Brecha Financiera', '=E25-F25'],
        ['% Financiamiento', '=F25/E25*100'],
    ]
    
    for row_idx, (label, formula) in enumerate(summary_data, start=23):
        ws.cell(row=row_idx, column=1, value=label).font = create_font(size=10, bold=True)
        ws.cell(row=row_idx, column=2, value=formula)
        ws[f'B{row_idx}'].number_format = '$#,##0.00' if row_idx >= 26 else ('0.00%' if row_idx in [25, 29] else '0')
        ws[f'B{row_idx}'].alignment = create_alignment(horizontal='left')
        ws[f'B{row_idx}'].border = create_border(bottom=True)
    
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 25

# ============================================================================
# SETTINGS SHEET - Configuration & Reference
# ============================================================================
def create_settings_sheet(wb):
    ws = wb.create_sheet("⚙️ Configuración")
    
    # Header
    ws.merge_cells('A1:E1')
    header = ws['A1']
    header.value = "⚙️ Configuración y Referencias"
    header.font = create_font(size=16, bold=True, color='FFFFFF')
    header.fill = PatternFill(start_color=COLORS['primary_dark'], end_color=COLORS['primary_dark'], fill_type='solid')
    header.alignment = create_alignment(horizontal='center')
    header.border = create_border(bottom=True, color='FFFFFF')
    
    # Categories List
    ws.merge_cells('A3:E3')
    cat_header = ws['A3']
    cat_header.value = "📂 Categorías de Gastos"
    cat_header.font = create_font(size=13, bold=True, color=COLORS['accent_green'])
    cat_header.alignment = create_alignment(horizontal='left')
    
    cat_headers = ['Categoría Principal', 'Subcategorías', 'Presupuesto Sugerido', '% Ingreso Ideal', 'Notas']
    for col, h in enumerate(cat_headers, start=1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(bottom=True)
    
    categories_data = [
        ['Vivienda', 'Alquiler/Hipoteca, Servicios, Mantenimiento, Seguros', 1500, '25-30%', 'Prioridad máxima'],
        ['Alimentación', 'Supermercado, Restaurantes, Delivery', 550, '10-15%', 'Controlar gastos hormiga'],
        ['Transporte', 'Gasolina, Transporte público, Mantenimiento, Uber', 250, '10-15%', 'Considerar opciones económicas'],
        ['Salud', 'Seguros, Medicamentos, Consultas, Gimnasio', 300, '5-10%', 'Inversión en bienestar'],
        ['Ocio', 'Entretenimiento, Viajes, Hobbies, Suscripciones', 300, '5-10%', 'Equilibrio vida-trabajo'],
        ['Educación', 'Cursos, Libros, Certificaciones', 150, '5-10%', 'Inversión en crecimiento'],
        ['Personal', 'Ropa, Cuidado personal, Regalos', 150, '5%', 'Gastos necesarios'],
        ['Ahorro/Inversión', 'Fondo emergencia, Inversiones, Retiro', 1000, '20%', 'Págate primero'],
        ['Otros', 'Imprevistos, Donaciones, Mascotas', 200, '5%', 'Colchón para imprevistos'],
    ]
    
    for row_idx, row_data in enumerate(categories_data, start=5):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='left' if col_idx in [1,2,5] else 'center')
            cell.border = create_border(bottom=True)
            if col_idx == 3:
                cell.number_format = '$#,##0'
            if col_idx == 4:
                cell.number_format = '0%"-"' if '%' in str(value) else '0%'
    
    # Payment Methods
    ws.merge_cells('A15:E15')
    payment_header = ws['A15']
    payment_header.value = "💳 Métodos de Pago y Cuentas"
    payment_header.font = create_font(size=13, bold=True, color=COLORS['accent_orange'])
    payment_header.alignment = create_alignment(horizontal='left')
    
    payment_headers = ['Cuenta/Método', 'Tipo', 'Institución', 'Número (últimos 4)', 'Estado']
    for col, h in enumerate(payment_headers, start=1):
        cell = ws.cell(row=16, column=col, value=h)
        cell.font = create_font(size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color=COLORS['primary_medium'], end_color=COLORS['primary_medium'], fill_type='solid')
        cell.alignment = create_alignment(horizontal='center')
        cell.border = create_border(bottom=True)
    
    payment_data = [
        ['Banco Principal', 'Cuenta Corriente', 'BBVA', '****1234', 'Activa'],
        ['Banco Secundario', 'Cuenta Ahorros', 'Santander', '****5678', 'Activa'],
        ['Tarjeta Crédito Oro', 'Tarjeta Crédito', 'BBVA', '****9012', 'Activa'],
        ['Tarjeta Débito', 'Tarjeta Débito', 'Santander', '****3456', 'Activa'],
        ['Broker Inversiones', 'Cuenta Inversión', 'Interactive Brokers', '****7890', 'Activa'],
        ['Cripto Wallet', 'Wallet Digital', 'Binance', '****2468', 'Activa'],
        ['Efectivo', 'Efectivo', 'N/A', 'N/A', 'Siempre disponible'],
    ]
    
    for row_idx, row_data in enumerate(payment_data, start=17):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = create_font(size=10)
            cell.alignment = create_alignment(horizontal='center')
            cell.border = create_border(bottom=True)
    
    # Tags/Labels
    ws.merge_cells('A25:E25')
    tags_header = ws['A25']
    tags_header.value = "🏷️ Etiquetas Personalizadas"
    tags_header.font = create_font(size=13, bold=True, color=COLORS['accent_purple'])
    tags_header.alignment = create_alignment(horizontal='left')
    
    tags = ['Fijo', 'Variable', 'Esencial', 'Opcional', 'Urgente', 'Social', 'Trabajo', 'Salud', 'Desarrollo', 'Vacaciones', 'Navidad', 'Impuestos']
    
    for idx, tag in enumerate(tags):
        cell = ws.cell(row=26 + (idx // 4), column=(idx % 4) + 1, value=f"🏷️ {tag}")
        cell.font = create_font(size=10)
        cell.alignment = create_alignment(horizontal='left')
        cell.border = create_border(bottom=True, right=True)
    
    # Instructions
    ws.merge_cells('A32:E32')
    instr_header = ws['A32']
    instr_header.value = "📖 Instrucciones de Uso"
    instr_header.font = create_font(size=13, bold=True, color=COLORS['primary_dark'])
    instr_header.alignment = create_alignment(horizontal='left')
    
    instructions = [
        '1. Registra TODAS tus transacciones diariamente en la hoja "Transacciones"',
        '2. Configura tu presupuesto mensual en la hoja "Presupuesto"',
        '3. Revisa el Dashboard diariamente para ver tu estado financiero',
        '4. Actualiza inversiones y deudas mensualmente',
        '5. Define metas claras en la hoja "Metas" y dales seguimiento',
        '6. Usa etiquetas para categorizar mejor tus gastos',
        '7. Revisa las alertas y estados (✅ ⚠️ ❌) para tomar acciones',
        '8. Mantén el fondo de emergencia completo (6 meses de gastos)',
        '9. Maximiza contribuciones a inversiones para el retiro',
        '10. Revisa esta plantilla semanalmente para ajustar el rumbo',
    ]
    
    for idx, instruction in enumerate(instructions, start=33):
        ws[f'A{idx}'] = instruction
        ws[f'A{idx}'].font = create_font(size=10)
        ws[f'A{idx}'].alignment = create_alignment(horizontal='left', wrap=True)
        ws.row_dimensions[idx].height = 15
    
    ws.column_dimensions['A'].width = 50
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 25

# ============================================================================
# MAIN EXECUTION
# ============================================================================
if __name__ == "__main__":
    print("🚀 Creating Elite Personal Finance Excel Template...")
    print("📊 This may take a moment...")
    filename = create_finance_workbook()
    print(f"\n✅ SUCCESS! Your professional finance template is ready:")
    print(f"   📁 File: {filename}")
    print(f"\n📋 Included Sheets:")
    print(f"   📊 Dashboard - Command center with KPIs and charts")
    print(f"   💳 Transacciones - Transaction tracking")
    print(f"   📋 Presupuesto - Budget planning and control")
    print(f"   💎 Ahorros - Emergency fund and savings goals")
    print(f"   📈 Inversiones - Investment portfolio tracking")
    print(f"   💳 Deudas - Debt management and payoff calculator")
    print(f"   🎯 Metas - Financial goals tracking")
    print(f"   ⚙️ Configuración - Settings and reference data")
    print(f"\n🎨 Features:")
    print(f"   • Modern, elegant color palette")
    print(f"   • Interactive charts and visualizations")
    print(f"   • Automated formulas and calculations")
    print(f"   • Status indicators (✅ ⚠️ ❌)")
    print(f"   • Progress bars and metrics")
    print(f"   • Professional formatting throughout")
    print(f"\n💡 Open the file in Excel or compatible spreadsheet software to start managing your finances!")
