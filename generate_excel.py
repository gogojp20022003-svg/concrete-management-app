#!/usr/bin/env python3
"""Excel報告書生成スクリプト"""

import json
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import io
import base64

def generate_excel(data):
    """Excelファイルを生成してBase64で返す"""
    
    wb = Workbook()
    ws = wb.active
    ws.title = "打設管理報告書"
    
    # 罫線スタイル
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ヘッダー背景色
    header_fill = PatternFill(start_color='DBEAFE', end_color='DBEAFE', fill_type='solid')
    title_fill = PatternFill(start_color='1E40AF', end_color='1E40AF', fill_type='solid')
    
    # 列幅設定（先に設定）
    col_widths = [6, 15, 10, 12, 10, 12, 12, 12, 10, 10]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    
    row = 1
    
    # タイトル
    ws.merge_cells(f'A{row}:J{row}')
    ws[f'A{row}'] = 'コンクリート打設管理報告書'
    ws[f'A{row}'].font = Font(bold=True, size=16, color='FFFFFF')
    ws[f'A{row}'].fill = title_fill
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 30
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 8
    row += 1
    
    # 工事名称
    ws[f'A{row}'] = '工事名称'
    ws[f'A{row}'].font = Font(bold=True)
    ws[f'A{row}'].border = thin_border
    ws.merge_cells(f'B{row}:F{row}')
    ws[f'B{row}'] = data.get('projectName', '')
    ws[f'B{row}'].border = thin_border
    ws[f'G{row}'] = '作成日時'
    ws[f'G{row}'].font = Font(bold=True)
    ws[f'G{row}'].border = thin_border
    ws.merge_cells(f'H{row}:J{row}')
    ws[f'H{row}'] = data.get('createDateTime', '')
    ws[f'H{row}'].border = thin_border
    row += 1
    
    # 打設日・天候・外気温・制限時間
    ws[f'A{row}'] = '打設日'
    ws[f'A{row}'].font = Font(bold=True)
    ws[f'A{row}'].border = thin_border
    ws[f'B{row}'] = data.get('pourDate', '')
    ws[f'B{row}'].border = thin_border
    ws[f'C{row}'] = '天候'
    ws[f'C{row}'].font = Font(bold=True)
    ws[f'C{row}'].border = thin_border
    ws[f'D{row}'] = data.get('weather', '')
    ws[f'D{row}'].border = thin_border
    ws[f'E{row}'] = '外気温'
    ws[f'E{row}'].font = Font(bold=True)
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'] = data.get('temperature', '') + '℃'
    ws[f'F{row}'].border = thin_border
    ws[f'G{row}'] = '制限時間'
    ws[f'G{row}'].font = Font(bold=True)
    ws[f'G{row}'].border = thin_border
    ws[f'H{row}'] = str(data.get('limitTime', '')) + '分'
    ws[f'H{row}'].border = thin_border
    ws.merge_cells(f'I{row}:J{row}')
    ws[f'I{row}'].border = thin_border
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 8
    row += 1
    
    # 集計情報
    ws[f'A{row}'] = '総台数'
    ws[f'A{row}'].font = Font(bold=True)
    ws[f'A{row}'].fill = header_fill
    ws[f'A{row}'].border = thin_border
    ws[f'B{row}'] = str(data.get('totalCount', 0)) + '台'
    ws[f'B{row}'].border = thin_border
    ws[f'C{row}'] = '総予定量'
    ws[f'C{row}'].font = Font(bold=True)
    ws[f'C{row}'].fill = header_fill
    ws[f'C{row}'].border = thin_border
    ws[f'D{row}'] = str(data.get('totalPlan', '0.0')) + 'm³'
    ws[f'D{row}'].border = thin_border
    ws[f'E{row}'] = '総搬入量'
    ws[f'E{row}'].font = Font(bold=True)
    ws[f'E{row}'].fill = header_fill
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'] = str(data.get('totalVolume', '0.0')) + 'm³'
    ws[f'F{row}'].font = Font(bold=True)
    ws[f'F{row}'].border = thin_border
    ws[f'G{row}'] = '総ロス率'
    ws[f'G{row}'].font = Font(bold=True)
    ws[f'G{row}'].fill = header_fill
    ws[f'G{row}'].border = thin_border
    ws.merge_cells(f'H{row}:J{row}')
    ws[f'H{row}'] = data.get('totalLossRate', '-')
    ws[f'H{row}'].border = thin_border
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 8
    row += 1
    
    # データテーブルヘッダー
    headers = ['No', '打設箇所', '車番', 'プラント発', '現着', '打設開始', '打設終了', '運搬時間', '予定m³', '搬入m³']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 22
    row += 1
    
    # データ行
    rows_data = data.get('rows', [])
    data_start_row = row
    
    if len(rows_data) > 0:
        for i, r in enumerate(rows_data, 1):
            ws.cell(row=row, column=1, value=i).border = thin_border
            ws.cell(row=row, column=2, value=r.get('id', '')).border = thin_border
            ws.cell(row=row, column=3, value=r.get('vehicleNo', '')).border = thin_border
            ws.cell(row=row, column=4, value=r.get('departure', '')).border = thin_border
            ws.cell(row=row, column=5, value=r.get('arrival', '')).border = thin_border
            ws.cell(row=row, column=6, value=r.get('start', '')).border = thin_border
            ws.cell(row=row, column=7, value=r.get('end', '')).border = thin_border
            ws.cell(row=row, column=8, value=r.get('trans', '')).border = thin_border
            ws.cell(row=row, column=9, value=r.get('planVolume', '')).border = thin_border
            ws.cell(row=row, column=10, value=r.get('volume', '')).border = thin_border
            
            # 中央揃え
            for col in range(1, 11):
                ws.cell(row=row, column=col).alignment = Alignment(horizontal='center')
            row += 1
    else:
        # データなしの場合は空行を5行
        for i in range(1, 6):
            ws.cell(row=row, column=1, value=i).border = thin_border
            for col in range(2, 11):
                ws.cell(row=row, column=col, value='').border = thin_border
            for col in range(1, 11):
                ws.cell(row=row, column=col).alignment = Alignment(horizontal='center')
            row += 1
    
    # 合計行
    ws.merge_cells(f'A{row}:G{row}')
    ws[f'A{row}'] = ''
    ws[f'A{row}'].border = thin_border
    ws[f'H{row}'] = '合計'
    ws[f'H{row}'].font = Font(bold=True)
    ws[f'H{row}'].fill = header_fill
    ws[f'H{row}'].border = thin_border
    ws[f'H{row}'].alignment = Alignment(horizontal='center')
    ws[f'I{row}'] = data.get('totalPlan', '0.0')
    ws[f'I{row}'].font = Font(bold=True)
    ws[f'I{row}'].border = thin_border
    ws[f'I{row}'].alignment = Alignment(horizontal='center')
    ws[f'J{row}'] = data.get('totalVolume', '0.0')
    ws[f'J{row}'].font = Font(bold=True)
    ws[f'J{row}'].border = thin_border
    ws[f'J{row}'].alignment = Alignment(horizontal='center')
    row += 2
    
    # 署名欄
    ws[f'A{row}'] = '確認'
    ws[f'A{row}'].font = Font(bold=True)
    ws[f'B{row}'] = '現場代理人：'
    ws.merge_cells(f'C{row}:D{row}')
    ws[f'C{row}'] = ''
    ws[f'C{row}'].border = Border(bottom=Side(style='thin'))
    ws[f'E{row}'] = '印'
    ws[f'F{row}'] = '担当者：'
    ws.merge_cells(f'G{row}:H{row}')
    ws[f'G{row}'] = ''
    ws[f'G{row}'].border = Border(bottom=Side(style='thin'))
    ws[f'I{row}'] = '印'
    
    # バイナリ出力
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return base64.b64encode(output.read()).decode('utf-8')


if __name__ == '__main__':
    # 標準入力からJSON読み込み
    input_data = json.loads(sys.stdin.read())
    result = generate_excel(input_data)
    print(result)
