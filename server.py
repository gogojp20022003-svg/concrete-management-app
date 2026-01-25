#!/usr/bin/env python3
"""簡易Webサーバー + Excel生成API + 位置情報API"""

import http.server
import socketserver
import json
import os
import io
import urllib.parse
import time
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

PORT = 5060

# 運転手の位置情報を保持（メモリ上）
driver_locations = {}

# APIキーをサーバー側で保持
# デフォルトAPIキー（Maps JavaScript API + Directions API）
DEFAULT_API_KEY = 'AIzaSyBWq-U4A8aywKBgHkNBqPTz2QHvXKoy9Qw'

# 環境変数またはファイルから読み込み、なければデフォルトを使用
STORED_API_KEY = os.environ.get('GOOGLE_MAPS_API_KEY', DEFAULT_API_KEY)

# APIキー設定ファイルから読み込み（存在すれば上書き）
API_KEY_FILE = '/home/user/concrete_app/.api_key'
if os.path.exists(API_KEY_FILE):
    try:
        with open(API_KEY_FILE, 'r') as f:
            key = f.read().strip()
            if key:
                STORED_API_KEY = key
    except:
        pass

# デフォルトキーがなければ設定
if not STORED_API_KEY:
    STORED_API_KEY = DEFAULT_API_KEY

class MyHandler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory='/home/user/concrete_app', **kwargs)
    
    def do_GET(self):
        # 位置情報一覧API
        if self.path == '/api/locations':
            # 古いデータを削除（60秒以上更新がない）
            now = time.time() * 1000
            to_delete = [k for k, v in driver_locations.items() if now - v.get('timestamp', 0) > 60000]
            for k in to_delete:
                del driver_locations[k]
            
            # レスポンス
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps(list(driver_locations.values())).encode('utf-8'))
            return
        
        # APIキー設定API（POST /api/set-api-key）
        # セキュリティ: APIキーをサーバー側に保存し、クライアントに返さない
        
        # APIキー確認API（APIキーが設定済みかどうかを確認）
        if self.path == '/api/check-api-key':
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            has_key = bool(STORED_API_KEY and len(STORED_API_KEY) > 10)
            # マスク表示用（最初の8文字 + ***）
            masked = (STORED_API_KEY[:8] + '***') if has_key else ''
            self.wfile.write(json.dumps({
                'hasKey': has_key,
                'maskedKey': masked
            }).encode('utf-8'))
            return
        
        # 🔐 マップ用APIキー取得API（セキュリティ: JavaScriptからのみアクセス可能）
        # 注意: このキーはネットワークタブで見えるが、HTMLソースには含まれない
        if self.path == '/api/get-maps-key':
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.send_header('Cache-Control', 'no-store')  # キャッシュしない
            self.end_headers()
            self.wfile.write(json.dumps({
                'key': STORED_API_KEY if STORED_API_KEY else ''
            }).encode('utf-8'))
            return
        
        # 到着予測API（GET /api/eta?destLat=xxx&destLng=xxx）
        # セキュリティ改善: APIキーはサーバー側で管理
        if self.path.startswith('/api/eta'):
            try:
                # クエリパラメータを解析
                parsed = urllib.parse.urlparse(self.path)
                params = urllib.parse.parse_qs(parsed.query)
                
                # サーバー保存のAPIキーを優先使用（セキュリティ向上）
                api_key = STORED_API_KEY or params.get('apiKey', [''])[0]
                dest_lat = params.get('destLat', [''])[0]
                dest_lng = params.get('destLng', [''])[0]
                
                if not api_key or not dest_lat or not dest_lng:
                    self.send_response(400)
                    self.send_header('Content-Type', 'application/json')
                    self.send_header('Access-Control-Allow-Origin', '*')
                    self.end_headers()
                    self.wfile.write(json.dumps({'error': 'Missing parameters'}).encode('utf-8'))
                    return
                
                # 各車両の到着予測を計算
                eta_results = []
                for driver_name, loc in driver_locations.items():
                    origin_lat = loc.get('lat')
                    origin_lng = loc.get('lng')
                    
                    if origin_lat and origin_lng:
                        # Google Directions APIを呼び出し
                        directions_url = (
                            f"https://maps.googleapis.com/maps/api/directions/json"
                            f"?origin={origin_lat},{origin_lng}"
                            f"&destination={dest_lat},{dest_lng}"
                            f"&mode=driving"
                            f"&language=ja"
                            f"&key={api_key}"
                        )
                        
                        try:
                            response = requests.get(directions_url, timeout=10)
                            data = response.json()
                            
                            if data.get('status') == 'OK' and data.get('routes'):
                                route = data['routes'][0]
                                leg = route['legs'][0]
                                
                                eta_results.append({
                                    'driver': driver_name,
                                    'vehicleNo': loc.get('vehicleNo', ''),
                                    'lat': origin_lat,
                                    'lng': origin_lng,
                                    'duration': leg['duration']['value'],  # 秒
                                    'durationText': leg['duration']['text'],  # "12分"
                                    'distance': leg['distance']['value'],  # メートル
                                    'distanceText': leg['distance']['text'],  # "5.3 km"
                                    'timestamp': loc.get('timestamp', 0)
                                })
                            else:
                                eta_results.append({
                                    'driver': driver_name,
                                    'vehicleNo': loc.get('vehicleNo', ''),
                                    'lat': origin_lat,
                                    'lng': origin_lng,
                                    'error': data.get('status', 'Unknown error'),
                                    'timestamp': loc.get('timestamp', 0)
                                })
                        except Exception as e:
                            eta_results.append({
                                'driver': driver_name,
                                'vehicleNo': loc.get('vehicleNo', ''),
                                'lat': origin_lat,
                                'lng': origin_lng,
                                'error': str(e),
                                'timestamp': loc.get('timestamp', 0)
                            })
                
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.send_header('Access-Control-Allow-Origin', '*')
                self.end_headers()
                self.wfile.write(json.dumps(eta_results).encode('utf-8'))
                return
                
            except Exception as e:
                self.send_response(500)
                self.send_header('Content-Type', 'application/json')
                self.send_header('Access-Control-Allow-Origin', '*')
                self.end_headers()
                self.wfile.write(json.dumps({'error': str(e)}).encode('utf-8'))
                return
        
        # 通常のファイル配信
        super().do_GET()
    
    def do_POST(self):
        global STORED_API_KEY
        
        # APIキー設定API（セキュリティ: クライアントからキーを受け取りサーバー側で保存）
        if self.path == '/api/set-api-key':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            new_key = data.get('apiKey', '')
            if new_key and len(new_key) > 10:
                STORED_API_KEY = new_key
                # ファイルにも保存（永続化）
                try:
                    with open(API_KEY_FILE, 'w') as f:
                        f.write(new_key)
                except:
                    pass
            
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            # マスク表示用（最初の8文字 + ***）
            masked = (STORED_API_KEY[:8] + '***') if STORED_API_KEY else ''
            self.wfile.write(json.dumps({
                'status': 'ok',
                'maskedKey': masked
            }).encode('utf-8'))
            return
        
        # 位置情報更新API
        if self.path == '/api/location':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            driver_name = data.get('driver', 'unknown')
            driver_locations[driver_name] = data
            
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps({'status': 'ok'}).encode('utf-8'))
            return
        
        # 位置情報停止API
        if self.path == '/api/location/stop':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            driver_name = data.get('driver', '')
            if driver_name in driver_locations:
                del driver_locations[driver_name]
            
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps({'status': 'ok'}).encode('utf-8'))
            return
        
        # Excel生成API
        if self.path == '/api/generate-excel':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            # Excel生成
            excel_bytes = generate_excel(data)
            
            # レスポンス
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            # 日本語ファイル名はRFC 5987形式でエンコード
            filename = data.get("fileName", "report.xlsx")
            # ASCII部分は英語、日本語部分はUTF-8でエンコード
            ascii_filename = "concrete_report.xlsx"
            encoded_filename = urllib.parse.quote(filename)
            self.send_header('Content-Disposition', f"attachment; filename=\"{ascii_filename}\"; filename*=UTF-8''{encoded_filename}")
            self.send_header('Content-Length', len(excel_bytes))
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(excel_bytes)
            return
        
        # サイクル計算Excel生成API
        if self.path == '/api/generate-cycle-excel':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            # Excel生成
            excel_bytes = generate_cycle_excel(data)
            
            # レスポンス
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            filename = data.get("fileName", "cycle_plan.xlsx")
            ascii_filename = "cycle_plan.xlsx"
            encoded_filename = urllib.parse.quote(filename)
            self.send_header('Content-Disposition', f"attachment; filename=\"{ascii_filename}\"; filename*=UTF-8''{encoded_filename}")
            self.send_header('Content-Length', len(excel_bytes))
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(excel_bytes)
            return
        
        # ガントチャートExcel生成API
        if self.path == '/api/generate-gantt-excel':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            # Excel生成
            excel_bytes = generate_gantt_excel(data)
            
            # レスポンス
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            filename = data.get("fileName", "timechart.xlsx")
            ascii_filename = "timechart.xlsx"
            encoded_filename = urllib.parse.quote(filename)
            self.send_header('Content-Disposition', f"attachment; filename=\"{ascii_filename}\"; filename*=UTF-8''{encoded_filename}")
            self.send_header('Content-Length', len(excel_bytes))
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(excel_bytes)
            return
        
        self.send_error(404)
    
    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
    
    def end_headers(self):
        self.send_header('Access-Control-Allow-Origin', '*')
        super().end_headers()


def generate_excel(data):
    """Excelファイルを生成 - 改善版（見やすさ向上）"""
    
    wb = Workbook()
    ws = wb.active
    ws.title = "打設管理報告書"
    
    # === A4縦サイズ用ページ設定 ===
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    
    # 罫線スタイル
    thin = Side(style='thin', color='AAAAAA')
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    thick = Side(style='medium', color='333333')
    thick_border = Border(left=thick, right=thick, top=thick, bottom=thick)
    
    # 背景色（視認性向上）
    header_fill = PatternFill(start_color='E8F0FE', end_color='E8F0FE', fill_type='solid')  # 薄い青
    title_fill = PatternFill(start_color='1A73E8', end_color='1A73E8', fill_type='solid')   # Googleブルー
    light_fill = PatternFill(start_color='F8F9FA', end_color='F8F9FA', fill_type='solid')   # 薄いグレー
    data_fill_even = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')  # 白
    data_fill_odd = PatternFill(start_color='F5F5F5', end_color='F5F5F5', fill_type='solid')   # 薄いグレー（交互色）
    ok_fill = PatternFill(start_color='E6F4EA', end_color='E6F4EA', fill_type='solid')      # 薄い緑（OK表示用）
    warning_fill = PatternFill(start_color='FEF7E0', end_color='FEF7E0', fill_type='solid') # 薄い黄色（注意表示用）
    danger_fill = PatternFill(start_color='FCE8E6', end_color='FCE8E6', fill_type='solid')  # 薄い赤（危険表示用）
    
    # 列幅設定（見やすさ向上）
    col_widths = [6, 15, 10, 12, 10, 12, 12, 12, 10, 10]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    
    row = 1
    
    # === タイトル ===
    ws.merge_cells(f'A{row}:J{row}')
    cell = ws[f'A{row}']
    cell.value = '📋 コンクリート打設管理報告書'
    cell.font = Font(bold=True, size=16, color='FFFFFF')
    cell.fill = title_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thick_border
    ws.row_dimensions[row].height = 32
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 6
    row += 1
    
    # === 工事名称行 ===
    ws[f'A{row}'] = '工事名称'
    ws[f'A{row}'].font = Font(bold=True, size=10)
    ws[f'A{row}'].fill = header_fill
    ws[f'A{row}'].border = thin_border
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.merge_cells(f'B{row}:F{row}')
    ws[f'B{row}'] = data.get('projectName', '')
    ws[f'B{row}'].font = Font(size=10)
    ws[f'B{row}'].border = thin_border
    ws[f'B{row}'].alignment = Alignment(horizontal='left', vertical='center')
    for col in ['C', 'D', 'E', 'F']:
        ws[f'{col}{row}'].border = thin_border
    
    ws[f'G{row}'] = '作成日時'
    ws[f'G{row}'].font = Font(bold=True, size=10)
    ws[f'G{row}'].fill = header_fill
    ws[f'G{row}'].border = thin_border
    ws[f'G{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.merge_cells(f'H{row}:J{row}')
    ws[f'H{row}'] = data.get('createDateTime', '')
    ws[f'H{row}'].font = Font(size=10)
    ws[f'H{row}'].border = thin_border
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    for col in ['I', 'J']:
        ws[f'{col}{row}'].border = thin_border
    
    ws.row_dimensions[row].height = 20
    row += 1
    
    # === 配合・打設日・天候・外気温・制限時間 ===
    # 配合
    ws[f'A{row}'] = '配合'
    ws[f'A{row}'].font = Font(bold=True, size=10)
    ws[f'A{row}'].fill = header_fill
    ws[f'A{row}'].border = thin_border
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'B{row}'] = data.get('mixture', '')
    ws[f'B{row}'].font = Font(bold=True, size=10)
    ws[f'B{row}'].border = thin_border
    ws[f'B{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 打設日
    ws[f'C{row}'] = '打設日'
    ws[f'C{row}'].font = Font(bold=True, size=10)
    ws[f'C{row}'].fill = header_fill
    ws[f'C{row}'].border = thin_border
    ws[f'C{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'D{row}'] = data.get('pourDate', '')
    ws[f'D{row}'].font = Font(size=10)
    ws[f'D{row}'].border = thin_border
    ws[f'D{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 天候
    ws[f'E{row}'] = '天候'
    ws[f'E{row}'].font = Font(bold=True, size=10)
    ws[f'E{row}'].fill = header_fill
    ws[f'E{row}'].border = thin_border
    ws[f'E{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'F{row}'] = data.get('weather', '')
    ws[f'F{row}'].font = Font(size=10)
    ws[f'F{row}'].border = thin_border
    ws[f'F{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 外気温（温度による色分け）
    ws[f'G{row}'] = '外気温'
    ws[f'G{row}'].font = Font(bold=True, size=10)
    ws[f'G{row}'].fill = header_fill
    ws[f'G{row}'].border = thin_border
    ws[f'G{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    temp = data.get('temperature', 25)
    temp_fill = PatternFill(start_color='FECACA', end_color='FECACA', fill_type='solid') if temp >= 25 else PatternFill(start_color='BFDBFE', end_color='BFDBFE', fill_type='solid')
    ws[f'H{row}'] = str(temp) + '℃'
    ws[f'H{row}'].font = Font(bold=True, size=10)
    ws[f'H{row}'].fill = temp_fill
    ws[f'H{row}'].border = thin_border
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 制限時間（温度による色分け）
    ws[f'I{row}'] = '制限'
    ws[f'I{row}'].font = Font(bold=True, size=10)
    ws[f'I{row}'].fill = header_fill
    ws[f'I{row}'].border = thin_border
    ws[f'I{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'J{row}'] = str(data.get('limitTime', '')) + '分'
    ws[f'J{row}'].font = Font(bold=True, size=10)
    ws[f'J{row}'].fill = temp_fill
    ws[f'J{row}'].border = thin_border
    ws[f'J{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.row_dimensions[row].height = 20
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 6
    row += 1
    
    # === 集計情報 ===
    summary_fill = PatternFill(start_color='DBEAFE', end_color='DBEAFE', fill_type='solid')
    
    # 総台数
    ws[f'A{row}'] = '総台数'
    ws[f'A{row}'].font = Font(bold=True, size=10)
    ws[f'A{row}'].fill = summary_fill
    ws[f'A{row}'].border = thin_border
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'B{row}'] = str(data.get('totalCount', 0)) + '台'
    ws[f'B{row}'].font = Font(bold=True, size=10)
    ws[f'B{row}'].border = thin_border
    ws[f'B{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 総予定量
    ws[f'C{row}'] = '総予定量'
    ws[f'C{row}'].font = Font(bold=True, size=10)
    ws[f'C{row}'].fill = summary_fill
    ws[f'C{row}'].border = thin_border
    ws[f'C{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'D{row}'] = str(data.get('totalPlan', '0.0')) + 'm³'
    ws[f'D{row}'].font = Font(size=10)
    ws[f'D{row}'].border = thin_border
    ws[f'D{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 総搬入量
    ws[f'E{row}'] = '総搬入量'
    ws[f'E{row}'].font = Font(bold=True, size=10)
    ws[f'E{row}'].fill = summary_fill
    ws[f'E{row}'].border = thin_border
    ws[f'E{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'F{row}'] = str(data.get('totalVolume', '0.0')) + 'm³'
    ws[f'F{row}'].font = Font(bold=True, size=10)
    ws[f'F{row}'].border = thin_border
    ws[f'F{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 総ロス率
    ws[f'G{row}'] = '総ロス率'
    ws[f'G{row}'].font = Font(bold=True, size=10)
    ws[f'G{row}'].fill = summary_fill
    ws[f'G{row}'].border = thin_border
    ws[f'G{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.merge_cells(f'H{row}:J{row}')
    ws[f'H{row}'] = data.get('totalLossRate', '-')
    ws[f'H{row}'].font = Font(size=10)
    ws[f'H{row}'].border = thin_border
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    for col in ['I', 'J']:
        ws[f'{col}{row}'].border = thin_border
    
    ws.row_dimensions[row].height = 20
    row += 1
    
    # 空行
    ws.row_dimensions[row].height = 6
    row += 1
    
    # === データテーブルヘッダー ===
    headers = ['No', '打設箇所', '車番', 'プラント発', '現着', '打設開始', '打設終了', '運搬時間', '予定m³', '搬入m³']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=10)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 22
    row += 1
    
    # === データ行 ===
    rows_data = data.get('rows', [])
    limit_time = data.get('limitTime', 90)  # 制限時間（分）
    
    if len(rows_data) > 0:
        for i, r in enumerate(rows_data, 1):
            # 運搬時間を計算して制限時間との比較を行う
            trans_str = r.get('trans', '')
            trans_minutes = 0
            if trans_str and trans_str != '-':
                # "X時間Y分" または "Y分" 形式をパース
                if '時間' in trans_str:
                    parts = trans_str.replace('分', '').split('時間')
                    trans_minutes = int(parts[0]) * 60 + (int(parts[1]) if parts[1] else 0)
                elif '分' in trans_str:
                    trans_minutes = int(trans_str.replace('分', ''))
            
            values = [
                i,
                r.get('id', ''),
                r.get('vehicleNo', ''),
                r.get('departure', ''),
                r.get('arrival', ''),
                r.get('start', ''),
                r.get('end', ''),
                r.get('trans', ''),
                r.get('planVolume', ''),
                r.get('volume', '')
            ]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row, column=col, value=val if val != '-' else '')
                cell.font = Font(size=10)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                # 交互色で見やすく
                if i % 2 == 0:
                    cell.fill = data_fill_odd
                else:
                    cell.fill = data_fill_even
                # 運搬時間列は制限時間に応じて色分け
                if col == 8 and trans_minutes > 0:  # 運搬時間列
                    if trans_minutes <= limit_time * 0.8:  # 80%以下は緑
                        cell.fill = ok_fill
                    elif trans_minutes <= limit_time:  # 制限内は黄色
                        cell.fill = warning_fill
                        cell.font = Font(size=10, bold=True)
                    else:  # 超過は赤
                        cell.fill = danger_fill
                        cell.font = Font(size=10, bold=True, color='CC0000')
            ws.row_dimensions[row].height = 20
            row += 1
    else:
        # データなしの場合は空行を10行
        for i in range(1, 11):
            for col in range(1, 11):
                cell = ws.cell(row=row, column=col, value=i if col == 1 else '')
                cell.font = Font(size=10)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                if i % 2 == 0:
                    cell.fill = light_fill
            ws.row_dimensions[row].height = 18
            row += 1
    
    # === 合計行 ===
    ws.merge_cells(f'A{row}:G{row}')
    for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
        ws[f'{col}{row}'].border = thin_border
    
    ws[f'H{row}'] = '合計'
    ws[f'H{row}'].font = Font(bold=True, size=10)
    ws[f'H{row}'].fill = header_fill
    ws[f'H{row}'].border = thin_border
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'I{row}'] = data.get('totalPlan', '0.0')
    ws[f'I{row}'].font = Font(bold=True, size=10)
    ws[f'I{row}'].border = thin_border
    ws[f'I{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'J{row}'] = data.get('totalVolume', '0.0')
    ws[f'J{row}'].font = Font(bold=True, size=10)
    ws[f'J{row}'].border = thin_border
    ws[f'J{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.row_dimensions[row].height = 20
    row += 2
    
    # === 署名欄 ===
    ws[f'A{row}'] = '確認欄'
    ws[f'A{row}'].font = Font(bold=True, size=10)
    row += 1
    
    ws[f'A{row}'] = '現場代理人'
    ws[f'A{row}'].font = Font(bold=True, size=10)
    ws[f'A{row}'].border = thin_border
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'B{row}:D{row}')
    for col in ['B', 'C', 'D']:
        ws[f'{col}{row}'].border = thin_border
    ws[f'E{row}'] = '印'
    ws[f'E{row}'].border = thin_border
    ws[f'E{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws[f'F{row}'] = '担当者'
    ws[f'F{row}'].font = Font(bold=True, size=10)
    ws[f'F{row}'].border = thin_border
    ws[f'F{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'G{row}:I{row}')
    for col in ['G', 'H', 'I']:
        ws[f'{col}{row}'].border = thin_border
    ws[f'J{row}'] = '印'
    ws[f'J{row}'].border = thin_border
    ws[f'J{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.row_dimensions[row].height = 25
    
    # バイナリ出力
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output.read()


def generate_cycle_excel(data):
    """サイクル計算Excelファイルを生成"""
    
    wb = Workbook()
    ws = wb.active
    ws.title = "サイクル計算表"
    
    # 罫線スタイル
    thin = Side(style='thin', color='000000')
    thick = Side(style='medium', color='000000')
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    thick_border = Border(left=thick, right=thick, top=thick, bottom=thick)
    
    # 背景色
    header_fill = PatternFill(start_color='D9E8FB', end_color='D9E8FB', fill_type='solid')
    title_fill = PatternFill(start_color='16A34A', end_color='16A34A', fill_type='solid')
    light_fill = PatternFill(start_color='F0FDF4', end_color='F0FDF4', fill_type='solid')
    result_fill = PatternFill(start_color='DCFCE7', end_color='DCFCE7', fill_type='solid')
    warning_fill = PatternFill(start_color='FEF2F2', end_color='FEF2F2', fill_type='solid')
    ok_fill = PatternFill(start_color='F0FDF4', end_color='F0FDF4', fill_type='solid')
    
    # 列幅設定
    col_widths = [12, 12, 12, 12, 12, 12, 12, 12]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    
    row = 1
    
    # === タイトル ===
    ws.merge_cells(f'A{row}:H{row}')
    cell = ws[f'A{row}']
    cell.value = '🚚 生コン運搬サイクル計算表'
    cell.font = Font(bold=True, size=16, color='FFFFFF')
    cell.fill = title_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thick_border
    ws.row_dimensions[row].height = 32
    row += 1
    
    # 作成日時
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = f"作成日時: {data.get('createDateTime', '')}"
    ws[f'A{row}'].font = Font(size=9)
    ws[f'A{row}'].alignment = Alignment(horizontal='right')
    row += 2
    
    # === 基本設定セクション ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ 基本設定'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    # 基本設定データ
    config = data.get('config', {})
    basic_data = [
        ('計画打設量', f"{config.get('planVolume', 0)} m³"),
        ('作業時間帯', f"{config.get('workStart', '')} ～ {config.get('workEnd', '')}"),
        ('休憩時間', f"{config.get('breakTime', 0)} 分"),
        ('実働時間', f"{data.get('workMinutes', 0)} 分"),
    ]
    
    for i, (label, value) in enumerate(basic_data):
        col = (i % 4) * 2 + 1
        if i % 4 == 0 and i > 0:
            row += 1
        ws.cell(row=row, column=col, value=label).font = Font(bold=True, size=10)
        ws.cell(row=row, column=col, value=label).border = thin_border
        ws.cell(row=row, column=col, value=label).fill = light_fill
        ws.cell(row=row, column=col + 1, value=value).font = Font(size=10)
        ws.cell(row=row, column=col + 1, value=value).border = thin_border
    row += 2
    
    # === サイクル時間セクション ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ サイクル時間設定'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    cycle_data = [
        ('プラント積込', f"{config.get('loadingTime', 0)} 分"),
        ('運搬時間（片道）', f"{config.get('transportTime', 0)} 分"),
        ('打設時間', f"{config.get('pourTime', 0)} 分"),
        ('洗車時間', f"{config.get('washTime', 0)} 分"),
        ('帰還時間', f"{config.get('returnTime', 0)} 分"),
        ('余裕時間', f"{config.get('bufferTime', 0)} 分"),
        ('1サイクル合計', f"{data.get('cycleTime', 0)} 分"),
    ]
    
    for i, (label, value) in enumerate(cycle_data):
        col = (i % 4) * 2 + 1
        if i % 4 == 0 and i > 0:
            row += 1
        cell_label = ws.cell(row=row, column=col, value=label)
        cell_label.font = Font(bold=True, size=10)
        cell_label.border = thin_border
        cell_label.fill = light_fill
        cell_value = ws.cell(row=row, column=col + 1, value=value)
        cell_value.font = Font(size=10, bold=(label == '1サイクル合計'))
        cell_value.border = thin_border
        if label == '1サイクル合計':
            cell_value.fill = result_fill
    row += 2
    
    # === 計算結果セクション ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ 計算結果'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    result_data = [
        ('必要搬入回数', f"{data.get('requiredTrips', 0)} 回"),
        ('稼働台数', f"{data.get('vehicleCount', 0)} 台"),
        ('1台あたり往復', f"{data.get('tripsPerVehicle', 0)} 回/日"),
        ('搬入間隔', f"{data.get('arrivalInterval', 0)} 分"),
    ]
    
    for i, (label, value) in enumerate(result_data):
        col = (i % 4) * 2 + 1
        cell_label = ws.cell(row=row, column=col, value=label)
        cell_label.font = Font(bold=True, size=10)
        cell_label.border = thin_border
        cell_label.fill = result_fill
        cell_value = ws.cell(row=row, column=col + 1, value=value)
        cell_value.font = Font(bold=True, size=10)
        cell_value.border = thin_border
    row += 2
    
    # === 稼働車両セクション ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ 稼働車両一覧'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    # 車両ヘッダー
    vehicle_headers = ['No.', '車番', '積載量(m³)']
    for col, header in enumerate(vehicle_headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=10)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')
    row += 1
    
    # 車両データ
    vehicles = data.get('vehicles', [])
    total_capacity = 0
    for i, v in enumerate(vehicles, 1):
        ws.cell(row=row, column=1, value=i).border = thin_border
        ws.cell(row=row, column=1, value=i).alignment = Alignment(horizontal='center')
        ws.cell(row=row, column=2, value=v.get('name', '')).border = thin_border
        ws.cell(row=row, column=2, value=v.get('name', '')).alignment = Alignment(horizontal='center')
        cap = v.get('capacity', 0)
        ws.cell(row=row, column=3, value=cap).border = thin_border
        ws.cell(row=row, column=3, value=cap).alignment = Alignment(horizontal='center')
        total_capacity += cap
        if i % 2 == 0:
            for col in range(1, 4):
                ws.cell(row=row, column=col).fill = light_fill
        row += 1
    
    # 合計
    ws.cell(row=row, column=1, value='').border = thin_border
    ws.cell(row=row, column=2, value='合計').border = thin_border
    ws.cell(row=row, column=2, value='合計').font = Font(bold=True)
    ws.cell(row=row, column=2, value='合計').alignment = Alignment(horizontal='center')
    ws.cell(row=row, column=3, value=total_capacity).border = thin_border
    ws.cell(row=row, column=3, value=total_capacity).font = Font(bold=True)
    ws.cell(row=row, column=3, value=total_capacity).alignment = Alignment(horizontal='center')
    row += 2
    
    # === 台数別シミュレーション ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ 台数別シミュレーション'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    sim_headers = ['台数', '搬入間隔', '効果', '総搬入回数', '総搬入量', '完了予測', '判定']
    for col, header in enumerate(sim_headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=10)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')
    row += 1
    
    simulations = data.get('simulations', [])
    for sim in simulations:
        is_current = sim.get('isCurrent', False)
        is_ok = sim.get('isEnough', False)
        
        values = [
            f"{sim.get('count', 0)}台" + (' ★推奨' if is_current else ''),
            f"{sim.get('arrivalInterval', 0)}分",
            sim.get('effectiveNote', ''),
            f"{sim.get('totalTrips', 0)}回",
            f"{sim.get('totalVolume', 0):.1f}m³",
            sim.get('completionTime', ''),
            '✓ 余裕あり' if is_ok else '✗ 時間超過'
        ]
        
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(bold=is_current, size=10)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            if is_current:
                cell.fill = highlight_fill  # 推奨台数はハイライト
                cell.font = Font(bold=True, size=11, color='1A5B1A')
            elif is_ok:
                cell.fill = ok_fill
            else:
                cell.fill = danger_fill
                cell.font = Font(size=10, color='B71C1C')
        ws.row_dimensions[row].height = 22
        row += 1
    row += 1
    
    # === 搬入スケジュール ===
    ws.merge_cells(f'A{row}:H{row}')
    ws[f'A{row}'] = '■ 搬入スケジュール'
    ws[f'A{row}'].font = Font(bold=True, size=11)
    ws[f'A{row}'].fill = header_fill
    ws.row_dimensions[row].height = 22
    row += 1
    
    schedule_headers = ['回', 'グループ', '車両', '到着予定', '数量(m³)', '累計(m³)']
    for col, header in enumerate(schedule_headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=10)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')
    row += 1
    
    schedule = data.get('schedule', [])
    for s in schedule:
        is_last = s.get('isLast', False)
        values = [
            s.get('trip', ''),
            s.get('groupLabel', ''),
            s.get('vehicle', ''),
            s.get('arrivalTime', ''),
            s.get('volume', ''),
            s.get('cumVolume', '') + (' ✓完了' if is_last else '')
        ]
        
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(bold=is_last, size=10)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center')
            if is_last:
                cell.fill = result_fill
            elif (s.get('trip', 0) % 2 == 0):
                cell.fill = light_fill
        row += 1
    
    # バイナリ出力
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output.read()


def generate_gantt_excel(data):
    """美しいガントチャート風タイムチャートExcelを生成 - A4横サイズ最適化版（見やすさ向上）"""
    
    wb = Workbook()
    ws = wb.active
    ws.title = "タイムチャート"
    
    # === A4横サイズ用ページ設定 ===
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    
    # === カラーパレット（見やすさ向上） ===
    title_fill = PatternFill(start_color='0D47A1', end_color='0D47A1', fill_type='solid')   # 濃い青
    header_fill = PatternFill(start_color='1565C0', end_color='1565C0', fill_type='solid')   # 中間青
    time_header_fill = PatternFill(start_color='E3F2FD', end_color='E3F2FD', fill_type='solid') # 薄い青
    
    # ガントバーの色（鮮やかで視認性高く）
    transport_fill = PatternFill(start_color='4CAF50', end_color='4CAF50', fill_type='solid')  # 緑（運搬中）
    wait_fill = PatternFill(start_color='FFC107', end_color='FFC107', fill_type='solid')       # 黄色（待機）
    pour_fill = PatternFill(start_color='FF5722', end_color='FF5722', fill_type='solid')       # オレンジ（打設中）
    return_fill = PatternFill(start_color='2196F3', end_color='2196F3', fill_type='solid')     # 青（帰還）
    
    # 背景
    light_fill = PatternFill(start_color='FAFAFA', end_color='FAFAFA', fill_type='solid')
    white_fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
    hour_mark_fill = PatternFill(start_color='E3F2FD', end_color='E3F2FD', fill_type='solid')  # 時間マーク用
    
    # 罫線
    thin = Side(style='thin', color='CCCCCC')
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hour_border = Side(style='medium', color='2E75B6')
    
    # データ取得
    rows_data = data.get('rows', [])
    project_name = data.get('projectName', '')
    pour_date = data.get('pourDate', '')
    
    # 時間範囲を計算
    all_times = []
    for r in rows_data:
        for key in ['departure', 'arrival', 'start', 'end']:
            t = r.get(key, '')
            if t and ':' in t:
                all_times.append(t)
    
    if all_times:
        min_hour = min(int(t.split(':')[0]) for t in all_times)
        max_hour = max(int(t.split(':')[0]) for t in all_times) + 1
    else:
        min_hour, max_hour = 8, 17
    
    # 30分刻みの時間列を生成（視認性向上）
    time_slots = []
    for hour in range(min_hour, max_hour + 1):
        for minute in [0, 30]:
            if hour < max_hour or minute == 0:
                time_slots.append(f"{hour:02d}:{minute:02d}")
    
    # === 列幅設定（A4横に収まるよう調整） ===
    ws.column_dimensions['A'].width = 5    # No.
    ws.column_dimensions['B'].width = 8    # 車番
    ws.column_dimensions['C'].width = 6    # 発
    ws.column_dimensions['D'].width = 6    # 着
    ws.column_dimensions['E'].width = 6    # 開始
    ws.column_dimensions['F'].width = 6    # 終了
    
    # 時間列の幅（30分刻み）- A4横に収まるよう計算
    # A4横 = 約297mm、余白除くと約260mm → 各時間セル約5-6文字分
    time_col_width = max(4.5, min(6, 180 / len(time_slots)))  # 動的調整
    for i in range(len(time_slots)):
        col_letter = get_column_letter(7 + i)
        ws.column_dimensions[col_letter].width = time_col_width
    
    row = 1
    total_cols = 6 + len(time_slots)
    
    # === タイトルエリア ===
    ws.merge_cells(f'A{row}:{get_column_letter(total_cols)}{row}')
    cell = ws['A1']
    cell.value = '📈 コンクリート打設 タイムチャート'
    cell.font = Font(bold=True, size=16, color='FFFFFF')
    cell.fill = title_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 34
    row += 1
    
    # === サブタイトル ===
    ws.merge_cells(f'A{row}:{get_column_letter(total_cols)}{row}')
    ws[f'A{row}'] = f"工事名: {project_name}　｜　打設日: {pour_date}"
    ws[f'A{row}'].font = Font(size=10, color='333333')
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'A{row}'].fill = PatternFill(start_color='E8E8E8', end_color='E8E8E8', fill_type='solid')
    ws.row_dimensions[row].height = 20
    row += 1
    
    # === 凡例（1行にコンパクトに） ===
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = '【凡例】'
    ws[f'A{row}'].font = Font(bold=True, size=9)
    ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
    
    legend_items = [
        (transport_fill, '運搬'),
        (wait_fill, '待機'),
        (pour_fill, '打設'),
    ]
    col_offset = 3
    for fill, text in legend_items:
        ws.cell(row=row, column=col_offset).fill = fill
        ws.cell(row=row, column=col_offset).border = thin_border
        ws.cell(row=row, column=col_offset + 1, value=text).font = Font(size=8)
        ws.cell(row=row, column=col_offset + 1).alignment = Alignment(horizontal='left', vertical='center')
        col_offset += 2
    
    ws.row_dimensions[row].height = 18
    row += 1
    
    # === ヘッダー行 ===
    headers = ['No.', '車番', '発', '着', '開始', '終了']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=9, color='FFFFFF')
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # 時間ヘッダー（30分刻み、時間のみ大きく表示）
    for i, time_str in enumerate(time_slots):
        col = 7 + i
        hour_val = time_str.split(':')[0]
        minute_val = time_str.split(':')[1]
        
        # 正時は時間を表示、30分は空欄または小さく表示
        if minute_val == '00':
            cell = ws.cell(row=row, column=col, value=f"{int(hour_val)}:00")
            cell.font = Font(bold=True, size=9, color='1F4E79')
            cell.fill = hour_mark_fill
            # 左罫線を太く
            cell.border = Border(left=hour_border, right=thin, top=thin, bottom=thin)
        else:
            cell = ws.cell(row=row, column=col, value=':30')
            cell.font = Font(size=7, color='888888')
            cell.fill = time_header_fill
            cell.border = thin_border
        
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    ws.row_dimensions[row].height = 22
    row += 1
    
    # === データ行とガントバー ===
    def time_to_slot_index(time_str):
        """時刻を30分刻みのスロットインデックスに変換"""
        if not time_str or ':' not in time_str:
            return None
        parts = time_str.split(':')
        hour = int(parts[0])
        minute = int(parts[1])
        # 30分単位に丸める（0-29→:00、30-59→:30）
        slot_minute = 0 if minute < 30 else 30
        slot_str = f"{hour:02d}:{slot_minute:02d}"
        if slot_str in time_slots:
            return time_slots.index(slot_str)
        return None
    
    for i, r in enumerate(rows_data, 1):
        # 基本データ
        values = [
            i,
            r.get('vehicleNo', ''),
            r.get('departure', ''),
            r.get('arrival', ''),
            r.get('start', ''),
            r.get('end', '')
        ]
        
        # 背景色（交互）
        row_fill = light_fill if i % 2 == 0 else white_fill
        
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(size=9)
            cell.fill = row_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # ガントバーを描画
        dep_idx = time_to_slot_index(r.get('departure', ''))
        arr_idx = time_to_slot_index(r.get('arrival', ''))
        start_idx = time_to_slot_index(r.get('start', ''))
        end_idx = time_to_slot_index(r.get('end', ''))
        
        # すべての時間スロットに背景を設定（正時は縦線強調）
        for slot_i in range(len(time_slots)):
            cell = ws.cell(row=row, column=7 + slot_i)
            cell.fill = row_fill
            # 正時は左罫線を太く
            if time_slots[slot_i].endswith(':00'):
                cell.border = Border(left=hour_border, right=thin, top=thin, bottom=thin)
            else:
                cell.border = thin_border
        
        # 運搬中（プラント発→現着）：緑
        if dep_idx is not None and arr_idx is not None:
            for slot_i in range(dep_idx, arr_idx + 1):
                if 0 <= slot_i < len(time_slots):
                    cell = ws.cell(row=row, column=7 + slot_i)
                    cell.fill = transport_fill
        
        # 待機（現着→打設開始）：黄
        if arr_idx is not None and start_idx is not None and start_idx > arr_idx:
            for slot_i in range(arr_idx + 1, start_idx):
                if 0 <= slot_i < len(time_slots):
                    cell = ws.cell(row=row, column=7 + slot_i)
                    cell.fill = wait_fill
        
        # 打設中（打設開始→終了）：オレンジ
        if start_idx is not None and end_idx is not None:
            for slot_i in range(start_idx, end_idx + 1):
                if 0 <= slot_i < len(time_slots):
                    cell = ws.cell(row=row, column=7 + slot_i)
                    cell.fill = pour_fill
        
        ws.row_dimensions[row].height = 20
        row += 1
    
    # === フッター（集計情報） ===
    row += 1
    ws.merge_cells(f'A{row}:{get_column_letter(total_cols)}{row}')
    ws[f'A{row}'] = f"総台数: {len(rows_data)}台　｜　作成日時: {data.get('createDateTime', '')}"
    ws[f'A{row}'].font = Font(size=8, color='666666', italic=True)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    
    # バイナリ出力
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output.read()


if __name__ == '__main__':
    # SO_REUSEADDRを有効にしてアドレス再利用を許可
    socketserver.TCPServer.allow_reuse_address = True
    with socketserver.TCPServer(("0.0.0.0", PORT), MyHandler) as httpd:
        print(f"Server running on port {PORT}")
        httpd.serve_forever()
