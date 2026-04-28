"""
费用登记表自动填写 - 本地网页版
运行: python app.py
然后浏览器打开: http://localhost:5000
"""

from flask import Flask, request, send_file, jsonify
import os, shutil, tempfile, zipfile, re
from datetime import datetime, date
from lxml import etree
import pandas as pd
import numpy as np

app = Flask(__name__)

SHEET_MAP = {
    'DJJ BRISBANE':          '布里斯班',
    'DJJ BRISBANE PTY LTD':  '布里斯班卡',
    'DJJ EQUIPMENT':         '悉尼',
    'DJJ EQUIPMENT PTY LTD': '悉尼卡',
    'DJJ PERTH':             '珀斯',
    'DJJ PERTH PTY LTD':     '珀斯卡',
}

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
EXCEL_EPOCH = datetime(1899, 12, 30)

def datetime_to_serial(dt):
    if isinstance(dt, datetime):
        return (dt - EXCEL_EPOCH).days + (dt - EXCEL_EPOCH).seconds / 86400
    if isinstance(dt, date):
        return (datetime(dt.year, dt.month, dt.day) - EXCEL_EPOCH).days
    return None

def col_letter(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

def load_shared_strings(z):
    raw = z.read('xl/sharedStrings.xml')
    root = etree.fromstring(raw)
    strings = []
    for si in root.findall(f'{{{NS}}}si'):
        t = si.find(f'{{{NS}}}t')
        if t is not None and t.text is not None:
            strings.append(t.text)
        else:
            parts = si.findall(f'.//{{{NS}}}t')
            strings.append(''.join(p.text or '' for p in parts))
    return strings

def build_shared_strings_xml(strings):
    root = etree.Element('sst', xmlns=NS, count=str(len(strings)), uniqueCount=str(len(strings)))
    for s in strings:
        si = etree.SubElement(root, 'si')
        t  = etree.SubElement(si, 't')
        t.text = s
        if s and (s[0] == ' ' or s[-1] == ' '):
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def get_cell_value(c_el, shared_strings):
    t = c_el.get('t', '')
    v_el = c_el.find(f'{{{NS}}}v')
    if v_el is None or v_el.text is None:
        return None
    raw = v_el.text
    if t == 's':
        idx = int(raw)
        return shared_strings[idx] if idx < len(shared_strings) else ''
    if t == 'b':
        return raw == '1'
    try:
        return float(raw)
    except ValueError:
        return raw

def find_header_row_num(sheet_root, shared_strings):
    for row_el in sheet_root.findall(f'.//{{{NS}}}row'):
        vals = [get_cell_value(c, shared_strings) for c in row_el.findall(f'{{{NS}}}c')]
        if '日期' in vals and '流水号' in vals:
            return int(row_el.get('r'))
    return None

def make_cell(row, col, value, shared_strings, str_index):
    ref = f'{col_letter(col)}{row}'
    c = etree.Element('c', r=ref)
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    if isinstance(value, bool):
        c.set('t', 'b')
        v = etree.SubElement(c, 'v')
        v.text = '1' if value else '0'
    elif isinstance(value, (int, float)):
        v = etree.SubElement(c, 'v')
        v.text = repr(value)
    elif isinstance(value, (datetime, date)):
        serial = datetime_to_serial(value)
        if serial is None:
            return None
        c.set('s', '14')
        v = etree.SubElement(c, 'v')
        v.text = repr(int(serial))
    else:
        s = str(value)
        if s in ('', 'nan', 'None'):
            return None
        if s not in str_index:
            str_index[s] = len(shared_strings)
            shared_strings.append(s)
        c.set('t', 's')
        v = etree.SubElement(c, 'v')
        v.text = str(str_index[s])
    return c

def get_sheet_file_map(z):
    wb_rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rid_to_file = {}
    for rel in wb_rels.findall('{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
        if 'worksheet' in rel.get('Type', ''):
            rid_to_file[rel.get('Id')] = 'xl/' + rel.get('Target')
    wb = etree.fromstring(z.read('xl/workbook.xml'))
    result = {}
    for sheet in wb.findall(f'.//{{{NS}}}sheet'):
        name = sheet.get('name')
        rid  = sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        if rid in rid_to_file:
            result[name] = rid_to_file[rid]
    return result

def read_source_data(src_path, sheet_name):
    df_raw = pd.read_excel(src_path, sheet_name=sheet_name, header=None)
    hdr_idx = None
    for i, row in df_raw.iterrows():
        vals = list(row.values)
        if '日期' in vals and '流水号' in vals:
            hdr_idx = i
            break
    if hdr_idx is None:
        return None, None
    header = list(df_raw.iloc[hdr_idx].values)
    data = df_raw.iloc[hdr_idx + 1:].values.tolist()
    data = [r for r in data if any(
        v is not None and not (isinstance(v, float) and np.isnan(v)) for v in r)]
    return header, data

def update_worksheet(ws_xml_bytes, src_header, src_data, shared_strings):
    root = etree.fromstring(ws_xml_bytes)
    str_index = {s: i for i, s in enumerate(shared_strings)}
    header_row_num = find_header_row_num(root, shared_strings)
    if header_row_num is None:
        return ws_xml_bytes
    sheet_data = root.find(f'{{{NS}}}sheetData')
    if sheet_data is None:
        return ws_xml_bytes
    tgt_header_map = {}
    for row_el in sheet_data.findall(f'{{{NS}}}row'):
        if int(row_el.get('r')) == header_row_num:
            for c_el in row_el.findall(f'{{{NS}}}c'):
                val = get_cell_value(c_el, shared_strings)
                ref = c_el.get('r', '')
                col_str = re.sub(r'\d', '', ref)
                col_num = 0
                for ch in col_str:
                    col_num = col_num * 26 + (ord(ch) - 64)
                if val:
                    tgt_header_map[str(val)] = col_num
            break
    src_col_map = {}
    for i, name in enumerate(src_header):
        if name is not None and not (isinstance(name, float) and np.isnan(name)):
            src_col_map[str(name)] = i
    max_col = max(tgt_header_map.values()) if tgt_header_map else 20
    to_remove = [r for r in sheet_data.findall(f'{{{NS}}}row')
                 if int(r.get('r')) > header_row_num]
    for r in to_remove:
        sheet_data.remove(r)
    for i, src_row in enumerate(src_data):
        excel_row = header_row_num + 1 + i
        row_el = etree.SubElement(sheet_data, f'{{{NS}}}row')
        row_el.set('r', str(excel_row))
        cells_added = []
        for col_name, tgt_col in sorted(tgt_header_map.items(), key=lambda x: x[1]):
            if col_name in src_col_map:
                val = src_row[src_col_map[col_name]]
                c_el = make_cell(excel_row, tgt_col, val, shared_strings, str_index)
                if c_el is not None:
                    cells_added.append(c_el)
        if cells_added:
            for c_el in cells_added:
                row_el.append(c_el)
            row_el.set('spans', f'1:{max_col}')
        else:
            sheet_data.remove(row_el)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def process_files(src_path, tgt_path, out_path):
    log = []
    shutil.copy2(tgt_path, out_path)
    src_data_map = {}
    for src_name in SHEET_MAP:
        header, data = read_source_data(src_path, src_name)
        if header is not None:
            src_data_map[src_name] = (header, data)
            log.append(f"读取源表 '{src_name}'：{len(data)} 条记录")
    tmp_path = out_path + '.tmp'
    with zipfile.ZipFile(out_path, 'r') as z_in:
        shared_strings = load_shared_strings(z_in)
        sheet_file_map = get_sheet_file_map(z_in)
        sheets_to_update = {}
        for src_name, tgt_name in SHEET_MAP.items():
            if src_name not in src_data_map:
                continue
            if tgt_name not in sheet_file_map:
                continue
            ws_file = sheet_file_map[tgt_name]
            ws_xml = z_in.read(ws_file)
            sheets_to_update[tgt_name] = (ws_file, ws_xml, src_data_map[src_name])
        updated_sheets = {}
        for tgt_name, (ws_file, ws_xml, (src_hdr, src_data)) in sheets_to_update.items():
            new_xml = update_worksheet(ws_xml, src_hdr, src_data, shared_strings)
            updated_sheets[ws_file] = new_xml
            log.append(f"✅ {tgt_name}：写入 {len(src_data)} 条记录")
        new_ss_xml = build_shared_strings_xml(shared_strings)
        with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.infolist():
                if item.filename == 'xl/sharedStrings.xml':
                    z_out.writestr(item.filename, new_ss_xml)
                elif item.filename in updated_sheets:
                    z_out.writestr(item.filename, updated_sheets[item.filename])
                else:
                    z_out.writestr(item, z_in.read(item.filename))
    shutil.move(tmp_path, out_path)
    return log

HTML = '''<!DOCTYPE html>
<html lang="zh">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>费用登记表自动填写</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@300;400;500;700&family=Space+Mono:wght@400;700&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --bg: #0f1117;
    --surface: #1a1d27;
    --surface2: #22263a;
    --border: #2e3350;
    --accent: #4f8ef7;
    --accent2: #7c3aed;
    --success: #22c55e;
    --text: #e2e8f0;
    --muted: #64748b;
  }

  body {
    font-family: 'Noto Sans SC', sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 2rem;
    background-image: radial-gradient(ellipse at 20% 20%, rgba(79,142,247,0.08) 0%, transparent 60%),
                      radial-gradient(ellipse at 80% 80%, rgba(124,58,237,0.08) 0%, transparent 60%);
  }

  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 2.5rem;
    width: 100%;
    max-width: 560px;
    box-shadow: 0 25px 60px rgba(0,0,0,0.4);
  }

  .logo {
    font-family: 'Space Mono', monospace;
    font-size: 0.7rem;
    color: var(--accent);
    letter-spacing: 0.2em;
    text-transform: uppercase;
    margin-bottom: 0.5rem;
  }

  h1 {
    font-size: 1.6rem;
    font-weight: 700;
    margin-bottom: 0.4rem;
    background: linear-gradient(135deg, #e2e8f0, #94a3b8);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
  }

  .subtitle {
    color: var(--muted);
    font-size: 0.875rem;
    margin-bottom: 2rem;
    line-height: 1.5;
  }

  .upload-area {
    border: 2px dashed var(--border);
    border-radius: 12px;
    padding: 1.5rem;
    margin-bottom: 1rem;
    transition: all 0.2s;
    cursor: pointer;
    position: relative;
  }

  .upload-area:hover, .upload-area.dragover {
    border-color: var(--accent);
    background: rgba(79,142,247,0.05);
  }

  .upload-area input[type=file] {
    position: absolute;
    inset: 0;
    opacity: 0;
    cursor: pointer;
    width: 100%;
    height: 100%;
  }

  .upload-label {
    font-size: 0.75rem;
    color: var(--accent);
    font-family: 'Space Mono', monospace;
    letter-spacing: 0.05em;
    margin-bottom: 0.5rem;
    display: block;
  }

  .upload-name {
    font-size: 0.9rem;
    color: var(--text);
    font-weight: 500;
  }

  .upload-hint {
    font-size: 0.8rem;
    color: var(--muted);
    margin-top: 0.2rem;
  }

  .file-icon {
    font-size: 1.5rem;
    margin-bottom: 0.3rem;
  }

  .btn {
    width: 100%;
    padding: 0.9rem;
    border: none;
    border-radius: 10px;
    font-size: 1rem;
    font-weight: 700;
    font-family: 'Noto Sans SC', sans-serif;
    cursor: pointer;
    margin-top: 1.5rem;
    background: linear-gradient(135deg, var(--accent), var(--accent2));
    color: white;
    transition: all 0.2s;
    letter-spacing: 0.05em;
  }

  .btn:hover:not(:disabled) {
    transform: translateY(-1px);
    box-shadow: 0 8px 25px rgba(79,142,247,0.35);
  }

  .btn:disabled {
    opacity: 0.4;
    cursor: not-allowed;
  }

  .log-box {
    margin-top: 1.5rem;
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 1rem 1.2rem;
    font-family: 'Space Mono', monospace;
    font-size: 0.75rem;
    line-height: 1.8;
    display: none;
  }

  .log-box.show { display: block; }

  .log-item { color: var(--muted); }
  .log-item.success { color: var(--success); }
  .log-item.title { color: var(--text); font-weight: 700; margin-bottom: 0.3rem; }

  .spinner {
    display: inline-block;
    width: 16px; height: 16px;
    border: 2px solid rgba(255,255,255,0.3);
    border-top-color: white;
    border-radius: 50%;
    animation: spin 0.7s linear infinite;
    vertical-align: middle;
    margin-right: 8px;
  }
  @keyframes spin { to { transform: rotate(360deg); } }

  .divider {
    height: 1px;
    background: var(--border);
    margin: 1.5rem 0;
  }

  .mapping {
    font-size: 0.75rem;
    color: var(--muted);
    line-height: 1.7;
  }
  .mapping span { color: var(--accent); font-family: 'Space Mono', monospace; }
</style>
</head>
<body>
<div class="card">
  <div class="logo">DJJ Finance Tools</div>
  <h1>费用登记表自动填写</h1>
  <p class="subtitle">上传两个文件，一键自动将银行资金日报表数据填入费用登记表</p>

  <div class="upload-area" id="srcArea">
    <input type="file" id="srcFile" accept=".xlsx">
    <div class="file-icon">📊</div>
    <span class="upload-label">SOURCE · 源文件</span>
    <div class="upload-name" id="srcName">银行资金日报表（费用）.xlsx</div>
    <div class="upload-hint">点击或拖拽上传</div>
  </div>

  <div class="upload-area" id="tgtArea">
    <input type="file" id="tgtFile" accept=".xlsx">
    <div class="file-icon">📋</div>
    <span class="upload-label">TARGET · 目标文件</span>
    <div class="upload-name" id="tgtName">费用登记表模板.xlsx</div>
    <div class="upload-hint">点击或拖拽上传</div>
  </div>

  <button class="btn" id="runBtn" disabled onclick="run()">开始自动填写</button>

  <div class="log-box" id="logBox"></div>

  <div class="divider"></div>
  <div class="mapping">
    自动映射规则：<br>
    <span>DJJ BRISBANE</span> → 布里斯班 &nbsp;|&nbsp;
    <span>DJJ BRISBANE PTY LTD</span> → 布里斯班卡<br>
    <span>DJJ EQUIPMENT</span> → 悉尼 &nbsp;|&nbsp;
    <span>DJJ EQUIPMENT PTY LTD</span> → 悉尼卡<br>
    <span>DJJ PERTH</span> → 珀斯 &nbsp;|&nbsp;
    <span>DJJ PERTH PTY LTD</span> → 珀斯卡
  </div>
</div>

<script>
  const srcFile = document.getElementById('srcFile');
  const tgtFile = document.getElementById('tgtFile');
  const runBtn  = document.getElementById('runBtn');
  const logBox  = document.getElementById('logBox');

  function updateName(inputEl, nameEl) {
    inputEl.addEventListener('change', () => {
      if (inputEl.files[0]) {
        document.getElementById(nameEl).textContent = inputEl.files[0].name;
        checkReady();
      }
    });
  }
  updateName(srcFile, 'srcName');
  updateName(tgtFile, 'tgtName');

  function checkReady() {
    runBtn.disabled = !(srcFile.files[0] && tgtFile.files[0]);
  }

  async function run() {
    runBtn.disabled = true;
    runBtn.innerHTML = '<span class="spinner"></span>处理中，请稍候…';
    logBox.className = 'log-box show';
    logBox.innerHTML = '<div class="log-item title">⚙️ 正在处理...</div>';

    const fd = new FormData();
    fd.append('src', srcFile.files[0]);
    fd.append('tgt', tgtFile.files[0]);

    try {
      const res = await fetch('/process', { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json();
        logBox.innerHTML = `<div class="log-item" style="color:#f87171">❌ 错误：${err.error}</div>`;
        runBtn.innerHTML = '开始自动填写';
        runBtn.disabled = false;
        return;
      }
      const log = JSON.parse(res.headers.get('X-Log') || '[]');
      logBox.innerHTML = log.map(l =>
        `<div class="log-item ${l.includes('✅') ? 'success' : ''}">${l}</div>`
      ).join('') + '<div class="log-item success" style="margin-top:0.5rem">🎉 完成！文件已自动下载</div>';

      const blob = await res.blob();
      const url  = URL.createObjectURL(blob);
      const a    = document.createElement('a');
      a.href = url;
      a.download = '输出结果.xlsx';
      a.click();
    } catch(e) {
      logBox.innerHTML = `<div class="log-item" style="color:#f87171">❌ ${e.message}</div>`;
    }

    runBtn.innerHTML = '再次处理';
    runBtn.disabled = false;
  }
</script>
</body>
</html>'''

@app.route('/')
def index():
    return HTML

@app.route('/process', methods=['POST'])
def process():
    import json
    src_file = request.files.get('src')
    tgt_file = request.files.get('tgt')
    if not src_file or not tgt_file:
        return jsonify({'error': '请上传两个文件'}), 400

    with tempfile.TemporaryDirectory() as tmp:
        src_path = os.path.join(tmp, 'source.xlsx')
        tgt_path = os.path.join(tmp, 'target.xlsx')
        out_path = os.path.join(tmp, 'output.xlsx')
        src_file.save(src_path)
        tgt_file.save(tgt_path)

        try:
            log = process_files(src_path, tgt_path, out_path)
        except Exception as e:
            return jsonify({'error': str(e)}), 500

        response = send_file(out_path, as_attachment=True, download_name='输出结果.xlsx',
                             mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response.headers['X-Log'] = json.dumps(log, ensure_ascii=False)
        return response

if __name__ == '__main__':
    print("\n✅ 服务器启动成功！")
    print("📂 请用浏览器打开: http://localhost:5000\n")
    app.run(host='0.0.0.0', port=5000, debug=False)
