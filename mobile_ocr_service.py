import os
import re
import sys
import json
import time
import threading
import subprocess
from io import BytesIO
from PIL import Image
from flask import Flask, request, jsonify, render_template_string

# 延遲載入離線 RapidOCR（只在實際點擊拍照辨識時才載入模型，大幅縮短主程式啟動時間）
_ocr_engine = None


def _get_ocr_engine():
    global _ocr_engine
    if _ocr_engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_engine = RapidOCR()
    return _ocr_engine

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>地政戳章 📷 拍照自動辨識</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      background: #f0f4f8;
      color: #333;
      padding: 16px;
      display: flex;
      flex-direction: column;
      align-items: center;
      min-height: 100vh;
    }
    .card {
      background: white;
      border-radius: 16px;
      box-shadow: 0 4px 20px rgba(0,0,0,0.08);
      width: 100%;
      max-width: 420px;
      padding: 24px 20px;
      text-align: center;
    }
    h1 {
      font-size: 20px;
      color: #1a365d;
      margin-bottom: 8px;
    }
    p.subtitle {
      font-size: 13px;
      color: #718096;
      margin-bottom: 20px;
    }
    .preview-box {
      width: 100%;
      height: 240px;
      border: 2px dashed #cbd5e0;
      border-radius: 12px;
      display: flex;
      align-items: center;
      justify-content: center;
      margin-bottom: 20px;
      background: #f8fafc;
      overflow: hidden;
      position: relative;
    }
    .preview-box img {
      max-width: 100%;
      max-height: 100%;
      object-fit: contain;
    }
    .preview-placeholder {
      color: #a0aec0;
      font-size: 14px;
    }
    .btn {
      display: block;
      width: 100%;
      padding: 14px;
      font-size: 16px;
      font-weight: 600;
      border-radius: 10px;
      border: none;
      cursor: pointer;
      margin-bottom: 12px;
      transition: all 0.2s;
    }
    .btn-camera {
      background: linear-gradient(135deg, #2b6cb0, #2c5282);
      color: white;
    }
    .btn-camera:active { transform: scale(0.98); }
    .btn-submit {
      background: #38a169;
      color: white;
      display: none;
    }
    .btn-submit:disabled {
      background: #a0aec0;
      cursor: not-allowed;
    }
    .result-box {
      margin-top: 16px;
      padding: 14px;
      border-radius: 10px;
      background: #ebf8ff;
      border: 1px solid #bee3f8;
      text-align: left;
      font-size: 14px;
      display: none;
    }
    .result-box h3 {
      font-size: 15px;
      color: #2b6cb0;
      margin-bottom: 8px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .result-item {
      margin-bottom: 8px;
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .result-item span.label {
      color: #4a5568;
    }
    .result-item span.val {
      font-weight: bold;
      color: #2d3748;
      font-size: 15px;
    }
    .btn-pill {
      background: #edf2f7;
      border: 1px solid #cbd5e0;
      color: #2b6cb0;
      padding: 6px 14px;
      border-radius: 20px;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.2s;
    }
    .btn-pill.active {
      background: #2b6cb0;
      color: white;
      border-color: #2b6cb0;
    }
    .loading {
      display: none;
      font-size: 14px;
      color: #2b6cb0;
      margin-top: 10px;
    }
  </style>
</head>
<body>
  <div class="card">
    <h1>📄 地政公文戳章拍照辨識</h1>
    <p class="subtitle">草屯地政事務所 報表系統行動拍照端</p>

    <div class="preview-box" id="previewBox" onclick="document.getElementById('cameraInput').click()">
      <span class="preview-placeholder" id="placeholderText">📸 點擊拍照或從相簿選取</span>
      <img id="previewImg" style="display:none;" />
    </div>

    <input type="file" id="cameraInput" accept="image/*" capture="environment" style="display:none;" onchange="handleImageSelected(this)" />

    <button class="btn btn-camera" onclick="document.getElementById('cameraInput').click()">
      📷 開啟相機拍照
    </button>

    <button class="btn btn-submit" id="btnSubmit" onclick="uploadAndOCR()">
      🚀 上傳並離線辨識
    </button>

    <div class="loading" id="loadingDiv">⏳ 電腦端本機正在離線辨識中，請稍候...</div>

    <div class="result-box" id="resultBox">
      <h3>✅ 辨識成功！已同步至電腦</h3>
      <div class="result-item">
        <span class="label">📅 收件日期：</span>
        <span class="val" id="resDate">-</span>
      </div>
      <div id="monthOptionsDiv" style="margin-top: 6px; margin-bottom: 10px; display: none; text-align: left;">
        <div style="font-size: 12px; color: #4a5568; margin-bottom: 4px; font-weight: bold;">📌 點擊切換月份：</div>
        <div id="monthOptionsButtons" style="display: flex; gap: 8px; flex-wrap: wrap;"></div>
      </div>
      <div class="result-item">
        <span class="label">📑 收件字號：</span>
        <span class="val" id="resCase">-</span>
      </div>
      <div id="caseOptionsDiv" style="margin-top: 6px; display: none; text-align: left;">
        <div style="font-size: 12px; color: #4a5568; margin-bottom: 4px; font-weight: bold;">📌 點擊快速切換號數帶入電腦：</div>
        <div id="caseOptionsButtons" style="display: flex; gap: 8px; flex-wrap: wrap;"></div>
      </div>
      <p style="margin-top: 12px; font-size: 12px; color: #38a169; text-align: center;">電腦桌面程式已自動填入完成！</p>
    </div>
  </div>

  <script>
    let currentFile = null;
    let currentData = null;

    function handleImageSelected(input) {
      if (input.files && input.files[0]) {
        currentFile = input.files[0];
        const reader = new FileReader();
        reader.onload = function(e) {
          const img = document.getElementById('previewImg');
          img.src = e.target.result;
          img.style.display = 'block';
          document.getElementById('placeholderText').style.display = 'none';
          document.getElementById('btnSubmit').style.display = 'block';
          document.getElementById('resultBox').style.display = 'none';
          // 自動上傳
          uploadAndOCR();
        };
        reader.readAsDataURL(currentFile);
      }
    }

    function renderMonthOptions(options, selected, year, day) {
      const container = document.getElementById('monthOptionsButtons');
      container.innerHTML = '';
      if (!options || options.length <= 1) {
        document.getElementById('monthOptionsDiv').style.display = 'none';
        return;
      }
      document.getElementById('monthOptionsDiv').style.display = 'block';
      options.forEach(opt => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'btn-pill' + (opt === selected ? ' active' : '');
        btn.textContent = `${opt}月`;
        btn.onclick = async () => {
          document.querySelectorAll('#monthOptionsButtons .btn-pill').forEach(b => b.classList.remove('active'));
          btn.classList.add('active');
          document.getElementById('resDate').textContent = `${year || '--'}年${opt}月${day || '--'}日`;
          try {
            await fetch('/api/select_month?m=' + encodeURIComponent(opt));
          } catch(e) {}
        };
        container.appendChild(btn);
      });
    }

    function renderCaseOptions(options, selected, caseWord) {
      const container = document.getElementById('caseOptionsButtons');
      container.innerHTML = '';
      if (!options || options.length <= 1) {
        document.getElementById('caseOptionsDiv').style.display = 'none';
        return;
      }
      document.getElementById('caseOptionsDiv').style.display = 'block';
      options.forEach(opt => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'btn-pill' + (opt === selected ? ' active' : '');
        btn.textContent = opt;
        btn.onclick = async () => {
          document.querySelectorAll('#caseOptionsButtons .btn-pill').forEach(b => b.classList.remove('active'));
          btn.classList.add('active');
          document.getElementById('resCase').textContent = `${caseWord || ''}字第${opt}號`;
          try {
            await fetch('/api/select_case_no?no=' + encodeURIComponent(opt));
          } catch(e) {}
        };
        container.appendChild(btn);
      });
    }

    async function uploadAndOCR() {
      if (!currentFile) return;
      const btn = document.getElementById('btnSubmit');
      const loading = document.getElementById('loadingDiv');
      btn.disabled = true;
      loading.style.display = 'block';

      const formData = new FormData();
      formData.append('image', currentFile);

      try {
        const resp = await fetch('/api/ocr', {
          method: 'POST',
          body: formData
        });
        const res = await resp.json();
        loading.style.display = 'none';
        btn.disabled = false;

        if (res.status === 'ok') {
          currentData = res.data;
          const d = res.data;
          document.getElementById('resDate').textContent = `${d.year || '--'}年${d.month || '--'}月${d.day || '--'}日`;
          document.getElementById('resCase').textContent = `${d.case_word || ''}字第${d.case_no || ''}號`;
          renderMonthOptions(d.month_options, d.month, d.year, d.day);
          renderCaseOptions(d.case_options, d.case_no, d.case_word);
          document.getElementById('resultBox').style.display = 'block';
          btn.textContent = '🔄 重新拍照';
        } else {
          alert('辨識失敗：' + (res.message || '無法辨識內容'));
        }
      } catch (err) {
        loading.style.display = 'none';
        btn.disabled = false;
        alert('連線失敗，請檢查網路連線：' + err.message);
      }
    }
  </script>
</body>
</html>
"""

def get_cloudflared_path():
    """取得 cloudflared.exe 的路徑 (支援 PyInstaller 打包環境)"""
    if getattr(sys, 'frozen', False):
        base = getattr(sys, '_MEIPASS', '')
        bundled = os.path.join(base, "cloudflared.exe")
        if os.path.exists(bundled):
            return bundled
        exe_dir = os.path.dirname(sys.executable)
        local_exe = os.path.join(exe_dir, "cloudflared.exe")
        if os.path.exists(local_exe):
            return local_exe
    script_dir = os.path.dirname(os.path.abspath(__file__))
    p = os.path.join(script_dir, "cloudflared.exe")
    if os.path.exists(p):
        return p
    return "cloudflared"

from PIL import Image, ImageOps

def parse_stamp_data(image_bytes):
    """使用本機 RapidOCR 離線解析地政公文戳章（支援 EXIF 轉向、多角度自適應與多種戳章格式）"""
    try:
        raw_img = Image.open(BytesIO(image_bytes))
        img = ImageOps.exif_transpose(raw_img)
        if img.mode != 'RGB':
            img = img.convert('RGB')
    except Exception as e:
        return {"status": "error", "message": f"圖片格式無法解析：{e}"}

    # 最佳化圖片尺寸（長邊上限 2200px，保留手寫與修正帶微細筆觸）
    max_dim = max(img.width, img.height)
    if max_dim > 2200:
        scale = 2200.0 / max_dim
        img = img.resize((int(img.width * scale), int(img.height * scale)), Image.Resampling.LANCZOS)

    # 儲存除錯檔供檢視
    debug_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
    os.makedirs(debug_dir, exist_ok=True)
    try:
        img.save(os.path.join(debug_dir, "last_scanned_stamp.jpg"), quality=95)
    except Exception:
        pass

    # 多角度自適應偵測（手機拍照有時可能上下顛倒或橫向）
    best_result = None
    best_score = -1
    angles = [0, 90, 270, 180]
    ocr_engine = _get_ocr_engine()
    for angle in angles:
        curr = img if angle == 0 else img.rotate(angle, expand=True)
        res, _ = ocr_engine(curr)
        if not res:
            continue
        texts = [item[1].strip() for item in res]
        score = sum(1 for t in texts if any(k in t for k in ['年', '月', '日', '收件', '地政', '草屯', '字第', '複丈', '土地', '時', '分']))
        if score > best_score:
            best_score = score
            best_result = res
        if score >= 6:
            # 找到足夠多的關鍵字即判定方向正確
            break

    if not best_result:
        return {"status": "error", "message": "未能偵測到清晰文字，請對準戳章後重新拍照"}

    texts = [item[1].strip() for item in best_result]

    # 預先修正 OCR 字元誤辨識：
    # 將手寫 9 被誤辨為 q, g, Q, P 且後接 4~6 位數字之情形修正為 9（如 q8500 -> 98500）
    def fix_token_text(t):
        return re.sub(r'(^|[^\d])([qgQP])(\d{4,6})(?!\d)', lambda m: m.group(1) + '9' + m.group(3), t)

    cleaned_texts = [fix_token_text(t) for t in texts]
    full_text = " ".join(cleaned_texts)

    # 預先修正 11月 因修正帶被截斷或直立筆畫分離之情形（如 |1月, 115年1 1月, 1 1月）
    full_text = re.sub(r'([|lI!/])\s*1\s*月', '11月', full_text)
    full_text = re.sub(r'(\d{2,3})\s*年\s*1\s*(\d)\s*月', r'\1年 1\2月', full_text)
    full_text = re.sub(r'(\d{2,3})\s*年\s*1\s+1\s*月', r'\1年 11月', full_text)
    print(f"[OCR] 原始文字 (共 {len(texts)} 項): {texts}")
    print(f"[OCR] 修正後文字: {cleaned_texts}")

    data = {
        "year": "",
        "month": "",
        "day": "",
        "hour": "",
        "minute": "",
        "case_word": "草土",
        "case_no": "",
        "case_options": [],
        "month_options": [],
        "receiver": "",
        "raw_texts": texts
    }

    # 1. 解析民國年份
    m_y = re.search(r'(\d{2,3})\s*年', full_text)
    if m_y:
        data["year"] = m_y.group(1)
    else:
        for t in cleaned_texts:
            m = re.search(r'(\d{2,3})\s*年', t)
            if m:
                data["year"] = m.group(1)
                break
    if not data["year"]:
        for t in cleaned_texts:
            if re.fullmatch(r'1\d{2}', t):
                data["year"] = t
                break

    # 2. 解析月份與日期 (加入合理化範圍檢核：1<=月<=12, 1<=日<=31，排除 14月52日等不合理數字)
    # A. 先於 full_text 尋找
    m_full_md = re.search(r'(\d{1,2})\s*月\s*(\d{1,2})', full_text)
    if m_full_md:
        vm, vd = int(m_full_md.group(1)), int(m_full_md.group(2))
        if 1 <= vm <= 12 and 1 <= vd <= 31:
            data["month"] = f"{vm:02d}"
            data["day"] = f"{vd:02d}"

    # B. 分項尋找
    if not data["month"]:
        for t in cleaned_texts:
            m = re.search(r'(\d{1,2})\s*月\s*(\d{1,2})', t)
            if m:
                vm, vd = int(m.group(1)), int(m.group(2))
                if 1 <= vm <= 12 and 1 <= vd <= 31:
                    data["month"] = f"{vm:02d}"
                    data["day"] = f"{vd:02d}"
                    break

    if not data["month"]:
        for t in cleaned_texts:
            m = re.search(r'(\d{1,2})\s*[./\-]\s*(\d{1,2})', t)
            if m:
                vm, vd = int(m.group(1)), int(m.group(2))
                if 1 <= vm <= 12 and 1 <= vd <= 31:
                    data["month"] = f"{vm:02d}"
                    data["day"] = f"{vd:02d}"
                    break

    # 針對「11月」若被誤辨為「1月」進行智慧補全檢測：
    if data["month"] == "01":
        # 若 texts 中有年與 1 黏合 (如 115年1) 或隔鄰欄位有 1/| 或 full_text 包含 11月
        if any(re.search(r'年\s*1', t) for t in texts) or any('11月' in t for t in texts) or ' 1 1月' in full_text or '1 1月' in full_text or '11月' in full_text:
            data["month"] = "11"

    # 設定月份切換備選項 (如 11 與 01 方便一鍵切換)
    if data["month"] in ["01", "11"]:
        data["month_options"] = ["11", "01"] if data["month"] == "11" else ["01", "11"]
    elif data["month"]:
        data["month_options"] = [data["month"]]

    # 3. 收件時間：使用者要求無須辨識收件時間，保留為空字串

    # 4. 解析收件字別 (預設 草土，支援 草建、草收)
    for t in cleaned_texts:
        if any(w in t for w in ["早土", "草土", "草十", "草十字"]):
            data["case_word"] = "草土"
            break
        elif "草建" in t:
            data["case_word"] = "草建"
            break
        elif "草收" in t:
            data["case_word"] = "草收"
            break

    # 5. 解析號數 (使用 negative lookaround 避免中文字邊界漏抓，支援 98500, 99400 及區間)
    numbers = []
    for t in cleaned_texts:
        found = re.findall(r'(?<!\d)(\d{4,7})(?!\d)', t)
        for n in found:
            if n != data["year"] and n not in numbers:
                numbers.append(n)

    # 智慧補足：若第一個號碼為 4 位數（如 8500）且第二個號碼為 5 位數以 9 開頭（如 99400），
    # 判定首號乃手寫 9 遺漏或未識別，自動修正補上開頭 9 成為 98500
    for i in range(len(numbers)):
        if len(numbers[i]) == 4 and numbers[i].startswith(('8', '9')):
            if any(len(x) == 5 and x.startswith('9') for x in numbers):
                numbers[i] = '9' + numbers[i]

    if numbers:
        if len(numbers) >= 2:
            data["case_no"] = f"{numbers[0]}~{numbers[1]}"
            data["case_options"] = [f"{numbers[0]}~{numbers[1]}", numbers[1], numbers[0]]
        else:
            data["case_no"] = numbers[0]
            data["case_options"] = [numbers[0]]

    # 6. 收件人員：使用者要求無須辨識收件人員，保留為空字串

    # 記錄除錯 JSON
    try:
        with open(os.path.join(debug_dir, "last_ocr_debug.json"), "w", encoding="utf-8") as f:
            json.dump({"data": data, "raw_texts": texts}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return {"status": "ok", "data": data}

class MobileOCRServer:
    def __init__(self, port=5000, on_data_received=None):
        self.port = port
        self.on_data_received = on_data_received
        self.app = Flask(__name__)
        self.public_url = None
        self.tunnel_process = None
        self.latest_data = None
        self._setup_routes()

    def _setup_routes(self):
        @self.app.route('/')
        def index():
            return render_template_string(HTML_TEMPLATE)

        @self.app.route('/api/ocr', methods=['POST'])
        def api_ocr():
            if 'image' not in request.files:
                return jsonify({"status": "error", "message": "無上傳圖片"}), 400
            file = request.files['image']
            image_bytes = file.read()
            res = parse_stamp_data(image_bytes)
            if res.get("status") == "ok":
                self.latest_data = res["data"]
                if self.on_data_received:
                    self.on_data_received(res["data"])
            return jsonify(res)

        @self.app.route('/api/select_case_no', methods=['GET', 'POST'])
        def api_select_case_no():
            val = request.args.get('no', '').strip()
            if not val and request.is_json:
                val = request.json.get('no', '').strip()
            if val and self.latest_data:
                self.latest_data['case_no'] = val
                if self.on_data_received:
                    self.on_data_received(self.latest_data)
                return jsonify({"status": "ok", "selected": val})
            return jsonify({"status": "error"}), 400

        @self.app.route('/api/select_month', methods=['GET', 'POST'])
        def api_select_month():
            val = request.args.get('m', '').strip()
            if not val and request.is_json:
                val = request.json.get('m', '').strip()
            if val and self.latest_data:
                self.latest_data['month'] = val
                if self.on_data_received:
                    self.on_data_received(self.latest_data)
                return jsonify({"status": "ok", "selected_month": val})
            return jsonify({"status": "error"}), 400

        @self.app.route('/api/latest', methods=['GET'])
        def api_latest():
            return jsonify({"latest": self.latest_data})

    def start_server_in_thread(self):
        t = threading.Thread(target=lambda: self.app.run(host='0.0.0.0', port=self.port, debug=False, use_reloader=False), daemon=True)
        t.start()
        print(f"[MobileOCRServer] 本地服務已啟動在 http://127.0.0.1:{self.port}")

    def start_tunnel(self):
        """啟動 cloudflared tunnel 取得公網 HTTPS 網址"""
        cloudflared_path = get_cloudflared_path()
        cmd = [cloudflared_path, "tunnel", "--url", f"http://127.0.0.1:{self.port}"]
        self.tunnel_process = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1
        )

        # 監聽輸出抓取 https://*.trycloudflare.com
        for line in self.tunnel_process.stdout:
            match = re.search(r'https://[a-zA-Z0-9-]+\.trycloudflare\.com', line)
            if match:
                self.public_url = match.group(0)
                print(f"[MobileOCRServer] 取得公網網址：{self.public_url}")
                return self.public_url

        return None

    def stop(self):
        if self.tunnel_process:
            try:
                self.tunnel_process.terminate()
            except Exception:
                pass
            self.tunnel_process = None

if __name__ == "__main__":
    server = MobileOCRServer(port=5000)
    server.start_server_in_thread()
    url = server.start_tunnel()
    print("=" * 60)
    print(f"請用手機掃描或開啟網址：{url}")
    print("=" * 60)
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        server.stop()
