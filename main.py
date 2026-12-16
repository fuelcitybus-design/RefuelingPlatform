#==================================================================================
#Library imports
import os
import base64
import requests
from requests.auth import HTTPBasicAuth
import requests.exceptions
import gradio as gr
from datetime import datetime
from io import BytesIO
import re
import numpy as np
import cv2
from paddleocr import PaddleOCR
import tempfile
from PIL import Image as PILImage
from PIL import ImageDraw, ImageFont
from PIL.ExifTags import TAGS
import fnmatch

from pathlib import Path

FONT_PATH = Path(__file__).resolve().parent / "Roboto-Regular.ttf"

print("Font path:", FONT_PATH)
print("Exists:", FONT_PATH.exists())

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from datetime import datetime, date
import time
import traceback
import sys

#---------------------------------------------------------------------------------
#Setup environment for running Gradio interface
from fastapi import FastAPI
from fastapi.responses import JSONResponse
app = FastAPI()

# Hong Kong timezone
from zoneinfo import ZoneInfo

HK_TZ = ZoneInfo("Asia/Hong_Kong")

#---------------------------------------------------------------------------------
#Warm-up -er
def safe_request(url, method="get", retries=3, **kwargs):
    for attempt in range(retries):
        try:
            resp = getattr(requests, method)(url, **kwargs)
            resp.raise_for_status()
            return resp
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(2 ** attempt)  # exponential backoff
            else:
                raise

# --- Warm‑up hook ---
@app.on_event("startup")
async def warmup():
    try:
        # Example: ping a lightweight endpoint or Kudu
        safe_request(ROOT_FOLDER + "/healthcheck", auth=auth)
        print("Warm‑up completed")
    except Exception as e:
        print("Warm‑up failed:", e)

# --- Your routes / Gradio mount ---
@app.get("/healthcheck")
async def healthcheck():
    return {"status": "ok"}

#=====================================================================================================
# Custom JavaScript to inject into the front-end
# It checks browser online/offline status and attempts to ping the server
monitor_connection_js = """
function checkConnection() {
    const statusBar = document.getElementById("status-bar");
    if (!statusBar) return;

    function setOnline() {
        statusBar.innerHTML = "🟢 Connected to Server";
        statusBar.style.color = "#10B981"; // Green
    }

    function setOffline() {
        statusBar.innerHTML = "🔴 Session Disconnected / Offline";
        statusBar.style.color = "#EF4444"; // Red
    }

    // 1. Check basic browser connectivity
    if (!navigator.onLine) {
        setOffline();
        return;
    }

    // 2. Actively ping the backend to confirm the specific Gradio session is alive
    fetch(window.location.href, { method: 'HEAD', cache: 'no-store' })
        .then(response => {
            if (response.ok) {
                setOnline();
            } else {
                setOffline();
            }
        })
        .catch(() => {
            setOffline();
        });
}

// Start checking every 3 seconds once the application loads
setInterval(checkConnection, 3000);
"""

#========================================================================================================
# --- CONFIGURATION ---
# Replace these with your actual Azure App Service credentials
USERNAME = "$oil-tank-refueling"
PASSWORD = "E8F6BQT62Mt290N5fpK1sHAnQTnxPyvsD2vXAqmmClZnYkyYDQ1Du17aNNiK"
auth=HTTPBasicAuth(USERNAME, PASSWORD)
KUDU_HOST = "oil-tank-refueling-e8a5atdqg9fnh2et.scm.eastasia-01.azurewebsites.net"

ocr_model = PaddleOCR(
        lang="ch",
        use_doc_orientation_classify=False,
        use_doc_unwarping=False,
        use_textline_orientation=False,
        enable_mkldnn=False,   # valid flag for CPU acceleration
        )

os.environ["FLAGS_use_mkldnn"] = "0"

#Information parameters
locations = ["{請選擇}", "CFD創富", "CWD柴灣", "SHD小蠔灣", "SWD上環", "TCD東涌", "TKD將軍澳", "TMD屯門", "WCD黃竹坑", "WKD西九"]
depot_gps = [("CFD創富", 22.272764832109846, 114.24250389449965),
        ("CWD柴灣", 22.270758379558714, 114.24155512333564),
        ("SHD小蠔灣", 22.315893212234425, 113.99856865402481),
        ("SWD上環", 22.288271040384796, 114.15105773910038),
        ("TCD東涌", 22.28009953657451, 113.9394554386798),
        ("TKD將軍澳", 22.316949281155114, 114.25819879997607),
        ("TMD屯門", 22.383505220952447, 113.96928212236955),
        ("WCD黃竹坑", 22.248418440612717, 114.16227259618798),
        ("WKD西九", 22.329873814418242, 114.14657657248228)]

car_ids = ["{請選擇}","每日開油單", "第1車", "第2車", "第3車", "第4車", "第5車"]

tank_ids = ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸", "第7缸", "第8缸"]
tank_list = {"CFD創富": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸", "第7缸", "第8缸"],
        "CWD柴灣": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸"],
        "SHD小蠔灣": ["{請選擇}", "第1缸", "第2缸"],
        "SWD上環": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸"],
        "TCD東涌": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸"],
        "TKD將軍澳": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸"],
        "TMD屯門": ["{請選擇}", "第1缸", "第2缸", "第3缸", "第4缸", "第5缸", "第6缸"],
        "WCD黃竹坑": ["{請選擇}", "第1缸(廠外)", "第2缸(廠外)", "第3缸(廠內)"],
        "WKD西九": ["{請選擇}", "第1缸", "第2缸", "第3缸"]}

tab_names = ["每日開油單","車牌","車廠油錶前", "油尺前", "封條(旗仔)", "油車油錶前","開始入缸", "舉起喉餘油", "完成入缸", "油車油錶後", "車廠油錶後", "油尺後", "收據"]
tab_list_S = {
        "{請選擇}": [],
        "CFD創富": ["車廠油錶前", "油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "車廠油錶後", "油尺後", "收據"],
        "CWD柴灣": ["車牌", "車廠油錶前",  "封條(旗仔)", "油車油錶前", "開始入缸", "舉起喉餘油", "完成入缸", "油車油錶後",  "車廠油錶後", "收據"],
        "SHD小蠔灣": ["油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據"],
        "SWD上環": ["車廠油錶前",  "封條(旗仔)", "油車油錶前", "油車油錶後", "車廠油錶後", "收據"],
        "TCD東涌": ["油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據"],
        "TKD將軍澳": ["油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據"],
        "TMD屯門": ["油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據"],
        "WCD黃竹坑": ["油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據"],
        "WKD西九": ["車廠油錶前", "封條(旗仔)", "油車油錶前", "油車油錶後", "車廠油錶後", "收據"]}

tab_list_Export = [ "車廠油錶前", "封條(旗仔)", "油車油錶前", "油車油錶後", "車廠油錶後", "收據" ]
tab_list_Export_alt = [ "油尺前", "封條(旗仔)", "油車油錶前", "油車油錶後", "油尺後", "收據" ]

adjust_key = {
        "CFD創富": "CFD2026!",
        "CWD柴灣": "CWD2026@",
        "SHD小蠔灣": "SHD2026#",
        "SWD上環": "SWD2026$",
        "TCD東涌": "TCD2026%",
        "TKD將軍澳": "TKD2026^",
        "TMD屯門": "TMD2026&",
        "WCD黃竹坑": "WCD2026*",
        "WKD西九": "WKD2026("
        }

required_tabs = ["油車油錶前", "油車油錶後"]
forced_check = False
ROOT_FOLDER = f"https://{KUDU_HOST}/api/vfs/data"
ROOT_FOLDER_WM = f"https://{KUDU_HOST}/api/vfs/data_WM"
ABNORMAL_COPY_ROOT = f"https://{KUDU_HOST}/api/vfs/abnormal_copies"

# =========================================================================================================================
HTTP_TIMEOUT = 12  # seconds

def http_get_json(url, timeout=HTTP_TIMEOUT, attempts=2):
    for attempt in range(attempts):
        try:
            with requests.Session() as s:
                s.auth = auth
                s.headers.update({"User-Agent": "RefuelingUploader/1.0"})
                r = s.get(url, timeout=timeout)
                status = r.status_code
                data = None
                try:
                    data = r.json()
                except Exception:
                    data = None
                try:
                    r.close()
                except Exception:
                    pass
                return status, data
        except requests.exceptions.RequestException as e:
            print(f"[http_get_json] attempt {attempt+1} error fetching {url}: {e}", file=sys.stderr)
            time.sleep(0.25 * (attempt + 1))
    return None, None

def http_put_status(url, data=None, timeout=HTTP_TIMEOUT, attempts=2, session=None):
    client = session or requests.Session()
    client.auth = auth
    client.headers.update({"User-Agent": "RefuelingUploader/1.0"})

    for attempt in range(attempts):
        try:
            response = client.put(url, data=data, timeout=timeout)
            status = response.status_code
            response.close()

            if status in (200, 201, 204):
                return status

            print(
                f"[http_put_status] HTTP {status} for {url}",
                file=sys.stderr,
                flush=True
            )

        except requests.exceptions.RequestException as e:
            print(
                f"[http_put_status] attempt {attempt + 1} failed: {e}",
                file=sys.stderr,
                flush=True
            )

        if attempt < attempts - 1:
            time.sleep(0.5)

    return None


###Module 1/O: Uploader camera forced setting
def prefer_back_camera():
    custom_html = """
    <script>
    const originalGetUserMedia = navigator.mediaDevices.getUserMedia.bind(navigator.mediaDevices);

    navigator.mediaDevices.getUserMedia = (constraints) => {
      if (!constraints.video.facingMode) {
        constraints.video.facingMode = { ideal: "environment" };
      }
      constraints.video.zoom = { exact: 1.1 };

      return originalGetUserMedia(constraints);
    };



    const TANK_DROPDOWN_IDS = ['tank_dropdown_uploader', 'tank_dropdown_history'];


    function isTankDropdownInput(el) {
      while (el && el !== document) {
        if (TANK_DROPDOWN_IDS.includes(el.id)) {
          return true;
        }
        el = el.parentElement;
      }
      return false;
    }

    function blockTankDropdownTyping(e) {
      if (!isTankDropdownInput(e.target)) {
        return;
      }
      const allowedKeys = [
        'ArrowDown', 'ArrowUp', 'Enter', 'Escape',
        'Tab', 'Shift', 'Control', 'Alt', 'Meta'
      ];
      if (allowedKeys.includes(e.key)) {
        return;
      }
      e.preventDefault();
      e.stopPropagation();
    }

    function blockTankDropdownPaste(e) {
      if (!isTankDropdownInput(e.target)) {
        return;
      }
      e.preventDefault();
      e.stopPropagation();
    }

    function initTankDropdownBlocker() {
      if (window._tankDropdownBlockerInitialized) {
        return;
      }
      window._tankDropdownBlockerInitialized = true;

      document.addEventListener('keydown', blockTankDropdownTyping, true);
      document.addEventListener('input', (e) => {
        if (isTankDropdownInput(e.target) && e.target.tagName === 'INPUT') {
          e.target.value = e.target._lastGoodValue || '';
        }
      }, true);
      document.addEventListener('paste', blockTankDropdownPaste, true);

      setTimeout(() => {
        TANK_DROPDOWN_IDS.forEach(id => {
          const tankInput = document.querySelector(`#${id} input[type="text"]`);
          if (tankInput) {
            tankInput._lastGoodValue = tankInput.value;
            tankInput.value = tankInput._lastGoodValue;
          }
        });
      }, 300);
    }

    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', initTankDropdownBlocker);
    } else {
      initTankDropdownBlocker();
    }
    </script>
    """
    return custom_html

#===========================================================================================
##Module 1: Image Uploader
global active_tabs
active_tabs = []
global tank_choices
tank_choices = []
global confirmed_location
global confirmed_car
global confirmed_tank
global capture_times
capture_times = {}

#Extract image metadata under "upload" mode for timestamp
def get_exif_datetime(img_or_path):
    try:
        if isinstance(img_or_path, PILImage.Image):
            img = img_or_path
        else:
            img = PILImage.open(img_or_path)

        exif = img.getexif()
        if not exif:
            return None

        # EXIF tag IDs
        dt_original = exif.get(36867)  # DateTimeOriginal
        if dt_original:
            return str(dt_original)

        dt = exif.get(306)  # DateTime
        if dt:
            return str(dt)

        return None
    except Exception as e:
        print(f"[EXIF] {e}")
        return None

#Timestamp extraction
def process_image(img, tab_name):
    if img is None:
        return None

    timestamp = get_exif_datetime(img)
    if not timestamp:
        timestamp = datetime.now(HK_TZ).strftime("%Y-%m-%d %H:%M:%S")

    capture_times[tab_name] = timestamp
    return timestamp
    

def prepare_upload_image(date, img, max_height=400, quality=75):
    """
    Convert an uploaded image into a small RGB JPEG byte payload.
    Processing happens before the network upload so mobile devices
    do not retain large image buffers during network requests.
    """
    max_height=400
    quality = 100
    if tab_name == "收據":
        max_height=1600
        quality=90
    else:
        max_height=400
        quality = 50
    
    if not isinstance(img, PILImage.Image):
        img = PILImage.fromarray(np.asarray(img))

    img = img.convert("RGB")

    original_width, original_height = img.size

    if original_height > max_height:
        new_width = max(
            1,
            round(original_width * max_height / original_height)
        )
        img = img.resize(
            (new_width, max_height),
            PILImage.Resampling.LANCZOS
        )

    buffer = BytesIO()
    img.save(
        buffer,
        format="JPEG",
        quality=quality,
        optimize=True,
        progressive=True
    )
    return buffer.getvalue(), (original_width, original_height), img.size

def to_date(val):
        if isinstance(val, datetime):
            return val.date()
        if isinstance(val, date):
            return val
        if isinstance(val, (int, float)):  # Unix timestamp (e.g., from Gradio/time.time())
            return datetime.fromtimestamp(val).date()
        val = val[:10].replace(":", "-")
        if isinstance(val, str):
            # Grab the first 10 characters assuming "YYYY-MM-DD..." format
            return datetime.strptime(val[:10], "%Y-%m-%d").date()
        return None

def add_timestamp(date, image_bytes, timestamp, location, quality = 75):
    if to_date(date) != to_date(timestamp):
        return None
    max_height=400
    quality = 100
    if tab_name == "收據":
        max_height=1600
        quality=90
    else:
        max_height=400
        quality = 50
    img = PILImage.open(BytesIO(image_bytes)).convert("RGB")
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype(str(FONT_PATH), 30)
    except:
        font = ImageFont.load_default()
    text = f"{location[:3]} ** {timestamp}"
    # Get text size first
    bbox = draw.textbbox((0, 0), text, font=font)
    
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]
    
    # Bottom-left placement
    padding_x = 6
    padding_y = 4
    
    x = 10
    y = img.height - text_height - 10
    
    # Recalculate bbox at actual draw position
    bbox = draw.textbbox((x, y), text, font=font)
    
    draw.rectangle(
        (
            bbox[0] - padding_x,
            bbox[1] - padding_y,
            bbox[2] + padding_x,
            bbox[3] + padding_y,
        ),
        fill="black",
    )
    
    draw.text(
        (x, y),
        text,
        fill="white",
        font=font,
    )
    
    buffer = BytesIO()
    img.save(
        buffer,
        format="JPEG",
        quality=quality,
        optimize=True,
        progressive=True
    )
    return buffer.getvalue()
    

# Single synchronous save handler (no global messages)
def save_images(date, location, car_id, tank_id, receipt_input, *images, request=None):
    start_ts = datetime.now().isoformat()

    try:
        client_repr = "unknown"
        if request and getattr(request, "client", None):
            client_repr = f"{request.client.host}:{request.client.port}"

        #Initial info selection validation
        if (
            not location
            or location == "{請選擇}"
            or not car_id
            or car_id == "{請選擇}"
            or not tank_id
            or tank_id == "{請選擇}"
        ):
            return "⚠️警告：確保已輸入地點，車號，缸號"

        if confirmed_location != location or confirmed_car != car_id or confirmed_tank != tank_id:
            return "⚠️警告：地點/車號/缸號有更改，請按「確認選擇」以便鎖定(不會刪除現存網站上的照片)"

        tank_choices_local = tank_list.get(location, [])
        if not tank_choices_local or tank_id not in tank_choices_local:
            if not(car_id == "每日開油單" and tank_id == "每日開油單"):
                return f"⚠️警告：無效的缸號 \"{tank_id}\""
        
        uploaded_tabs = [
            tab_names[i]
            for i, img in enumerate(images)
            if img is not None
        ]
        #Initial check for status without uploading
        prefix = f"{location}/{car_id}_{tank_id}"
        today = datetime.now().strftime("%Y-%m-%d")
        base_url = f"{ROOT_FOLDER}/{today}/{prefix}/"
        status, items = http_get_json(base_url)
        detected_tabs_exist = []
        if status in (200, 201):
            items = items or []
            existing_files = [
                item.get("name")
                for item in items
                if item.get("name")
                and item.get("mime") != "inode/directory"
            ]
            for filename in existing_files:
                name, _ = os.path.splitext(filename)
                if name:
                    detected_tabs_exist.append(name)
                if "油車油錶前" in name and "油車油錶前" not in detected_tabs_exist:
                    detected_tabs_exist.append("油車油錶前")
                if "油車油錶後" in name and "油車油錶後" not in detected_tabs_exist:
                    detected_tabs_exist.append("油車油錶後")
                if "收據" in name and "收據" not in detected_tabs_exist:
                    detected_tabs_exist.append("收據")
        location_required_tabs = tab_list_S.get(location, [])
        missing = [
                        tab
                        for tab in location_required_tabs
                        if tab not in detected_tabs_exist
                    ]
        
        if not uploaded_tabs:
            if car_id == "每日開油單" and detected_tabs_exist == []:
                return f"⚠️警告：沒有選擇任何照片\nℹ️此車已上傳總共{len(detected_tabs_exist)} 張照片\n⚠️請上傳 每日開油單."
            elif car_id != "每日開油單" and missing:
                return f"⚠️警告：沒有選擇任何照片\nℹ️此車已上傳總共{len(detected_tabs_exist)} 張照片\n⚠️請上傳{', '.join(missing)}."
            else:
                return f"⚠️警告：沒有選擇任何照片\nℹ️此車已上傳總共{len(detected_tabs_exist)} 張照片，所需照片已全部上載。"

        print(
            f"[{start_ts}] save_images START "
            f"location={location} car={car_id} tank={tank_id} "
            f"client={client_repr}",
            file=sys.stderr,
            flush=True
        )
        
        # Prepare all images before network operations.
        prepared_images = {}

        for i, img in enumerate(images):
            if img is None:
                continue
            tab_name = tab_names[i]
            
            try:
                if "收據" in tab_name:
                    jpeg_data, original_size, resized_size = prepare_upload_image(
                        date, img, max_height=1600, quality=90
                    )
                else:
                    jpeg_data, original_size, resized_size = prepare_upload_image(date, img)

                print(
                    f"[{datetime.now().isoformat()}] "
                    f"{tab_name}: {original_size[0]}x{original_size[1]} "
                    f"-> {resized_size[0]}x{resized_size[1]} "
                    f"({len(jpeg_data) / 1024:.1f} KB)",
                    file=sys.stderr,
                    flush=True
                )

                prepared_images[tab_name] = jpeg_data

            except Exception as exc:
                print(
                    f"[save_images] Failed to prepare {tab_name}: {exc}",
                    file=sys.stderr,
                    flush=True
                )

        prefix = f"{location}/{car_id}_{tank_id}"
        today = datetime.now().strftime("%Y-%m-%d")
        base_url = f"{ROOT_FOLDER}/{today}/{prefix}/"
        base_url_WM = f"{ROOT_FOLDER_WM}/{today}/{prefix}/"

        status, items = http_get_json(base_url)

        if status is None:
            return "🛜網絡錯誤：無法連接到儲存伺服器（目錄檢查失敗）"

        detected_tabs_exist = []

        if status in (200, 201):
            items = items or []

            existing_files = [
                item.get("name")
                for item in items
                if item.get("name")
                and item.get("mime") != "inode/directory"
            ]

            for filename in existing_files:
                name, _ = os.path.splitext(filename)

                if name:
                    detected_tabs_exist.append(name)

                if "油車油錶前" in name and "油車油錶前" not in detected_tabs_exist:
                    detected_tabs_exist.append("油車油錶前")

                if "油車油錶後" in name and "油車後" not in detected_tabs_exist:
                    detected_tabs_exist.append("油車油錶後")

                if "收據" in name and "收據" not in detected_tabs_exist:
                    detected_tabs_exist.append("收據")

        elif status == 404:
            created = False
            #Store the image in kudu within 3 attempts
            for attempt in range(3):
                put_status = http_put_status(base_url, data=b"")

                if put_status in (200, 201, 204):
                    created = True
                    break

                time.sleep(0.5)

            if not created:
                return "❌錯誤：無法建立資料夾"

        else:
            put_status = http_put_status(base_url, data=b"")

            if put_status not in (200, 201, 204):
                return "❌錯誤：無法建立資料夾"
                
        saved = []
        messages_local = []

        # Reuse one HTTP session for all images.
        with requests.Session() as upload_session:
            upload_session.auth = auth
            upload_session.headers.update({
                "User-Agent": "RefuelingUploader/1.0"
            })

            for tab_name, jpeg_data in prepared_images.items():
                # Highlighted: distinguish the receipt filename from its tab name
                if tab_name == "收據":
                    receipt_value = str(receipt_input or "").strip()
                    if not receipt_value:
                        stored_tab_name = f"收據"
                        messages_local.append("⚠️收據照片需要輸入收據數值，請在「修改」補上數據")
                    stored_tab_name = f"收據_{receipt_value}"
                else:
                   stored_tab_name = tab_name
                    
                if tab_name in detected_tabs_exist:
                    messages_local.append(f"⚠️跳過已上傳照片 {tab_name}")
                    continue
                if tab_name not in tab_list_S.get(location):
                    if not(car_id == "每日開油單" and tank_id == "每日開油單"):
                        #messages_local.append(f"⚠️{location}不需要照片 {tab_name}")
                        continue

                #Uploading watermarked image
                filepath = f"{base_url_WM}{stored_tab_name}.jpg"
                jpeg_data_WM = add_timestamp(
                    date,
                    jpeg_data,
                    capture_times.get(tab_name, ""),
                    location
                )
                if jpeg_data_WM == None:
                    messages_local.append(f"⚠️{tab_name}照片拍照日期不乎，無法上載。")
                    continue
                upload_status = http_put_status(
                    filepath,
                    data=jpeg_data_WM,
                    attempts=2,
                    session=upload_session
                )
                
                #Upload normal image
                # Highlighted: receipt filename includes the receipt value
                filepath = f"{base_url}{stored_tab_name}.jpg"
                upload_status = http_put_status(
                    filepath,
                    data=jpeg_data,
                    attempts=2,
                    session=upload_session
                )
                if upload_status in (200, 201, 204):
                    saved.append(tab_name)
                    detected_tabs_exist.append(tab_name)
                    messages_local.append(f"✅已上傳: {stored_tab_name}")
                else:
                    messages_local.append(
                        f"❌錯誤：{stored_tab_name} 上傳失敗. "
                        f"HTTP {upload_status or 'N/A'}"
                    )

                
                if not(upload_status in (200, 201, 204)):
                    messages_local.append(
                        f"❌錯誤：{stored_tab_name} 時間紀錄上傳失敗. "
                        f"HTTP {upload_status or 'N/A'}"
                    )
        
        location_required_tabs = tab_list_S.get(location, [])
        missing = [
                        tab
                        for tab in location_required_tabs
                        if tab not in detected_tabs_exist
                    ]
        if saved:
            if missing and car_id != "每日開油單":
                messages_local.append(
                    f"✅已上傳 {len(saved)} 張新照片\n"
                    f"ℹ️已為此車上傳總共{len(detected_tabs_exist)} 張照片\n"
                    f"⚠️請上傳{', '.join(missing)}."
                )
            else:
                messages_local.append(
                    f"✅已上傳 {len(saved)} 張新照片\n"
                    f"✅已為此車上傳總共{len(detected_tabs_exist)} 張照片，所需照片已全部上載。\n"
                )
        elif not messages_local:
            if len(location_required_tabs) != len(detected_tabs_exist):
                messages_local.append(f"⚠️警告：沒有新照片\n"
                                      f"ℹ️已為此車上傳總共{len(detected_tabs_exist)} 張照片\n"
                                      f"⚠️請上傳{', '.join(missing)}.")
            else:
                messages_local.append(f"⚠️警告：沒有新照片\n"
                                      f"✅已為此車上傳總共{len(detected_tabs_exist)} 張照片，所需照片已全部上載。")
                                      
                                      
        if not saved and missing:
            if not(car_id == "每日開油單" and tank_id == "每日開油單"):
                messages_local.append(
                        f"⚠️請上傳{', '.join(missing)}.\n"
                        f"ℹ️已為此車上傳總共{len(detected_tabs_exist)} 張照片\n"
                    )

        result_text = "\n".join(messages_local)
        result_text = f"{result_text}\n[{datetime.now().isoformat()}]"

        print(
            f"[{datetime.now().isoformat()}] "
            f"RETURNING: {result_text!r}",
            file=sys.stderr,
            flush=True
        )

        return result_text

    except Exception as exc:
        tb = traceback.format_exc()
        print(
            f"[save_images] Exception: {exc}\n{tb}",
            file=sys.stderr,
            flush=True
        )
        return f"❌未知錯誤: {str(exc)}"



def nearest(gps):
    if "Allow" in gps:
        return "{請選擇}"
    lat, lon = map(float, gps.strip("[]").split(","))
    d = lambda c: (lat-c[1])**2 + (lon-c[2])**2
    return min(depot_gps, key=d)[0]

def update_tank_dropdown(location, car):
    global tank_choices
    tank_choices = tank_list.get(location, ["{請選擇}"])
    if car == "每日開油單":
        return gr.update(
            choices=["每日開油單"],
            value="每日開油單",
            label="缸號",
            interactive=True
        )
    else:
        return gr.update(
            choices=tank_choices,
            value=tank_choices[0],
            label="缸號",
            interactive=True
        )

def toggle_ui_components(location, car, tank):
    global active_tabs, confirmed_location, confirmed_car, confirmed_tank
    confirmed_location = location
    confirmed_car = car
    confirmed_tank = tank
    active_tabs = tab_list_S.get(location, [])
    msg = ""
    tab_updates = [gr.update(visible=False) for _ in tab_names]  
    
    if location != "{請選擇}" and car != "{請選擇}" and tank != "{請選擇}":
        tab_updates = []
        if car == "每日開油單":   
            for tab in tab_names:
                if tab == "每日開油單":
                    tab_updates.append(gr.update(visible=True))
                else:
                    tab_updates.append(gr.update(visible=False))
                
        else:
            for tab in tab_names:
                tab_updates.append(gr.update(visible=(tab in active_tabs)))
            
        save_btn_update = gr.update(visible=True)
        prev_btn_update = gr.update(visible=True)
        next_btn_update = gr.update(visible=True)
        receipt_input_update = gr.update(visible=True)

        #Reset selection to the first valid tab of the new location
        
        first_idx = ""
        if active_tabs:
            try:
                first_idx = tab_names.index(active_tabs[0])
            except ValueError:
                first_idx = None
        
        if car == "每日開油單":
            try:
                first_idx = tab_names.index("每日開油單")
            except ValueError:
                first_idx = None
        
        tabs_update = gr.update(selected=first_idx)
        msg = "ℹ️在以上方格拍照或上載相關相片，上載前務必確認地點、車號、缸號正確，可分開多次上載"
    else:
        tab_updates = [gr.update(visible=False) for _ in tab_names]
        save_btn_update = gr.update(visible=False)
        prev_btn_update = gr.update(visible=False)
        next_btn_update = gr.update(visible=False)
        tabs_update = gr.update(selected=None)
        msg = "⚠️警告：確保已輸入地點，車號，缸號"

    return [msg] + tab_updates + [save_btn_update, prev_btn_update, next_btn_update, tabs_update, receipt_input_update]

def toggle_tabs(location, car, tank):
    active_tabs_local = tab_list_S.get(location, [])
    if location != "{請選擇}" and car != "{請選擇}" and tank != "{請選擇}":
        updates = [gr.update(visible=(tab in active_tabs_local)) for tab in tab_names]
        info_msg = "Start uploading images"
    else:
        updates = [gr.update(visible=False) for _ in tab_names]
        info_msg = "Please select"
    return updates

def toggle_save(location, car, tank):
    if location != "{請選擇}" and car != "{請選擇}" and tank != "{請選擇}":
        return gr.update(visible=True)
    else:
        return gr.update(visible=False)

def set_current(idx):
    return idx

def next_tab(current, location):
    active_tabs_local = tab_list_S.get(confirmed_location, [])
    if not active_tabs_local:
        return gr.Tabs(selected=None), current
    active_indices = [tab_names.index(tab) for tab in active_tabs_local]
    try:
        pos = active_indices.index(current)
    except ValueError:
        pos = 0
    nxt = active_indices[(pos + 1) % len(active_indices)]
    return gr.Tabs(selected=nxt), nxt

def prev_tab(current, location):
    active_tabs_local = tab_list_S.get(confirmed_location, [])
    if not active_tabs_local:
        return gr.Tabs(selected=None), current
    active_indices = [tab_names.index(tab) for tab in active_tabs_local]
    try:
        pos = active_indices.index(current)
    except ValueError:
        pos = 0
    nxt = active_indices[(pos - 1) % len(active_indices)]
    return gr.Tabs(selected=nxt), nxt
        

#============================================================================================================================================================


# Module 2: History functions

def get_car_ids(date, location):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        BASE_URL = f"{ROOT_FOLDER_WM}/{date_str}/{location}/"
        candidates = requests.get(BASE_URL, auth=auth, timeout=10)
        car_id = []
        if candidates.status_code == 200:
            items = candidates.json()
            for item in items:
                if item.get("mime") == "inode/directory":
                    folder_name = item.get("name", "")
                    parts = folder_name.split("_")
                    if len(parts) >= 1:
                        car_id.append(parts[0])
            return sorted(set(car_id))
        else:
            return []
    except Exception:
        return []


def get_tank_names(date, location, id):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        BASE_URL = f"{ROOT_FOLDER_WM}/{date_str}/{location}/"
        candidates = requests.get(BASE_URL, auth=auth, timeout=10)
        tank = []
        if candidates.status_code == 200:
            items = candidates.json()
            for item in items:
                if item.get("mime") == "inode/directory":
                    folder_name = item.get("name", "")
                    parts = folder_name.split("_")
                    if len(parts) >= 2 and id == parts[0]:
                        tank.append(parts[1])
            return tank
        else:
            return []
    except Exception:
        return []

def find_jpg_images(date, location, id, tank):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        url = f"{ROOT_FOLDER_WM}/{date_str}/{location}/{id}_{tank}/"
        gallery_items = []

        response = requests.get(url, auth=HTTPBasicAuth(USERNAME, PASSWORD), timeout=10)
        if response.status_code != 200:
            return [], f"❌ 錯誤：無法存取儲存伺服器: HTTP {response.status_code}"

        files_json = response.json()
        os.makedirs("kudu_cache", exist_ok=True)

        for item in files_json:
            if item.get("mime") == "inode/directory":
                continue

            filename = item.get("name", "")
            file_url = url + filename

            file_response = requests.get(file_url, auth=auth, timeout=10)
            if file_response.status_code == 200:
                local_cache_path = os.path.join("kudu_cache", filename)
                with open(local_cache_path, "wb") as f:
                    f.write(file_response.content)
                gallery_items.append((local_cache_path, filename))

        if not gallery_items:
            return [], "⚠️連接成功，但這資料來沒有相片"

        return gallery_items, f"✅成功從儲存伺服器存取 {len(gallery_items)}組相片"

    except Exception as e:
        return [], f"❌錯誤：存取檔案結構時出錯: {str(e)}"


def assign_tanks(date, location, id):
    # Validate inputs early
    if not id or id in ["請選擇", "沒有記錄"]:
        return (
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            "⚠️警告：請先選取有效車號"
        )

    tanks = get_tank_names(date, location, id)

    if isinstance(tanks, str):
        return (
            [], "❌錯誤信號",
            [], "❌錯誤信號",
            [], "❌錯誤信號",
            [], "❌錯誤信號",
            tanks
        )

    if not tanks:
        # No tanks found: return empty galleries immediately
        return (
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            "⚠️警告：沒有相關紀錄"
        )

    galleries_data = []
    labels = []

    for i in range(4):
        if i < len(tanks):
            tank_name = tanks[i]
            gallery_items, msg = find_jpg_images(date, location, id, tank_name)
            galleries_data.append(gallery_items)
            labels.append(f"Tank: {tank_name}")
        else:
            galleries_data.append([])
            labels.append("沒有紀錄")

    tank_names_str = ", ".join(tanks)
    msg = f"✅找到 {len(tanks)} 組紀錄: {tank_names_str}"

    return (
        galleries_data[0], labels[0],
        galleries_data[1], labels[1],
        galleries_data[2], labels[2],
        galleries_data[3], labels[3],
        msg
    )

def update_car_dropdown(date, location):
    try:
        car_ids_list = get_car_ids(date, location)
        if car_ids_list:
            car_update = gr.update(choices=["請選擇"] + car_ids_list, value="請選擇")
        else:
            car_update = gr.update(choices=["沒有記錄"], value="沒有記錄")

        tank_reset = [
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            [], "⚠️沒有紀錄",
            "⚠️警告：請先選取有效車號"
        ]

        return (car_update, *tank_reset)
    except Exception:
        return (
            gr.update(choices=["錯誤"], value="錯誤"),
            [], "❌錯誤",
            [], "❌錯誤",
            [], "❌錯誤",
            [], "❌錯誤",
            "❌錯誤：無法載入資料"
        )


def update_all(date, location, car):
    try:
        g1, l1, g2, l2, g3, l3, g4, l4, msg = assign_tanks(date, location, car)
        return g1, l1, g2, l2, g3, l3, g4, l4, msg
    except Exception:
        return (
            [], "❌錯誤",
            [], "❌錯誤",
            [], "❌錯誤",
            [], "❌錯誤",
            "❌錯誤：無法載入資料"
        )

def clear_tanks():
    return [], "No Tank", [], "No Tank", [], "No Tank", [], "No Tank", "⚠️警告：請先選取有效車號"


#=========================================================================================================================


###Module 3: Adjustor
global date_a
global location_a
global cartank_a
global image_a
global selected_option
date_a = ""
location_a = ""
cartank_a = ""
image_a = ""
selected_option = ""

def get_image_ids(date, location, car):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        BASE_URL = f"{ROOT_FOLDER_WM}/{date_str}/{location}/{car}/"
        response = requests.get(BASE_URL, auth=auth, timeout=10)
        if response.status_code == 200:
            items = response.json()
            filenames = [
                item["name"]
                for item in items
                if item.get("mime") != "inode/directory"
            ]
            return sorted(set(filenames))
        return []

    except Exception:
        return []

def get_caradjust_ids(date, location):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        BASE_URL = f"{ROOT_FOLDER_WM}/{date_str}/{location}/"
        candidates = requests.get(BASE_URL, auth=auth, timeout=10)
        car_id = []
        if candidates.status_code == 200:
            items = candidates.json()
            for item in items:
                if item.get("mime") == "inode/directory":
                    folder_name = item.get("name", "")
                    car_id.append(folder_name)
            return sorted(set(car_id))
        else:
            return []
    except Exception:
        return []



def update_caradjust_dropdown(date, location):
    try:
        car_ids_list = get_caradjust_ids(date, location)
        if car_ids_list:
            car_update = gr.update(choices=["{請選擇}"] + car_ids_list, value="{請選擇}")
        else:
            car_update = gr.update(choices=["沒有記錄"], value="沒有記錄")

        return car_update
    except Exception:
        return (
            gr.update(choices=["錯誤"], value="錯誤")
        )


def update_image_dropdown(date, location, car):
    try:
        image_ids_list = get_image_ids(date, location, car)
        if image_ids_list:
            image_update = gr.update(choices=["{請選擇}"] + image_ids_list, value="{請選擇}")                
        else:
            image_update = gr.update(choices=["沒有記錄"], value="沒有記錄")

        return image_update
    except Exception:
        return (
            gr.update(choices=["錯誤"], value="錯誤")
        )

def update_preview(date, location, car, image):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        filename = image
        url = f"{ROOT_FOLDER_WM}/{date_str}/{location}/{car}/{filename}"
        print(
                    url,
                    file=sys.stderr,
                    flush=True
                )
        response = requests.get(url, auth=auth, timeout=10)
        if response.status_code == 200:
            os.makedirs("kudu_cache", exist_ok=True)
            local_cache_path = os.path.join("kudu_cache", filename)
            with open(local_cache_path, "wb") as f:
                f.write(response.content)
            return [local_cache_path]  # For Gallery
        return []
    except Exception as e:
        print(f"Preview Error: {e}")
        return []

def update_gallery_newPreview(date, location, car, tank, image):
    try:
        date_str = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
        filename = find_storage_image_filename(
            ROOT_FOLDER_WM, date_str, location, car, tank, image
        )
        if not filename:
            return []

        url = f"{ROOT_FOLDER_WM}/{date_str}/{location}/{car}_{tank}/{filename}"
        response = requests.get(url, auth=auth, timeout=10)
        if response.status_code != 200:
            return []

        os.makedirs("kudu_cache", exist_ok=True)
        local_cache_path = os.path.join("kudu_cache", filename)
        with open(local_cache_path, "wb") as f:
            f.write(response.content)
        return [local_cache_path]
    except Exception as e:
        print(f"Preview Error: {e}")
        return []


def kudu_swap_images(source_url, destination_url, timeout=15):
    """Swap two Kudu files, or move the existing file if only one exists."""

    def get_file(url):
        response = requests.get(url, auth=auth, timeout=timeout)
        if response.status_code == 404:
            return None
        response.raise_for_status()
        return response.content

    def put_file(url, content):
        response = requests.put(
            url,
            data=content,
            auth=auth,
            headers={"If-Match": "*"},
            timeout=timeout,
        )
        response.raise_for_status()

    def delete_file(url):
        response = requests.delete(
            url,
            auth=auth,
            headers={"If-Match": "*"},
            timeout=timeout,
        )
        response.raise_for_status()

    if source_url.rstrip("/") == destination_url.rstrip("/"):
        return "Same path; nothing to do."

    source_data = get_file(source_url)
    destination_data = get_file(destination_url)

    if source_data is None and destination_data is None:
        return False

    if source_data is not None and destination_data is not None:
        put_file(source_url, destination_data)
        try:
            put_file(destination_url, source_data)
        except Exception:
            # Attempt to restore the source if the second write fails.
            put_file(source_url, source_data)
            return False
        return True

    if source_data is not None:
        put_file(destination_url, source_data)
        delete_file(source_url)
        return True

    return False


def delete_kudu_image(file_url):
    try:
        response = requests.delete(
            file_url,
            auth=auth,
            headers={"If-Match": "*"},
            timeout=10,
        )
        response.raise_for_status()
        print(f"Deleted: {file_url}")
        return True
    except requests.RequestException as exc:
        print(f"Failed to delete {file_url}: {exc}")
        return False


def find_storage_image_filename(root_folder, date_str, location, car, tank, image):
    """Resolve a meter-image category to an existing filename in storage."""
    meter_names = ("油車油錶前", "油車油錶後")
    marker = next((name for name in meter_names if name in (image or "")), None)

    if marker is None:
        return image if image and image.lower().endswith((".jpg", ".jpeg")) else f"{image}.jpg"

    folder_url = f"{root_folder}/{date_str}/{location}/{car}_{tank}/"
    status, items = http_get_json(folder_url)

    if status not in (200, 201) or not items:
        return None

    candidates = [
        item.get("name", "")
        for item in items
        if item.get("mime") != "inode/directory"
        and marker in item.get("name", "")
        and item.get("name", "").lower().endswith((".jpg", ".jpeg"))
    ]

    if not candidates:
        return None

    # Prefer the canonical filename, then any matching stored variant.
    candidates.sort(key=lambda name: (name != f"{marker}.jpg", name))
    return candidates[0]
    

def password_check(option, location, location_new,password_1,password_2):
    print(
                    f"{option},{location},{location_new},{password_1},{password_2}, {adjust_key[location]}",
                    file=sys.stderr,
                    flush=True
                )
    if option == "調換照片":
        if location != location_new and location_new != "{請選擇}":
            print(
                    f"Hi",
                    file=sys.stderr,
                    flush=True
                )
            if password_1 != adjust_key[location]:
                print(
                    f"FAH",
                    file=sys.stderr,
                    flush=True
                )
                return False
            if password_2 != adjust_key[location_new]:
                print(
                    f"DAMN",
                    file=sys.stderr,
                    flush=True
                )
                return False
    if password_1 != adjust_key[location]:
        print(
                    f"AH",
                    file=sys.stderr,
                    flush=True
                )
        return False
    return True
    

def option_director(date, location, cartank, image, option):
    global date_a
    global location_a
    global cartank_a
    global image_a
    global selected_option
    msg = ""
    selected_option = ""
    date_a = date
    location_a = location
    cartank_a = cartank
    image_a = image
    vis_toggle = [0,0,0,0,0,0,0,0,0,0]
    if image == None or image == "沒有記錄":
        msg = "⚠️警告：請選擇有效照片"
    else:
        if option == "調換照片":
            selected_option = option
            for i in range(6):
                vis_toggle[i] = 1
            vis_toggle[7] = 1
            vis_toggle[8] = 1
            vis_toggle[9] = 1
            msg = "ℹ️調換照片：選擇調換對象"
        elif option == "改數值":
            if not("油車油錶" in image or "收據" in image):
                msg = "⚠️警告：此照片並非此修正方法適用對象"
            else:
                selected_option = option
                vis_toggle[6] = 1
                vis_toggle[7] = 1
                vis_toggle[9] = 1
                msg = "ℹ️改數值：輸入新油數"
        elif option == "刪除照片":
            selected_option = option
            vis_toggle[7] = 1
            vis_toggle[9] = 1
            msg = "ℹ️刪除照片：確認刪除這張相片？(按 確認修改)"
        else:
            selected_option = ""
            msg = "⚠️警告：請選擇修改方法"

    return (
            gr.update(visible=bool(vis_toggle[0])),
            gr.update(visible=bool(vis_toggle[1])),
            gr.update(visible=bool(vis_toggle[2])),
            gr.update(visible=bool(vis_toggle[3])),
            gr.update(visible=bool(vis_toggle[4])),
            gr.update(visible=bool(vis_toggle[5])),
            gr.update(visible=bool(vis_toggle[6])),
            gr.update(visible=bool(vis_toggle[7])),
            gr.update(visible=bool(vis_toggle[8])),
            gr.update(visible=bool(vis_toggle[9])),
            msg
          )

def adjust_execute(date, location, car, image, date_new, location_new, car_new, tank_new, image_new, value_adjust, password_1, password_2, option):
    date = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
    date_new = datetime.fromtimestamp(date_new).strftime('%Y-%m-%d')
    image_original_N = f"{ROOT_FOLDER}/{date}/{location}/{car}/{image}"
    image_original_WM = f"{ROOT_FOLDER_WM}/{date}/{location}/{car}/{image}"
    image_new_N = f"{ROOT_FOLDER}/{date_new}/{location_new}/{car_new}_{tank_new}/{image_new}.jpg"
    image_new_WM = f"{ROOT_FOLDER_WM}/{date_new}/{location_new}/{car_new}_{tank_new}/{image_new}.jpg"
    global date_a
    global location_a
    global cartank_a
    global image_a
    global selected_option
    if date_a != date and location_a != location and cartank_a != car and image_a != image and option != selected_option:
        return f"⚠️警告：有更改照片目標，請確認"
    
    if password_check(option, location,location_new,password_1,password_2) == False:
        if option == "調換照片":
            return f"⚠️警告：密碼錯誤\nℹ️若選擇「調換照片」並要調換兩個廠之間的照片，請輸入兩組密碼，否則一組就可以"
        else:
            return f"⚠️警告：密碼錯誤"
    
    if option == "調換照片":
        target_marker = next(
            (
                marker for marker in ("油車油錶前", "油車油錶後")
                if marker in (image_new or "")
            ),
            None,
        )

        if target_marker:
            # Use the actual stored variant if present; otherwise use a
            # canonical filename so the swap can move the source into place.
            target_filename_N = (
                find_storage_image_filename(
                    ROOT_FOLDER, date_new, location_new, car_new, tank_new, image_new
                )
                or f"{target_marker}.jpg"
            )
            target_filename_WM = (
                find_storage_image_filename(
                    ROOT_FOLDER_WM, date_new, location_new, car_new, tank_new, image_new
                )
                or f"{target_marker}.jpg"
            )
        else:
            target_filename_N = image_new
            target_filename_WM = image_new
            if not image_new.lower().endswith((".jpg", ".jpeg")):
                target_filename_N += ".jpg"
                target_filename_WM += ".jpg"

        image_new_N = (
            f"{ROOT_FOLDER}/{date_new}/{location_new}/"
            f"{car_new}_{tank_new}/{target_filename_N}"
        )
        image_new_WM = (
            f"{ROOT_FOLDER_WM}/{date_new}/{location_new}/"
            f"{car_new}_{tank_new}/{target_filename_WM}"
        )

        N_swap = kudu_swap_images(image_original_N, image_new_N)
        WM_swap = kudu_swap_images(image_original_WM, image_new_WM)
        file_list = [image_original_N, image_new_N, image_original_WM, image_new_WM]
        for item in file_list:
            filename = item.rsplit("/", 1)[-1]
            if "油車油錶前" in filename:
                canonical_name = "油車油錶前.jpg"
            elif "油車油錶後" in filename:
                canonical_name = "油車油錶後.jpg"
            elif "收據" in filename:
                canonical_name = "收據.jpg"
            else:
                continue

            if filename != canonical_name:
                folder_url = item.rsplit("/", 1)[0]
                if kudu_name_exists(folder_url, filename):
                    kudu_rename(item, canonical_name)
        
        if N_swap == True and WM_swap == True:
            return  f"✅成功調換照片: {date}/{location}/{car}/{image} & {date_new}/{location_new}/{car_new}_{tank_new}/{image_new}.jpg\nℹ️若調換「油車油錶」請重新進行AI處理。"
        else:
            return f"⚠️警告：非完整/無法調換照片: {date}/{location}/{car}/{image} & {date_new}/{location_new}/{car_new}_{tank_new}/{image_new}.jpg"
            
    elif option == "改數值":
        if "油車油錶前" in image:
            value_tab = "油車油錶前"
        elif "油車油錶後" in image:
            value_tab = "油車油錶後"
        elif "收據" in image:
            value_tab = "收據"
        else:
            return "⚠️警告：此照片並非此修正方法適用對象"

        value_text = str(value_adjust or "").strip()
        if not value_text.isdigit():
            return "⚠️警告：新油數必須是非負整數"

        new_name = f"{value_tab}_{int(value_text)}.jpg"

        # Avoid renaming a file onto itself (which could delete it).
        if image.rsplit("/", 1)[-1] == new_name:
            return f"ℹ️新油數與現有數值相同，無需修改：{new_name}"

        normal_folder = image_original_N.rsplit("/", 1)[0]
        watermarked_folder = image_original_WM.rsplit("/", 1)[0]

        try:
            if (
                kudu_name_exists(normal_folder, new_name)
                or kudu_name_exists(watermarked_folder, new_name)
            ):
                return f"⚠️警告：檔名 {new_name} 已存在，為避免覆蓋其他照片，未作修改"

            # kudu_rename returns the destination URL on success, not True.
            kudu_rename(image_original_N, new_name)
            kudu_rename(image_original_WM, new_name)
            return f"✅成功更改數值: {date}/{location}/{car}/{new_name}"
        except requests.RequestException as exc:
            return f"⚠️警告：更改數值失敗，請檢查原照片及目標檔名是否存在。({exc})"
        
    elif option == "刪除照片":
        N_delete = delete_kudu_image(image_original_N)
        WM_delete = delete_kudu_image(image_original_WM)
        if N_delete == True and WM_delete == True:
            return  f"✅成功删除照片: {date}/{location}/{car}/{image}"
        else:
            return f"⚠️警告：非完整/無法删除照片: {date}/{location}/{car}/{image}"
            
    else:    
        return []

#=========================================================================================================================


###Module 4: AI proessor function
abnormal_count = 0

def update_image_adjust_dropdown(location, car):
    if location == "{請選擇}":
        return gr.update(
            choices="",
            value="",
            label="照名",
            interactive=False
        )
    image_choices = tab_list_S.get(location, ["{請選擇}"])
    if car == "每日開油單":
        return gr.update(
            choices=["每日開油單"],
            value="每日開油單",
            label="缸號",
            interactive=True
        )
    else:
        return gr.update(
            choices=image_choices,
            value=image_choices[0],
            label="照名",
            interactive=True
        )

# Image Enhancement
def auto_adjust_brightness_contrast(img_cv, clip_limit=2.0, tile_grid_size=(8,8)):
    lab = cv2.cvtColor(img_cv, cv2.COLOR_BGR2LAB)
    l, a, b = cv2.split(lab)
    clahe = cv2.createCLAHE(clipLimit=clip_limit, tileGridSize=tile_grid_size)
    l_adjusted = clahe.apply(l)
    lab_adjusted = cv2.merge([l_adjusted, a, b])
    adjusted_cv = cv2.cvtColor(lab_adjusted, cv2.COLOR_LAB2BGR)
    return adjusted_cv

def area(bbox):
    bbox = np.array(bbox, dtype=np.int64)
    x1, y1, x2, y2 = bbox
    return abs((x2-x1)*(y2-y1))

# =====================================================================
# OCR from Kudu
def ocr_from_kudu(file_url):
    resp = requests.get(file_url, auth=auth)
    resp.raise_for_status()
    file_bytes = np.frombuffer(resp.content, np.uint8)
    image = cv2.imdecode(file_bytes, cv2.IMREAD_COLOR)

    h, w, c = image.shape
    image = cv2.resize(image, (400, int(400 * h / float(w))), interpolation=cv2.INTER_AREA)
    image = auto_adjust_brightness_contrast(image)

    result = ocr_model.predict(image)
    for res in result:
        text = res["rec_texts"]
        conf = res["rec_scores"]
        box = res["rec_boxes"]
        result_list = []
        for i in range(len(text)):
            num = re.sub(r'[.,]', '', text[i])
            if conf[i] > 0.8 and num.isdigit():
                if int(num) < 100000:
                    result_list.append([int(num), round(conf[i], 3), box[i], area(box[i])])
        result_list = sorted(result_list, key=lambda x: x[3], reverse=True)
        if not result_list:
            return 0
        for x, _, _, _ in result_list:
            if 0 < x < 10: continue
            elif x > 30000: continue
            else: return str(x)
        return str(0)

def extract_date_from_file_url(file_url):
    parts = [part for part in file_url.split("/") if part]
    return next(
        (
            part for part in parts
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}", part)
        ),
        None,
    )

def save_abnormal_copy_once(file_url, location, filename):
    """Copy an abnormal image to Kudu once, using a stable destination filename."""
    folder_url = f"{ABNORMAL_COPY_ROOT}/{location}"
    date = extract_date_from_file_url(file_url)
    tank_car = file_url.split("/")[-2]
    copy_name = f"{date}_{location}_{tank_car}_{filename}"
    folder_response = requests.get(
        f"{folder_url}/",
        auth=auth,
        timeout=10,
    )

    if folder_response.status_code == 404:
        create_response = requests.put(
            f"{folder_url}/",
            data=b"",
            auth=auth,
            timeout=10,
        )
        if create_response.status_code not in (200, 201, 204):
            create_response.raise_for_status()
        existing_items = []
    else:
        folder_response.raise_for_status()
        existing_items = folder_response.json()

    if any(
        item.get("name") == copy_name
        and item.get("mime") != "inode/directory"
        for item in existing_items
    ):
        return False  # This abnormal image already has a copy.

    source_response = requests.get(file_url, auth=auth, timeout=15)
    source_response.raise_for_status()

    copy_response = requests.put(
        f"{folder_url}/{copy_name}",
        data=source_response.content,
        auth=auth,
        timeout=15,
    )
    copy_response.raise_for_status()
    return True

# =====================================================================
# Kudu Helpers
def kudu_list_files(root_url, location, pattern):
    resp = requests.get(root_url, auth=auth)
    resp.raise_for_status()
    items = resp.json()   # list of dicts
    
    matches = []
    for item in items:
        if item["mime"] == "inode/directory":
            # recurse into subfolder
            sub_url = root_url.rstrip("/") + "/" + item["name"] + "/"
            matches.extend(kudu_list_files(sub_url, location, pattern))
        else:
            if fnmatch.fnmatch(item["name"].lower(), pattern.lower()):
                full_path = root_url.rstrip("/") + "/" + item["name"]
                parts = full_path.split("/")
                # safer location check
                if location in parts:
                    matches.append(full_path)
    return matches

def kudu_name_exists(folder_url, filename):
    """Return whether an exact filename already exists in a Kudu folder."""
    response = requests.get(
        folder_url.rstrip("/") + "/",
        auth=auth,
        timeout=10,
    )

    if response.status_code == 404:
        return False

    response.raise_for_status()
    return any(
        item.get("name") == filename
        and item.get("mime") != "inode/directory"
        for item in response.json()
    )

def kudu_rename(file_url, new_name):
    # Download the file
    resp = requests.get(file_url, auth=auth)
    resp.raise_for_status()
    content = resp.content

    # Construct new URL
    folder_url = "/".join(file_url.split("/")[:-1])
    new_url = folder_url + "/" + new_name

    # Upload with overwrite (If-Match: *)
    put_resp = requests.put(
        new_url,
        data=content,
        auth=auth,
        headers={"If-Match": "*"}
    )
    put_resp.raise_for_status()

    # Delete old file
    del_resp = requests.delete(file_url, auth=auth, headers={"If-Match": "*"})
    del_resp.raise_for_status()

    return new_url

#Download from KUDU with no.of retries in case if image fail to show up
def download_from_kudu(file_url, retries=3):
    for attempt in range(retries):
        try:
            resp = requests.get(file_url, auth=auth, timeout=10)
            resp.raise_for_status()
            file_bytes = np.frombuffer(resp.content, np.uint8)
            image = cv2.imdecode(file_bytes, cv2.IMREAD_COLOR)
            if image is not None:
                return image
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(2 ** attempt)
            else:
                print(f"❌錯誤：相片下載失敗", e)
    # fallback placeholder
    return np.zeros((100, 100, 3), dtype=np.uint8)

# =====================================================================
# Analysis & Abnormal Extraction
def analysis_rename(location, request: gr.Request, root_folder_O=ROOT_FOLDER):
    if location is None or location == "{請選擇}":
        # Build 10 empty image slots and 10 empty text slots
        imgs = [None] * 10
        txts = [""] * 10
        # Return abnormal_list (empty), msg, then 10 images + 10 texts
        return [], "⚠️警告：請先選擇位置，再運行分析","請先選擇位置，再運行分析", *imgs, *txts
        
    root_folder = f"{root_folder_O}/"
    abnormal_list = []
    num_analysis = 0
       
    # 油車前
    for file_url in kudu_list_files(root_folder, location, "油車油錶前.jpg"):
        ocr_number = ocr_from_kudu(file_url)
        new_name = f"X_油車油錶前_{ocr_number}.jpg" if int(ocr_number) != 0 else f"油車油錶前_{ocr_number}.jpg"
        kudu_rename(file_url, new_name)
        file_url_WM = file_url.replace('/data/', '/data_WM/')
        kudu_rename(file_url_WM, new_name)
        num_analysis += 1

    # 油車後
    for file_url in kudu_list_files(root_folder, location, "油車油錶後.jpg"):
        ocr_number = ocr_from_kudu(file_url)
        new_name = f"X_油車油錶後_{ocr_number}.jpg" if int(ocr_number) < 6000 else f"油車油錶後_{ocr_number}.jpg"
        kudu_rename(file_url, new_name)
        file_url_WM = file_url.replace('/data/', '/data_WM/')
        kudu_rename(file_url_WM, new_name)
        num_analysis += 1

    # Collect abnormal entries
    pattern = re.compile(r'^X_(油車油錶前|油車油錶後)_(.+)\.jpg$', re.IGNORECASE)
    for file_url in kudu_list_files(root_folder, location, "*.jpg"):
        fname = file_url.split("/")[-1]
        match = pattern.match(fname)
        if match:
            try:
                save_abnormal_copy_once(file_url, location, fname)
            except requests.RequestException as exc:
                print(
                    f"[abnormal copy] Failed to copy {fname}: {exc}",
                    file=sys.stderr,
                    flush=True,
                )

            # Store: [prefix, ocr_number, file_url]
            abnormal_list.append([match.group(1), match.group(2), file_url])
            
    abnormal_list_10 = abnormal_list[:10]
    global abnormal_count
    abnormal_count = len(abnormal_list)

    # Build images (numpy arrays) for gr.Image
    imgs = []
    for i in range(10):
        if i < len(abnormal_list_10):
            file_url = abnormal_list_10[i][2]
            cv_img = download_from_kudu(file_url)
            if cv_img is None:
                # Placeholder for failed images
                cv_img = np.zeros((100, 100, 3), dtype=np.uint8)
            imgs.append(cv_img)
        else:
            imgs.append(None)

    # Build text labels for gr.Textbox
    txts = [
        f"{abnormal_list_10[i][0]}_{abnormal_list_10[i][1]}" if i < len(abnormal_list_10) else ""
        for i in range(10)
    ]

    # Status message
    if len(abnormal_list) <= 10:
        msg = f"ℹ️{len(abnormal_list)}張照片需要檢查\nℹ️如照片未能展示出來，請刷新網站再按「運行AI」"
    else:
        msg = f"ℹ️剩餘{len(abnormal_list)}張照片需要檢查，先檢查首 10 張，然後再按一次分析繼續\nℹ️如照片未能展示出來，請刷新網站再按「運行AI」"

    # Return: state, status, 10 images, 10 texts
    return abnormal_list_10, msg, msg, *imgs, *txts

# =====================================================================
# Display Functions
def show_img(abnormal_list):
    imgs = []
    for i in range(10):
        if i < len(abnormal_list):
            # List structure: [prefix, ocr_number, file_url]
            file_url = abnormal_list[i][2]
            cv_img = download_from_kudu(file_url)
            if cv_img is None:
                cv_img = np.zeros((100, 100, 3), dtype=np.uint8)
            imgs.append(cv_img)
        else:
            imgs.append(None)
    return imgs

def show_txt(abnormal_list):
    outputs = []
    for i in range(10):
        if i < len(abnormal_list):
            prefix, ocr_number, file_url = abnormal_list[i]
            fname = file_url.split("/")[-1]
            outputs.append(
                gr.update(
                    value=ocr_number,  # textbox content
                    label=fname                      # textbox label
                )
            )
        else:
            outputs.append(gr.update(value=None, label=f"Text {i+1}"))
    return outputs

# =====================================================================
# Correction Function
def collect_all_texts(request: gr.Request, abnormal_list, *args):
    half = len(args) // 2
    texts = args[:half]
    images = args[half:]
    num_update = 0
    viewed = 0
    filled_images = [t for t in images if t is not None]
    filled_texts = [t for t in texts if t is not None and t.strip() != ""]

    if len(filled_images) != len(filled_texts):
        return "⚠️警告：輸入數量與照片數量不一致", "警告：輸入數量與照片數量不一致", abnormal_list

    text_list = []
    for idx, (txt, img) in enumerate(zip(texts, images)):
        if img is None:
            continue
        if txt is None or txt.strip() == "":
            return f"⚠️警告：第{idx+1}張照片缺少輸入", f"警告：第{idx+1}張照片缺少輸入", abnormal_list
        try:
            text_list.append(int(txt.strip()))
        except ValueError:
            return f"⚠️警告：第{idx+1}張照片非數字輸入", f"警告：第{idx+1}張照片非數字輸入", abnormal_list

    for i in range(min(len(filled_images), len(abnormal_list))):
        row = abnormal_list[i]
        if len(row) < 3:
            return "⚠️警告：abnormal_list 結構錯誤", "警告：abnormal_list 結構錯誤", abnormal_list
    
        file_url = row[2]
        prefix = row[0]
        ocr_original = row[1]
        new_name = f"{prefix}_{text_list[i]}.jpg"
    
        if int(ocr_original) != int(text_list[i]):
            num_update += 1
        viewed += 1
        kudu_rename(file_url, new_name)
        file_url_WM = file_url.replace('/data/', '/data_WM/')
        kudu_rename(file_url_WM, new_name)

    if abnormal_count > 10:
        result = analysis_rename(location=None, request=request, root_folder_O=ROOT_FOLDER)
        new_list, msg = result[0], result[1]
        return msg, msg, new_list
    else:
        return f"✅儲存成功，共確認了{viewed} 張照片，更新 {num_update} 張照片", f"儲存成功，共確認了{viewed} 張照片，更新 {num_update} 張照片", []


#=========================================================================================================================


##Module 5: Exporter
def add_data(wb, car, tank, before, after, receipt, img_list, img_list_WM, rowcount):
    RAW = wb['RAW']
    MAIN = wb['Main']
    i = rowcount + 1
    RAW.cell(row=i, column=2).value = car
    RAW.cell(row=i, column=3).value = tank
    RAW.cell(row=i, column=4).value = int(before) if before else None
    RAW.cell(row=i, column=5).value = int(after) if after else None
    RAW.cell(row=i, column=7).value = int(receipt) if receipt else None
        
    MAIN.cell(row=10 * (i - 1), column=1).value = i-1
    MAIN.cell(row=10 * (i - 1) + 1, column=1).value = car
    MAIN.cell(row=10 * (i - 1) + 2, column=1).value = tank

    for j, img in enumerate(img_list_WM):
        if img is None:
            MAIN.cell(row=10 * (i - 1)+1, column=2+3*j).value = "N/A"  # leave blank
            continue
        
        # Download image from Kudu
        response = requests.get(img, auth=auth)
        if response.status_code != 200:
            raise Exception(f"❌錯誤：相片下載失敗: HTTP {response.status_code}")
        
        MAIN.cell(row=10 * (i - 1), column=2+3*j).value = img.split("/")[-1].rsplit(".", 1)[0]
        # Load directly from memory
        image_data = BytesIO(response.content)
        image = XLImage(image_data)

        # Resize proportionally
        if image.width > image.height:
            image.height = image.height / image.width * 180
            image.width = 180
        else:
            image.width = image.width / image.height * 180
            image.height = 180

        # Place into correct cell
        cell_address = get_column_letter(3 * j + 2) + str(10 * i - 9)
        MAIN.add_image(image, cell_address)

    return

def reorder_images(images, subfolder_url):
    # Initialize slots for each tab_name
    ordered = [None] * len(tab_names)

    for img in images:
        file_url = f"{subfolder_url}{img}"
        for idx, label in enumerate(tab_names):
            if label in img:
                ordered[idx] = file_url
                break
    return ordered

def export(request: gr.Request, location, date):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    client_ip = request.client.host if request else "unknown"
    username = request.username if request and hasattr(request, "username") else "anonymous"
    date = datetime.fromtimestamp(date).strftime('%Y-%m-%d')
    EXPORT_FOLDER = f"https://{KUDU_HOST}/api/vfs/exports/{location}"
    folder_url = f"{ROOT_FOLDER}/{date}/{location}/"
    folder_url_WM = f"{ROOT_FOLDER_WM}/{date}/{location}/"
    template_url = f"{ROOT_FOLDER}/template.xlsx"

    if not location or location == "{請選擇}":
            info_msg = "⚠️警告：確保已輸入地點"
            info_log = "Error: Please select Location."
            return None, info_msg
    
    #Template from KUDU
    templateR = requests.get(template_url, auth=auth)
    if templateR.status_code != 200:
        raise Exception(f"❌錯誤：失去匯出範本")
    # Step 2: Save locally
    local_path = "/tmp/template.xlsx"
    with open(local_path, "wb") as f:
        f.write(templateR.content)
    # Step 3: Load workbook
    wb = load_workbook(local_path)
    #Check if any image exist for the depot on seleected date
    folder = requests.get(folder_url, auth=auth, timeout=15)
    if folder.status_code != 200:
        info_msg = "⚠️警告：沒有相關記錄"
        info_log = "Warning: No record avaliable"
        return None, info_msg
    folder_WM = requests.get(folder_url_WM, auth=auth, timeout=15)    
    if folder_WM.status_code != 200:
        info_msg = "⚠️警告：沒有相關記錄"
        info_log = "Warning: No record avaliable"
        return None, info_msg
    #Define for writing in excel sheets
    RAW = wb['RAW']
    MAIN = wb['Main']
    SUBR = requests.get(folder_url + "/", auth=auth)
    if SUBR.status_code != 200:
        return [], f"❌ Error {SUBR.status_code}: {SUBR.text}"
    SUBR_WM = requests.get(folder_url_WM + "/", auth=auth)
    if SUBR_WM.status_code != 200:
        return [], f"❌ Error {SUBR_WM.status_code}: {SUBR_WM.text}"

    #Cell fill colours
    green = PatternFill(
        fill_type="solid",
        start_color="00FF00",
        end_color="00FF00"
    )
    yellow = PatternFill(
        fill_type="solid",
        start_color="FFFF00",
        end_color="FFFF00"
    )
    red = PatternFill(
        fill_type="solid",
        start_color="FF0000",
        end_color="FF0000"
    )

    #Begin data extraction by folder
    # Skip the first element by slicing [1:]
    for idx, tankshead in enumerate(tank_list[location][1:], start=1):
        col_no = idx + 1   # +1 because Excel columns are 1-based
        col_letter = get_column_letter(col_no)
    
        # Place header
        MAIN.cell(row=1, column=col_no).value = tankshead
    
        # Place formulas for MAIN up to 每車總數
        for k in range(5):
            # 1. Define the target cell coordinate (e.g., "B3", "C4")
            cell_coord = f"{col_letter}{2+k}"
            
            # 2. Build the formula string WITHOUT manual curly brackets
            formula_string = (
                f'=IFERROR(INDEX(RAW!$F:$F,'
                f'MATCH(1,(RAW!$B:$B=$A{2+k})*(RAW!$C:$C={col_letter}$1),0)),0)'
            )
            
            # 3. Assign it to the sheet as an ArrayFormula by passing the cell coordinate twice
            MAIN[cell_coord] = ArrayFormula(f"{cell_coord}:{cell_coord}", formula_string)
    
            # Column total at row 7
            MAIN.cell(row=7, column=col_no).value = f'=SUM({col_letter}2:{col_letter}6)'

    cell_ref = None
    # Add formula and layout for 每車總數, 油單數 and 來油相差
    Total_placecol = len(tank_list[location]) + 1
    MAIN.cell(row=1, column=Total_placecol).value = "每車總數"
    MAIN.cell(row=1, column=Total_placecol+2).value = "油單數"
    MAIN.cell(row=1, column=Total_placecol+3).value = "來油相差"
    for b in range(5):
        row_no = b + 2

        #每車總數
        MAIN.cell(row=row_no, column=Total_placecol).value = f'=SUM(B{row_no}:{get_column_letter(len(tank_list[location]))}{row_no})'

        #油單數
        cell_ref = f'{get_column_letter(Total_placecol+2)}{row_no}'
        MAIN.cell(row=row_no, column=Total_placecol+2).value = (f'=IFERROR(VLOOKUP(A{row_no},RAW!B:G,6,FALSE),0)')
        MAIN.conditional_formatting.add(
            cell_ref,
            CellIsRule(operator="equal",
                       formula=["0"],
                       fill=yellow)
        )

        #來油相差
        cell_ref = f'{get_column_letter(Total_placecol+3)}{row_no}'
        MAIN.cell(row=row_no, column=Total_placecol+3).value = (
            f'=SUM(B{row_no}:{get_column_letter(len(tank_list[location]))}{row_no})-{get_column_letter(Total_placecol+2)}{row_no}'
        )
        MAIN.conditional_formatting.add(
            cell_ref,
            CellIsRule(operator="greaterThan",
                       formula=["200"],
                       fill=red)
        )
        MAIN.conditional_formatting.add(
            cell_ref,
            CellIsRule(operator="lessThan",
                       formula=["-200"],
                       fill=red)
        )
        MAIN.conditional_formatting.add(
            cell_ref,
            CellIsRule(operator="between",
                       formula=["-200","200"],
                       fill=green)
        )

    # Add formula and layout for 油單數 and 來油相差
    MAIN.cell(row=7, column=Total_placecol+1).value = "總數"
    MAIN.cell(row=7, column=Total_placecol+2).value = f'=SUM({get_column_letter(Total_placecol+2)}2:{get_column_letter(Total_placecol+2)}6)'
    MAIN.cell(row=7, column=Total_placecol+3).value = f'=SUM({get_column_letter(Total_placecol+3)}2:{get_column_letter(Total_placecol+3)}6)'

    
    # Place images
    items = SUBR.json()
    items_WM = SUBR_WM.json()
    # Extract subfolders and exclude the daily oil-slip folder completely.
    subfolders = [
        item["name"] for item in items if item.get("mime") == "inode/directory" and item["name"] != "每日開油單_每日開油單"
    ]
    subfolders_WM = [
        item["name"] for item in items_WM if item.get("mime") == "inode/directory" and item["name"] != "每日開油單_每日開油單"
    ]
    data_count = len(subfolders)
    # Place the exported table headers and RAW rows only for real records.
    for i in range(1,data_count):
        MAIN.cell(row=10 * i, column=1).value = i
        for j in range(len(tab_list_Export)):
            MAIN.cell(
                row=10 + 10 * (i-1),
                column=2 + 3 * j
            ).value = tab_list_Export[j]
        #Setup formual in RAW
        RAW.cell(row=2 + i, column=1).value = i + 1
        RAW.cell(row=2 + i, column=6).value = f"=E{2+i}-D{2+i}"

    # Begin looking into subfolders
    for i, subfolder_name in enumerate(subfolders, start=1):
        if "每日開油單" in subfolder_name:
            continue
        subfolder_name_WM = subfolder_name
        if subfolder_name not in subfolders_WM:
            subfolder_name_WM = subfolders_WM[i - 1] if i - 1 < len(subfolders_WM) else subfolder_name
        carid, tankid = subfolder_name.split("_")
        carid_WM, tankid_WM = subfolder_name_WM.split("_")
        subfolder_url = f"{folder_url}{subfolder_name}/"
        subfolder_url_WM = f"{folder_url_WM}{subfolder_name_WM}/"
        
        print(f"Processing {subfolder_name}", file=sys.stderr, flush=True)      
        print(f"{carid},{tankid}", file=sys.stderr, flush=True)
        print(f"{carid_WM},{tankid_WM}", file=sys.stderr, flush=True)      

        before = None
        after = None
        receipt = None
        sort_list = []
        images = []

        imagesr = requests.get(subfolder_url, auth=auth)
        if imagesr.status_code == 200:
            items = imagesr.json()
            for item in items:
                if item.get("mime") != "inode/directory":
                    images.append(item["name"])
        else:
            info_msg = "Can't access image"
            return None, info_msg

        for img in images:
            file_url = f"{subfolder_url}{img}"
            
            #if not any(label in img for label in tab_list_Export):
             #   continue
            
            if ("油車油錶前" or "油錶前") in img:
                try:
                    name, value, _ = img.replace(".", "_").split("_")
                except Exception:
                    info_msg = "⚠️警告：缺少圖片，請確保已運行AI並儲存修改"
                    info_log = "Warning: Image undetected. Remember to run AI analysis before exporting."
                    return None, info_msg
                before = [file_url, value]

            elif ("油車油錶後" or "油錶後") in img:
                try:
                    name, value, _ = img.replace(".", "_").split("_")
                except Exception:
                    info_msg = "⚠️警告：缺少圖片，請確保已運行AI並儲存修改"
                    info_log = "Warning: Image undetected. Remember to run AI analysis before exporting."
                    return None, info_msg
                after = [file_url, value]

            elif "收據" in img:
                try:
                    name, value, _ = img.replace(".", "_").split("_")
                except Exception:
                    info_msg = "⚠️警告：缺少圖片，請確保已運行AI並儲存修改"
                    info_log = "Warning: Image undetected. Remember to run AI analysis before exporting."
                    value = 0
                    file_url = "收據"

                receipt = [file_url, value]

            else:
                sort_list.append(file_url)

        if before is None or after is None:
            if not("每日開油單" in subfolder_url):
                info_msg = "⚠️警告：缺少圖片，請確保已拍照油車油錶並儲存"
                info_log = "Warning: Image missing. Please Upload your image by image recorder."
                return None, info_msg

        sort_list_WM = []
        images_WM = []

        imagesr_WM = requests.get(subfolder_url_WM, auth=auth)
        if imagesr_WM.status_code == 200:
            items = imagesr_WM.json()
            for item in items:
                if item.get("mime") != "inode/directory":
                    images_WM.append(item["name"])
        else:
            info_msg = "Can't access image"
            return None, info_msg

        for img in images_WM:
            file_url = f"{subfolder_url_WM}{img}"
            #if not any(label in img for label in tab_list_Export):
                #continue
            sort_list_WM.append(file_url)
            
        try:
            sort_list = [before[0], after[0], receipt[0]] + sort_list
        except:
            pass
            
        aligned_list = []
        aligned_list_WM = []

        for label in tab_list_Export:
            match = next((img for img in sort_list if label in img), None)
            aligned_list.append(match)
            match = next((img for img in sort_list_WM if label in img), None)
            aligned_list_WM.append(match)
            

        add_data(
            wb,
            carid,
            tankid,
            before[1] if before else None,
            after[1] if after else None,
            receipt[1] if receipt else None,
            aligned_list,
            aligned_list_WM,
            i
        )
    
    save_url = f"{EXPORT_FOLDER}/{location}_{date}.xlsx"
    local_path = f"/tmp/{location}_{date}.xlsx"
    wb.save(local_path)

    #Export completion and download
    with open(local_path, "rb") as f:
        wbp = requests.put(save_url, data=f, auth=auth)
    if wbp.status_code in [200, 201]:
        return local_path, f"✅導出成功，已上傳\n⚠️緊記自行輸入油單數及檢查內容是否齊全"
    else:
        del_resp = requests.delete(save_url, auth=auth, headers={"If-Match": "*"})
        with open(local_path, "rb") as f:
            wbp = requests.put(save_url, data=f, auth=auth)
        if wbp.status_code in [200, 201]:
            return local_path, f"✅導出成功，已更新存檔\n⚠️緊記自行輸入油單數及檢查內容是否齊全"
        else:
            return local_path, f" ✅導出成功，只能從上下載最新版本: {wbp.status_code} {wbp.text}"
        

#============================================================================================================================================================

with gr.Blocks(head=prefer_back_camera(), css="#status-bar { font-weight: bold; font-size: 16px; padding: 10px; margin-bottom: 10px; transition: color 0.3s ease; }") as demo:
    # Status bar
    #gr.HTML(value='<div id="status-bar">🟢 Checking connection...</div>', elem_id="status-bar")
    # Inject JS
    #gr.HTML(value=monitor_connection_js)
    
    gr.Markdown("落油記錄工具")

    with gr.Tabs():

        #Module 1
        with gr.Tab("拍照"):
            
            metadata_states = []
            current = gr.State(0)

            with gr.Row():
                date_picker_1 = gr.DateTime(
                    label="日期", include_time=False,
                    value = datetime.now(HK_TZ),
                    elem_id = "date_history",
                )
                location_dropdown = gr.Dropdown(choices=locations, label="地點(gps)", value=locations[0], allow_custom_value=False, filterable=False, interactive=True)
                car_dropdown = gr.Dropdown(choices=car_ids, label="車號/每日開油單", value=car_ids[0], allow_custom_value=False, filterable=False)
                tank_dropdown = gr.Dropdown(choices=["{請選擇}"], label="缸號", value="{請選擇}", allow_custom_value=False, filterable=False, elem_id="tank_dropdown_uploader")
                confirm_btn = gr.Button("✅確認選擇")

                raw_gps = gr.Textbox(visible=False)
                demo.load(None, None, raw_gps, js="""() => new Promise(r => navigator.geolocation.getCurrentPosition(
                    p => r(`[${p.coords.latitude}, ${p.coords.longitude}]`),
                    () => r("[Tap Allow Location]"), {enableHighAccuracy:true}))""")
                raw_gps.change(fn=nearest, inputs=raw_gps, outputs=location_dropdown)
                location_dropdown.change(fn=update_tank_dropdown,
                                         inputs=[location_dropdown, car_dropdown],
                                         outputs=tank_dropdown)
                car_dropdown.change(fn=update_tank_dropdown,
                                         inputs=[location_dropdown, car_dropdown],
                                         outputs=tank_dropdown)
            
            gr.Markdown("---")
                
            with gr.Row(equal_height=True):
                prev_btn = gr.Button("⬅️",visible=False, scale=1, min_width=30)
                next_btn = gr.Button("➡️",visible=False, scale=1, min_width=30)      
            
            def sync_tab_index(evt: gr.SelectData):
                return evt.index
                
            with gr.Row():
                with gr.Tabs(selected=None) as img_tabs:
                    image_inputs = []
                    tab_list_local = []
                    for i, tab_name in enumerate(tab_names):
                        with gr.Tab(tab_name, id =i, visible=False) as tab:
                            img_input = gr.Image(
                                type="pil",
                                label=f"上傳「{tab_name}」相片",
                                height=400,
                                elem_id="camera_input",
                                mirror_webcam=False,
                                sources=[
                                        #'webcam',
                                        'upload'
                                        ]
                            )
                            #Timestamp of image taken
                            tab_name_state = gr.State(value=tab_name)
                            record_state = gr.State()

                            img_input.change(
                                fn=process_image,
                                inputs=[img_input, tab_name_state],
                                outputs=record_state
                            )
                            
                            metadata_states.append(record_state)
                            #Uploaded images and corresponding tab names saving
                            image_inputs.append(img_input)
                            tab_list_local.append(tab)
                            

            img_tabs.select(sync_tab_index, None, current)

            MeterInit_input = gr.Textbox(value=None, label=f"車廠油錶/油尺前 數值", visible=False, elem_id = "MeterInit_input")
            MeterEnd_input = gr.Textbox(value=None, label=f"車廠油錶/油尺後 數值", visible=False, elem_id = "MeterEnd_input")
            
            receipt_input = gr.Textbox(value=None, label=f"收據數值", visible=False, elem_id = "receipt_input")
            
            save_btn = gr.Button("✅儲存所有相片", variant="primary", size="lg", visible=False)

            output_text = gr.Textbox("ℹ️請先選擇地點、車號、缸號，然後按確認準備拍照。", label="狀態", lines=6)
                
            next_btn.click(
                    fn=next_tab,
                    inputs=[current, location_dropdown],
                    outputs=[img_tabs, current]
                )
                
            prev_btn.click(
                    fn=prev_tab,
                    inputs=[current, location_dropdown],
                    outputs=[img_tabs, current]
                )
            
            result_hidden = gr.Textbox(visible=False)
                
            hidden_state = gr.State("")
            save_btn.click(
                fn=save_images,
                inputs=[date_picker_1, location_dropdown, car_dropdown, tank_dropdown, receipt_input] + image_inputs,
                outputs=output_text,
            )
            
            confirm_btn.click(
                fn=toggle_ui_components,
                inputs=[location_dropdown, car_dropdown, tank_dropdown],
                outputs= [output_text] + tab_list_local + [save_btn, prev_btn, next_btn, img_tabs, receipt_input]
            )
           
            gr.HTML(prefer_back_camera())

        
        # Module 2
        with gr.Tab("記錄"):
            with gr.Row():
                date_picker = gr.DateTime(
                    label="日期", include_time=False,
                    value = datetime.now(HK_TZ),
                    elem_id = "date_history",
                )
                location_dropdown2 = gr.Dropdown(
                    choices=locations, label="地點", value=locations[0],
                    allow_custom_value=False, filterable=False
                )
                car_dropdown2 = gr.Dropdown(
                    choices=[], label="車號", value=None,
                    elem_id="tank_dropdown_history",
                    allow_custom_value=False, filterable=False
                )
                confirm_btn = gr.Button("✅確認選擇")

            tank_message = gr.Textbox("ℹ️選擇日期、地點查看已上載的照片。", label="Tank Summary", interactive=False, lines=2)

            tank_label1 = gr.Textbox(label="Tank Info 1", interactive=False)
            gallery1 = gr.Gallery(columns=4, elem_id = "gallery1")

            tank_label2 = gr.Textbox(label="Tank Info 2", interactive=False)
            gallery2 = gr.Gallery(columns=4, elem_id = "gallery2")

            tank_label3 = gr.Textbox(label="Tank Info 3", interactive=False)
            gallery3 = gr.Gallery(columns=4, elem_id = "gallery3")

            tank_label4 = gr.Textbox(label="Tank Info 4", interactive=False)
            gallery4 = gr.Gallery(columns=4, elem_id = "gallery4")

            # Wire events
            date_picker.change(
                fn=update_car_dropdown,
                inputs=[date_picker, location_dropdown2],
                outputs=[
                    car_dropdown2,
                    gallery1, tank_label1,
                    gallery2, tank_label2,
                    gallery3, tank_label3,
                    gallery4, tank_label4,
                    tank_message
                ]
            )

            location_dropdown2.change(
                fn=update_car_dropdown,
                inputs=[date_picker, location_dropdown2],
                outputs=[
                    car_dropdown2,
                    gallery1, tank_label1,
                    gallery2, tank_label2,
                    gallery3, tank_label3,
                    gallery4, tank_label4,
                    tank_message
                ]
            )

            confirm_btn.click(
                fn=update_all,
                inputs=[date_picker, location_dropdown2, car_dropdown2],
                outputs=[
                    gallery1, tank_label1,
                    gallery2, tank_label2,
                    gallery3, tank_label3,
                    gallery4, tank_label4,
                    tank_message
                ]
            )

        
        # Module 3
        with gr.Tab("修改"):
            with gr.Row():
                date_picker = gr.DateTime(
                    label="日期", include_time=False,
                    value = datetime.now(),  
                    interactive = True,
                    elem_id = "date_adjust",
                )
                location_dropdown2 = gr.Dropdown(
                    choices=locations, label="地點", value=locations[0],
                    allow_custom_value=False, filterable=False
                )
                car_dropdown2 = gr.Dropdown(
                    choices=[], label="車號", value=None,
                    elem_id="car_dropdown_adjust",
                    allow_custom_value=False, filterable=False
                )
                image_dropdown2 = gr.Dropdown(
                    choices=[], label="照名", value=None,
                    elem_id="image_dropdown_adjust",
                    allow_custom_value=False, filterable=False
                )
                option_dropdown2 = gr.Dropdown(
                    choices=["{請選擇}", "調換照片","改數值","刪除照片"], label="修改方法", value="{請選擇}",
                    elem_id="option_adjust",
                    allow_custom_value=False, filterable=False
                )
            with gr.Row():
                 gallery_oldPreview = gr.Gallery(columns=1, elem_id = "oldPreview")
            with gr.Row():
                confirm_btn = gr.Button("✅確認選擇")


            #INformation for new stuff
            with gr.Row():
                date_picker_new = gr.DateTime(
                    label="日期", include_time=False,
                    value = datetime.now(), 
                    interactive = True,
                    elem_id = "date_adjust2",
                    visible=False
                )
                location_dropdown2_new = gr.Dropdown(
                    choices=locations, label="地點", value=locations[0],
                    interactive = True,
                    allow_custom_value=False, filterable=False,
                    visible=False
                )
                car_dropdown2_new = gr.Dropdown(
                    choices=car_ids, label="車號", value=car_ids[0],
                    elem_id="car_dropdown_adjust2",
                    interactive = True,
                    allow_custom_value=False, filterable=False,
                    visible=False
                )
                tank_dropdown2_new = gr.Dropdown(
                    choices=["{請選擇}"], label="缸號", value="{請選擇}",
                    elem_id="tank_dropdown_adjust2",
                    allow_custom_value=False, filterable=False,
                    visible=False
                )
                image_dropdown2_new = gr.Dropdown(
                    choices=["{請選擇}"], label="照名", value="{請選擇}",
                    elem_id="image_dropdown_adjust2",
                    allow_custom_value=False, filterable=False,
                    visible=False
                )
            with gr.Row():
                 gallery_newPreview = gr.Gallery(columns=1, elem_id = "newPreview", visible=False)
            with gr.Row():
                 value_adjust = gr.Textbox(value=None, label=f"改數值", visible=False, elem_id = "value_adjust")
            with gr.Row():
                 password_1 = gr.Textbox(value=None, label=f"廠專屬密碼(上)", visible=False, elem_id = "password_1")
            with gr.Row():
                 password_2 = gr.Textbox(value=None, label=f"廠專屬密碼(下)", visible=False, elem_id = "password_2")
            with gr.Row():
                confirmReal_btn = gr.Button(
                    value = "✅確認修改",
                    visible=False
                )

            adjust_message = gr.Textbox("ℹ️選擇照片詳情及修改方法。\nℹ️轉用修改方法建議先重載一次網站。", label="Adjust Summary", interactive=False, lines=2)

            confirm_btn.click(
                fn=option_director,
                inputs=[date_picker, location_dropdown2, car_dropdown2, image_dropdown2,option_dropdown2],
                outputs=[
                    date_picker_new, 
                    location_dropdown2_new, 
                    car_dropdown2_new, 
                    tank_dropdown2_new,
                    image_dropdown2_new,
                    gallery_newPreview,
                    value_adjust,
                    password_1,
                    password_2,
                    confirmReal_btn,
                    adjust_message
                ]
            )

            confirmReal_btn.click(
                fn = adjust_execute,
                inputs = [date_picker, location_dropdown2, car_dropdown2, image_dropdown2, 
                          date_picker_new, location_dropdown2_new, car_dropdown2_new, tank_dropdown2_new, image_dropdown2_new, 
                          value_adjust, password_1, password_2,
                          option_dropdown2],
                outputs = adjust_message
            )

            date_picker.change(
                fn=update_caradjust_dropdown,
                inputs=[date_picker, location_dropdown2],
                outputs=[car_dropdown2]
            )

            location_dropdown2.change(
                fn=update_caradjust_dropdown,
                inputs=[date_picker, location_dropdown2],
                outputs=[car_dropdown2]
            )

            car_dropdown2.change(
                fn=update_image_dropdown,
                inputs=[date_picker, location_dropdown2,car_dropdown2],
                outputs=[image_dropdown2]    
            )

            image_dropdown2.change(
                fn = update_preview,
                inputs = [date_picker, location_dropdown2,car_dropdown2,image_dropdown2],
                outputs = [gallery_oldPreview]
            )
            
            location_dropdown2_new.change(
                fn=update_tank_dropdown,
                inputs=[location_dropdown2_new, car_dropdown2_new],
                outputs=tank_dropdown2_new
            )
            car_dropdown2_new.change(
                fn=update_tank_dropdown,
                inputs=[location_dropdown2_new, car_dropdown2_new],
                outputs=tank_dropdown2_new
            )
            tank_dropdown2_new.change(
                fn = update_image_adjust_dropdown,
                inputs=[location_dropdown2_new, car_dropdown2_new],
                outputs=image_dropdown2_new
            )
            image_dropdown2_new.change(
                fn = update_gallery_newPreview,
                inputs=[date_picker_new, location_dropdown2_new, car_dropdown2_new, tank_dropdown2_new, image_dropdown2_new],
                outputs=gallery_newPreview
            )
    

        
        #Module 4
        with gr.Tab("AI處理"):
            abnormal_list = gr.State([])
            state = gr.Textbox("ℹ️選擇地點後按「運行AI」分析照片，如有誤請在分析完畢後更改數值並儲存。" ,label="狀態", lines=5)
            
            location_dropdownAI = gr.Dropdown(choices=locations, label="地點(gps)", value=locations[0], allow_custom_value=False, filterable=False, interactive=True)
            run_btn = gr.Button("🤖運行AI")
                
            # Build image and text components first
            txts, imgs = [], []
            for i in range(10):
                with gr.Row():
                    img = gr.Image(None, label=f"Image {i+1}", visible=True, width=150, interactive=False)
                    imgs.append(img)
                    txt = gr.Textbox(value=None, label=f"Text {i+1}", visible=True)
                    txts.append(txt)

            collect_btn = gr.Button("✅儲存所有修改")
            
            state2 = gr.Textbox("ℹ️選擇地點後按「運行AI」分析照片，如有誤請在分析完畢後更改數值並儲存。" ,label="狀態", lines=5)
        
            # Now wire the button with ALL outputs
            run_btn.click(
                fn=analysis_rename,
                inputs=[location_dropdownAI],
                outputs=[abnormal_list, state, state2] + imgs + txts
            )
                
            abnormal_list.change(fn=show_img, inputs=abnormal_list, outputs=imgs)
            abnormal_list.change(fn=show_txt, inputs=abnormal_list, outputs=txts)   
                
            collect_btn.click(fn=collect_all_texts, inputs=[abnormal_list] + txts + imgs, outputs=[state, state2, abnormal_list])

        
        # Module 5
        with gr.Tab("下載"):
            with gr.Row():
                location_dropdown = gr.Dropdown(choices=locations, label="地點", value=locations[0], allow_custom_value=False, filterable=False)
                date_picker = gr.DateTime(label="日期", include_time=False, value=str(datetime.now(HK_TZ).date().isoformat()))

            output = gr.File(label="下載")
            state = gr.Textbox("ℹ️選擇日期、地點以便輸出落油紀錄", label="狀態", lines=2)

            export_btn = gr.Button("✅下載")
            export_btn.click(
                fn=export,
                inputs=[location_dropdown, date_picker],
                outputs=[output, state]
            )
        
        demo.css = """
        #camera_input button {
            transform: scale(2);
        }
        .gradio-container,
        body,
        div,
        span,
        p,
        label,
        button,
        h1, h2, h3, h4, h5, h6,
        textarea,
        input,
        select {
            font-size: 22px !important;
        }

        
        #camera_input label {
            font-size: 20px !important;
        }
        #camera_input .dropdown-arrow {
            display: none !important;
        }
        #camera_input .select-wrap {
            display: none !important;
        }
        #camera_input button[aria-label="select input source"] {
            display: none !important;
        }
        #camera_input button[aria-label="Upload file"] {
                transform: translateX(-10px) scale(2);
        }
        #camera_input button[aria-label="Capture from camera"] {
                transform: translateX(10px) scale(2);
        }
    
        """

# Enable Gradio queue (compatibility fallback)
#try:
    #demo.queue(concurrency_count=4)
#except TypeError:
    #demo.queue()

app = gr.mount_gradio_app(app, demo, path="/",max_file_size="10MB")
