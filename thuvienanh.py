import requests
import Objectlink as obl
import MenuLink as menulink
from bs4 import BeautifulSoup
import CameraObject as camob
import json
import mysql.connector
import time
import helpers as hp
from difflib import SequenceMatcher
from urllib.parse import urljoin, urlparse, parse_qs, quote, unquote
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException, TimeoutException
from selenium.webdriver.common.action_chains import ActionChains
from datetime import date
from openpyxl import load_workbook
import posixpath
import re
import os
import uuid
import mimetypes
import base64
import urllib3

# Tắt cảnh báo
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
requests.packages.urllib3.disable_warnings(requests.packages.urllib3.exceptions.InsecureRequestWarning)
import logging
logging.getLogger("urllib3").setLevel(logging.ERROR)

# ========================= CẤU HÌNH (GIỮ NGUYÊN BẢN GỐC CỦA BẠN) =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_FOLDER = r"E:\Download\Tool lấy bài viết VTK\folder\downloads"
# Sửa lại mốc thời gian này nếu bạn muốn bỏ qua các bài đăng từ năm 2021, 2022
# (Lưu ý: Thư viện ảnh có thể có từ năm 2023, bạn nên lùi ngày này xuống nếu muốn quét ảnh cũ)
FROM_DATE = date(2000, 7, 1)                           
MAX_PAGES_TO_SCRAPE = 0

# [CÔNG TẮC] Khóa link chuyên mục
STRICT_URL_CHECK = False # Riêng tool Thư viện ảnh nên để False vì web Ninh Bình hay đổi URL chi tiết

# [CÔNG TẮC MỚI] Cấu hình thời gian tải trang cho web siêu chậm
WAIT_FOR_FULL_PAGE_LOAD = True  # True: Đợi tải 100% (ảnh, js, css). False: Chỉ đợi khung HTML (Nhanh hơn rất nhiều)
PAGE_LOAD_TIMEOUT = 15          # Thời gian chờ tối đa (giây) trước khi ép dừng tải để lấy dữ liệu

DRIVER_PATH = r"E:\Download\Tool lấy bài viết VTK\folder\chromedriver-win64\chromedriver-win64\chromedriver.exe"
BINARY_PATH = r"E:\Download\Tool lấy bài viết VTK\folder\chrome-win64\chrome-win64\chrome.exe"
EXCEL_PATH = r"E:\Download\Tool lấy bài viết VTK\folder\websiteninhbinh\danhsachweb.xlsx"
# ========================================================================================

if not os.path.exists(DOWNLOAD_FOLDER):
    os.makedirs(DOWNLOAD_FOLDER)

def get_base(url: str) -> str:
    url = (url or "").strip()
    if not url: return ""
    p = urlparse(url)
    if not p.scheme or not p.netloc:
        p = urlparse("https://" + url)
    return f"{p.scheme}://{p.netloc}/"

def download_and_save_file(url, cookies=None, driver=None):
    if not url or not url.startswith('http'): return None
    try:
        parsed = urlparse(url)
        ext = os.path.splitext(parsed.path)[1].lower()
        if not ext: ext = ".jpg"
        
        original_name = os.path.basename(unquote(parsed.path))
        name_without_ext = os.path.splitext(original_name)[0]
        name_without_ext = re.sub(r'[\\/*?:"<>|\r\n\t]', "", name_without_ext)
        if not name_without_ext: name_without_ext = "photo"

        filename = f"{name_without_ext}_{str(uuid.uuid4())[:6]}{ext}"
        file_path = os.path.join(DOWNLOAD_FOLDER, filename)
        
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, headers=headers, stream=True, timeout=10, verify=False)
        if response.status_code == 200:
            with open(file_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)
            if os.path.getsize(file_path) > 0:
                return filename
    except Exception as e:
        print(f"      [Lỗi tải ảnh] {url}: {e}")
    return None

class VspProductsGallery:
    def __init__(self, base, url, cat, target, url_id):
        self.base = base
        self.cat = cat
        self.target = target
        self.default_cat_id = cat
        self.url_id = url_id
        
        self.camlist = camob.Listcam()
        self.url_links = [url]
        self.driver = None
        self.list_url = url
        self.init_driver()

    def init_driver(self):
        if self.driver:
            try: self.driver.quit()
            except: pass
        print("   [INFO] Khởi động Chrome Driver (Chế độ quét Thư viện ảnh)...")
        service = Service(DRIVER_PATH)
        chrome_options = Options()
        if os.path.exists(BINARY_PATH):
            chrome_options.binary_location = BINARY_PATH
        chrome_options.page_load_strategy = 'normal' if WAIT_FOR_FULL_PAGE_LOAD else 'eager'
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        self.driver = webdriver.Chrome(service=service, options=chrome_options)
        self.driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)

    def get_data(self):
        while self.url_links:
            try:
                current_url = self.url_links[0]
                self.extract_data(current_url)
            except Exception as e:
                print(f"!!! Lỗi URL {current_url}: {e}")
            finally:
                if self.url_links:
                    self.url_links.pop(0)

    def close(self):
        try: self.driver.quit()
        except: pass

    def is_valid_album_link(self, link_href):
        if not link_href or link_href == "#" or "javascript" in link_href.lower():
            return False
        if any(ext in link_href.lower() for ext in ['.pdf', '.doc', '.xls', '.zip']):
            return False
        return True

    def extract_data(self, o_url):
        time.sleep(1)
        print(f"--> Đang quét: {o_url}")
        
        is_list_page = (o_url == self.list_url)
        
        current_cam = None
        if not is_list_page:
            for cam in self.camlist.camobs:
                if cam.url == o_url:
                    current_cam = cam
                    break
            if not current_cam: return

        try:
            self.driver.get(o_url)
            self.driver.execute_script("""
                var totalHeight = 0;
                var distance = 500;
                var timer = setInterval(() => {
                    window.scrollBy(0, distance);
                    totalHeight += distance;
                    if(totalHeight >= document.body.scrollHeight || totalHeight > 10000){
                        clearInterval(timer);
                    }
                }, 150);
            """)
            time.sleep(4)
        except: pass

        # ====================== TRANG DANH SÁCH ALBUM ======================
        if is_list_page:
            page_num = 1
            all_scraped_urls = set()
            
            while True:
                print(f"--- Đang quét danh sách Album trang {page_num} ---")
                soup = BeautifulSoup(self.driver.page_source, 'html.parser')
                
                # SỬA LỖI NAVIGABLESTRING Ở ĐÂY
                for side_title in list(soup.find_all(string=lambda t: t and any(x in t.lower() for x in ['chính phủ điện tử', 'tin đọc nhiều', 'liên kết website', 'thống kê truy cập', 'chuyên mục']))):
                    try:
                        parent_block = side_title.find_parent(['div', 'section', 'aside'], class_=re.compile(r'block|panel|module|widget|box', re.I))
                        if parent_block: parent_block.decompose()
                    except Exception:
                        pass
                
                for junk in list(soup.find_all(class_=re.compile(r'sidebar|menu|footer|header|banner|partner|quang-cao|logo', re.I))):
                    try:
                        junk.decompose()
                    except Exception:
                        pass
                
                found_albums = 0
                for a_tag in soup.find_all('a', href=True):
                    if not self.is_valid_album_link(a_tag['href']):
                        continue
                        
                    img_tag = a_tag.find('img')
                    if not img_tag:
                        parent = a_tag.find_parent('div', class_=re.compile(r'item|box|album', re.I))
                        if parent: img_tag = parent.find('img')
                        
                    if img_tag:
                        url = urljoin(self.base, a_tag['href'])
                        
                        if url.rstrip('/') == self.base.rstrip('/') or url.rstrip('/') == self.list_url.rstrip('/'):
                            continue

                        if urlparse(url).netloc != urlparse(self.base).netloc:
                            continue 

                        if url not in all_scraped_urls:
                            all_scraped_urls.add(url)
                            found_albums += 1
                            
                            name = ""
                            name = a_tag.get('title', '').strip() or a_tag.get_text(strip=True)
                            if not name: name = img_tag.get('alt', '').strip() or img_tag.get('title', '').strip()
                            if not name:
                                wrapper = a_tag.find_parent(['div', 'li'])
                                if wrapper: name = wrapper.get_text(strip=True)[:100]
                            if not name: name = "Album: " + url.split('/')[-1]
                            
                            name = re.sub(r'\s+', ' ', name).strip()
                            photo = urljoin(self.base, img_tag.get('src', ''))

                            check = hp.check_cam_url(self.url_id, url, name)
                            if check:
                                print(f"   + Phân tích thấy Album: {name[:40]}...")
                                
                                # === GIỮ NGUYÊN CẤU TRÚC KHỞI TẠO CỦA BẠN ===
                                new_cam = camob.CameraObject(0, name, 0, url, photo, self.default_cat_id)
                                new_cam.temp_date = date.today()
                                # ============================================

                                if self.camlist.add_cam(new_cam):
                                    self.url_links.append(url)
                            else:
                                print(f"   [SKIP] Đã tồn tại: {name[:40]}...")

                if found_albums == 0:
                    print("--> Không tìm thấy album nào ở trang này. Dừng quét danh sách.")
                    break
                    
                target_page = page_num + 1
                nxt = None
                try: nxt = self.driver.find_element(By.XPATH, f"//a[normalize-space(text())='{target_page}']")
                except:
                    try: nxt = self.driver.find_element(By.CSS_SELECTOR, ".pagination a.next, a[title*='Tiếp']")
                    except: pass
                    
                if not nxt:
                    break

                print(f"--> Chuyển sang trang {target_page}...")
                try:
                    self.driver.execute_script("arguments[0].click();", nxt)
                    time.sleep(4)
                    page_num += 1
                except:
                    break


        # ====================== TRANG CHI TIẾT ALBUM (TẢI ẢNH) ======================
        if not is_list_page and current_cam:
            try:
                print(f"--> Đang tải toàn bộ ảnh của Album: {current_cam.name}")
                current_cookies = self.driver.get_cookies()
                soup = BeautifulSoup(self.driver.page_source, 'html.parser')
                
                # 1. DỌN DẸP RÁC (SỬA LỖI NAVIGABLESTRING Ở ĐÂY)
                for side_title in list(soup.find_all(string=lambda t: t and any(x in t.lower() for x in ['chính phủ điện tử', 'tin đọc nhiều', 'liên kết website', 'thống kê truy cập', 'chuyên mục']))):
                    try:
                        parent_block = side_title.find_parent(['div', 'section', 'aside'], class_=re.compile(r'block|panel|module|widget|box', re.I))
                        if parent_block: parent_block.decompose()
                    except Exception:
                        pass

                for junk in list(soup.find_all(class_=re.compile(r'sidebar|footer|header|menu|banner|logo|top|related|comment|quang-cao', re.I))):
                    try:
                        junk.decompose()
                    except Exception:
                        pass

                # 2. KHOANH VÙNG TÌM KIẾM (Ưu tiên tìm trong vùng nội dung bài viết thay vì toàn bộ body)
                search_area = soup.find(class_=re.compile(r'detail-photoalbum|content-detail|article-content|news-detail|post-content', re.I))
                if not search_area:
                    search_area = soup.find('main') or soup.find('article') or soup.find('body') or soup

                unique_images = []
                html_gallery = ""
                
                # 3. TỪ KHÓA CHẶN ẢNH RÁC (Đã bổ sung loading, loader, spinner)
                bad_keywords = ['icon', 'blank.gif', 'logo', 'banner', 'bg', 'header', 'background', 'loading', 'loader', 'spinner', 'default']

                for a_tag in search_area.find_all('a', href=True):
                    href = a_tag['href'].strip()
                    if any(ext in href.lower() for ext in ['.jpg', '.jpeg', '.png', '.gif', '.webp']):
                        full_img_url = urljoin(self.base, href)
                        if not any(x in full_img_url.lower() for x in bad_keywords):
                            if full_img_url not in unique_images:
                                unique_images.append(full_img_url)

                for tag in search_area.find_all(attrs={'data-image': True}):
                    src = tag['data-image'].strip()
                    if src:
                        full_img_url = urljoin(self.base, src)
                        if not any(x in full_img_url.lower() for x in bad_keywords):
                            if full_img_url not in unique_images:
                                unique_images.append(full_img_url)

                for img in search_area.find_all('img'):
                    src = img.get('data-large') or img.get('data-src') or img.get('src')
                    if src:
                        full_img_url = urljoin(self.base, src)
                        low_url = full_img_url.lower()
                        
                        if not any(x in low_url for x in bad_keywords):
                            clean_img_name = os.path.basename(urlparse(full_img_url).path).replace('_thumb', '').split('.')[0]
                            is_duplicate = any(clean_img_name in u for u in unique_images)
                            
                            if not is_duplicate and full_img_url not in unique_images:
                                unique_images.append(full_img_url)

                print(f"   -> Phát hiện {len(unique_images)} ảnh trong Album này.")
                
                for img_url in unique_images:
                    saved_filename = download_and_save_file(img_url, current_cookies)
                    if saved_filename:
                        html_gallery += f'<p style="text-align:center; margin-bottom: 15px;"><img src="/downloads/{saved_filename}" style="max-width:100%; height:auto;"/></p>'
                        print(f"      [OK] Đã tải: {saved_filename}")

                # === LƯU DATABASE ===
                current_cam.date_publish = date.today()
                current_cam.short = self.target
                if html_gallery:
                    current_cam.description = html_gallery
                else:
                    current_cam.description = "<p>Không tải được hình ảnh nào từ Album này.</p>"

                print(f"   -> ĐANG LƯU DB | Album: {current_cam.name}")
                hp.save_data_cam(self.url_id, current_cam)

            except Exception as e:
                print(f"!!! Lỗi khi xử lý Album chi tiết: {e}")

def run_from_excel(excel_path, sheet_name=None, start_row=2):
    wb = load_workbook(excel_path)
    ws = wb[sheet_name] if sheet_name else wb.active
    
    headers = {}
    for col in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=col).value
        if v:
            headers[str(v).strip().lower()] = col
            
    done_col = headers.get("done")

    for r in range(start_row, ws.max_row + 1):
        try:
            if done_col and str(ws.cell(r, done_col).value).strip() == "1":
                continue
                
            source = ws.cell(r, headers["source"]).value
            if not source: continue
            
            idurl = str(ws.cell(r, headers["idurl"]).value).strip()
            if idurl == "None": idurl = ""
            target = str(ws.cell(r, headers["target"]).value).strip()
            cat_id = str(ws.cell(r, headers["cat_id"]).value).strip()
            if cat_id == "None": cat_id = ""

            print(f"\n=== ROW {r} | URL: {source} | ID: {idurl} | CAT: {cat_id} ===")
            base = get_base(source)
            bot = VspProductsGallery(base, source, cat_id, target, idurl)
            bot.get_data()
            bot.close()

            if done_col:
                try:
                    ws.cell(r, done_col).value = 1
                    wb.save(excel_path)
                except PermissionError:
                    print(f"!!! LỖI: Không thể lưu file Excel đang mở!")
        except Exception as e:
            print(f"Lỗi dòng {r}: {e}")

if __name__ == "__main__":
    run_from_excel(EXCEL_PATH)