import sys
import os
import json
import time
import base64
import re
import hashlib
import logging
import sqlite3
from io import BytesIO
import pandas as pd
from PyQt6.QtWidgets import QApplication, QMainWindow, QFileDialog
from PyQt6.QtWebEngineWidgets import QWebEngineView
from PyQt6.QtWebEngineCore import QWebEngineSettings
from PyQt6.QtWebChannel import QWebChannel
from PyQt6.QtCore import QUrl, QObject, pyqtSlot, pyqtSignal

from rembg import remove
from PIL import Image

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)


class Backend(QObject):
    excel_data_parsed = pyqtSignal(str)
    bg_removed_success = pyqtSignal(str)
    export_finished = pyqtSignal(str, bool, str)
    sessions_loaded = pyqtSignal(str)
    session_loaded = pyqtSignal(str, str)
    session_operation_finished = pyqtSignal(str, bool, str, str)
    studio_state_loaded = pyqtSignal(str)
    backend_notice = pyqtSignal(str, str)

    def __init__(self, base_dir):
        super().__init__()
        self.base_dir = base_dir
        self.db_path = os.path.join(self.base_dir, 'database.db')
        self.output_dir = os.path.join(self.base_dir, 'output')
        self.sessions_dir = os.path.join(self.output_dir, 'sessions')
        self.state_path = os.path.join(self.output_dir, 'studio_state.json')

        os.makedirs(self.output_dir, exist_ok=True)
        os.makedirs(self.sessions_dir, exist_ok=True)

        self._init_db()

    def _init_db(self):
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS products (
                id TEXT PRIMARY KEY,
                name_en TEXT,
                name_ar TEXT,
                sku TEXT,
                volumes TEXT,
                image_url TEXT,
                new_price TEXT,
                old_price TEXT,
                offer_label TEXT,
                badge_text TEXT,
                image_scale REAL,
                image_x REAL,
                image_y REAL
            )
        ''')
        conn.commit()
        conn.close()

    def get_all_products(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM products ORDER BY id DESC")
        rows = cursor.fetchall()
        conn.close()

        products = []
        for row in rows:
            item = dict(row)
            item['volumes'] = json.loads(item['volumes']) if item['volumes'] else []
            products.append(item)
        return products

    @pyqtSlot(str)
    def save_new_product(self, product_json_string):
        item = json.loads(product_json_string)
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        volumes_str = json.dumps([item.get("vol")] if item.get("vol") else [])

        cursor.execute('''
            INSERT OR REPLACE INTO products
            (id, name_en, name_ar, sku, volumes, image_url, new_price, old_price, offer_label, badge_text, image_scale, image_x, image_y)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            str(item.get("id")), item.get("name_en", ""), item.get("name_ar", ""),
            f"MANUAL-{item.get('id')}", volumes_str, item.get("image", ""),
            self._format_price(item.get("new_price", "")), self._format_price(item.get("old_price", "")),
            item.get("offer_label", ""), item.get("badge_text", ""),
            float(item.get("image_scale", 1.0)), float(item.get("image_x", 0.0)), float(item.get("image_y", 0.0))
        ))
        conn.commit()
        conn.close()

    @pyqtSlot(str)
    def delete_product(self, product_id):
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("DELETE FROM products WHERE id=?", (str(product_id),))
        conn.commit()
        conn.close()
        logging.info(f"Deleted product {product_id} from SQLite.")

    def _remove_background_to_data_url(self, image_path):
        input_image = Image.open(image_path)
        output_image = remove(input_image)
        buffered = BytesIO()
        output_image.save(buffered, format="PNG")
        img_str = base64.b64encode(buffered.getvalue()).decode("utf-8")
        return f"data:image/png;base64,{img_str}"

    @staticmethod
    def _format_price(value):
        raw = str(value or "").strip()
        if not raw:
            return ""
        normalized = raw.replace(",", "")
        try:
            number = float(normalized)
        except ValueError:
            return raw
        if number.is_integer():
            return str(int(number))
        return f"{number:.2f}".rstrip("0").rstrip(".")

    @pyqtSlot(str)
    def remove_background(self, base64_image_data):
        try:
            if "," in base64_image_data:
                header, encoded = base64_image_data.split(",", 1)
            else:
                encoded = base64_image_data
            image_data = base64.b64decode(encoded)
            input_image = Image.open(BytesIO(image_data))
            logging.info("Processing image through rembg...")
            output_image = remove(input_image)
            buffered = BytesIO()
            output_image.save(buffered, format="PNG")
            img_str = base64.b64encode(buffered.getvalue()).decode("utf-8")
            final_img_url = f"data:image/png;base64,{img_str}"
            self.bg_removed_success.emit(final_img_url)
            logging.info("Background removed successfully.")
        except Exception as e:
            logging.error(f"Error removing background: {e}")
            self.backend_notice.emit("error", f"Background removal failed: {e}")

    @staticmethod
    def _read_products_sheet(file_path):
        workbook = pd.read_excel(file_path, sheet_name=None)
        if not workbook:
            return pd.DataFrame()
        if "Products" in workbook:
            return workbook["Products"].fillna("")
        first_sheet = next(iter(workbook.values()))
        return first_sheet.fillna("")

    @pyqtSlot()
    def download_template(self):
        file_path, _ = QFileDialog.getSaveFileName(None, "Save Excel Template", "GrowGreen_Template.xlsx",
                                                   "Excel Files (*.xlsx)")
        if file_path:
            try:
                cols = [
                    "Name EN", "Name AR", "Offer Label (Volume)", "Badge",
                    "Old Price", "Offer Price", "Image Path (Local File)", "Remove BG (Yes/No)"
                ]
                df = pd.DataFrame(columns=cols)
                instructions = pd.DataFrame([
                    {"Field": "Workflow",
                     "Instruction": "Fill only the Products sheet. The Instructions sheet is just a guide and is ignored during import."},
                    {"Field": "Name EN", "Instruction": "Required. English product name."},
                    {"Field": "Name AR", "Instruction": "Optional. Arabic product name."},
                    {"Field": "Offer Label (Volume)", "Instruction": "Shown in the top-right weight badge."},
                    {"Field": "Badge", "Instruction": "Shown in the bottom badge. Leave blank to hide."},
                    {"Field": "Old Price", "Instruction": "Optional. Example: 48.50"},
                    {"Field": "Offer Price", "Instruction": "Required. Example: 45 or 45.99"},
                    {"Field": "Image Path (Local File)",
                     "Instruction": r"Use an absolute path like C:\FlyerImages\item-1.png, or a relative path beside the Excel file like images\item-1.png."},
                    {"Field": "Remove BG (Yes/No)",
                     "Instruction": "Use Yes/True/1 to automatically trigger AI background removal on upload. Use No/False/0 or leave blank to keep the original image."},
                    {"Field": "Tip",
                     "Instruction": "Background removal during Excel import can take longer for large sheets because images are processed one by one."}
                ])
                with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name="Products")
                    instructions.to_excel(writer, index=False, sheet_name="Instructions")
                    try:
                        from openpyxl.worksheet.datavalidation import DataValidation
                        ws = writer.book["Products"]
                        yes_no = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
                        yes_no.prompt = "Choose Yes to remove the background during import."
                        yes_no.error = "Please choose Yes or No."
                        ws.add_data_validation(yes_no)
                        yes_no.add("H2:H500")
                        for column in ws.columns:
                            max_len = max(len(str(cell.value or "")) for cell in column)
                            ws.column_dimensions[column[0].column_letter].width = min(max(max_len + 3, 16), 34)
                    except Exception:
                        logging.exception("Could not add Excel template helpers.")
                self.backend_notice.emit("success", f"Template saved to: {file_path}")
            except Exception as e:
                self.backend_notice.emit("error", f"Failed to save template: {e}")

    @pyqtSlot()
    def upload_excel(self):
        file_path, _ = QFileDialog.getOpenFileName(None, "Select Excel File", "", "Excel Files (*.xlsx *.xls)")
        if file_path:
            try:
                df = self._read_products_sheet(file_path)
                items = []
                missing_images = 0
                bg_failures = 0
                bg_requested = 0

                for index, row in df.iterrows():
                    if not str(row.get("Name EN", "")).strip() or not str(row.get("Offer Price", "")).strip():
                        continue

                    img_path = str(
                        row.get("Image Path (Local File)", "")
                        or row.get("Image Path", "")
                        or row.get("Image File", "")
                    ).strip().strip('"')
                    if img_path:
                        img_path = os.path.expandvars(os.path.expanduser(img_path))
                        if not os.path.isabs(img_path):
                            img_path = os.path.join(os.path.dirname(file_path), img_path)

                    remove_bg_raw = str(
                        row.get("Remove BG (Yes/No)", "")
                        or row.get("Remove BG", "")
                        or row.get("Background Remove", "")
                    ).strip().lower()
                    should_remove_bg = remove_bg_raw in {"yes", "y", "true", "1", "remove", "bg"}
                    if should_remove_bg:
                        bg_requested += 1

                    img_url = ""
                    if img_path and os.path.exists(img_path):
                        abs_img_path = os.path.abspath(img_path)
                        if should_remove_bg:
                            try:
                                img_url = self._remove_background_to_data_url(abs_img_path)
                            except Exception:
                                bg_failures += 1
                                img_url = QUrl.fromLocalFile(abs_img_path).toString()
                        else:
                            img_url = QUrl.fromLocalFile(abs_img_path).toString()
                    elif img_path:
                        missing_images += 1

                    offer_label = str(row.get("Offer Label (Volume)", "")).strip()
                    badge_text = str(row.get("Badge", "")).strip()
                    item = {
                        "id": f"bulk-{int(time.time() * 1000)}-{index}",
                        "name_en": str(row.get("Name EN", "")),
                        "name_ar": str(row.get("Name AR", "")),
                        "offer_label": offer_label,
                        "badge_text": badge_text,
                        "old_price": self._format_price(row.get("Old Price", "")),
                        "new_price": self._format_price(row.get("Offer Price", "")),
                        "image": img_url,
                        "vol": offer_label,
                        "image_scale": 1.0,
                        "image_x": 0,
                        "image_y": 0
                    }
                    items.append(item)

                self.excel_data_parsed.emit(json.dumps(items))

                notes = []
                if missing_images:
                    notes.append(f"{missing_images} image path(s) were not found")
                if bg_failures:
                    notes.append(f"{bg_failures} background-removal job(s) failed")
                if bg_requested and not bg_failures:
                    notes.append("background removal was applied where requested")

                if notes:
                    self.backend_notice.emit("info", "Excel import notes: " + ". ".join(notes) + ".")
                else:
                    self.backend_notice.emit("success", f"Imported {len(items)} products from Excel.")

            except Exception as e:
                self.backend_notice.emit("error", f"Error parsing Excel: {e}")

    @staticmethod
    def _safe_json_load(path, default):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            return default

    @staticmethod
    def _safe_json_write(path, data):
        temp_path = f"{path}.tmp"
        with open(temp_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(temp_path, path)

    @staticmethod
    def _session_stem(name):
        cleaned = re.sub(r'[^a-zA-Z0-9._-]+', '-', str(name).strip()).strip('-').lower() or "session"
        digest = hashlib.sha1(str(name).encode('utf-8')).hexdigest()[:10]
        return f"{cleaned}-{digest}"

    def _session_file_path(self, name):
        return os.path.join(self.sessions_dir, f"{self._session_stem(name)}.json")

    @pyqtSlot()
    def list_sessions(self):
        sessions = {}
        if os.path.exists(self.sessions_dir):
            for file_name in os.listdir(self.sessions_dir):
                if not file_name.lower().endswith('.json'):
                    continue
                session_path = os.path.join(self.sessions_dir, file_name)
                data = self._safe_json_load(session_path, None)
                if not isinstance(data, dict):
                    continue
                name = str(data.get('name', '')).strip()
                if not name:
                    continue
                sessions[name] = {
                    "savedAt": data.get("savedAt", ""),
                    "itemCount": int(data.get("itemCount", 0) or 0)
                }
        sorted_sessions = dict(sorted(sessions.items(), key=lambda item: item[1].get("savedAt", ""), reverse=True))
        self.sessions_loaded.emit(json.dumps(sorted_sessions, ensure_ascii=False))

    @pyqtSlot(str, str, int)
    def save_session(self, name, state_json, item_count):
        name = str(name or "").strip()
        if not name:
            self.session_operation_finished.emit("save", False, "", "Please enter a session name.")
            return
        try:
            parsed_state = json.loads(state_json)
            payload = {
                "name": name,
                "savedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
                "itemCount": int(item_count or 0),
                "state": parsed_state
            }
            self._safe_json_write(self._session_file_path(name), payload)
            self.list_sessions()
            self.session_operation_finished.emit("save", True, name, f'Session "{name}" saved.')
        except Exception as e:
            self.session_operation_finished.emit("save", False, name, f"Failed to save session: {e}")

    @pyqtSlot(str)
    def load_session(self, name):
        name = str(name or "").strip()
        data = self._safe_json_load(self._session_file_path(name), None)
        if not isinstance(data, dict) or "state" not in data:
            self.session_operation_finished.emit("load", False, name, f'Session "{name}" was not found.')
            return
        self.session_loaded.emit(name, json.dumps(data["state"], ensure_ascii=False))

    @pyqtSlot(str)
    def delete_session(self, name):
        name = str(name or "").strip()
        try:
            session_path = self._session_file_path(name)
            if os.path.exists(session_path):
                os.remove(session_path)
            self.list_sessions()
            self.session_operation_finished.emit("delete", True, name, f'Session "{name}" deleted.')
        except Exception as e:
            self.session_operation_finished.emit("delete", False, name, f"Failed to delete session: {e}")

    @pyqtSlot(str)
    def save_studio_state(self, state_json):
        try:
            parsed = json.loads(state_json)
            self._safe_json_write(self.state_path, parsed)
        except Exception as e:
            self.backend_notice.emit("error", f"Failed to save studio state: {e}")

    @pyqtSlot()
    def load_studio_state(self):
        state = self._safe_json_load(self.state_path, None)
        if state is not None:
            self.studio_state_loaded.emit(json.dumps(state, ensure_ascii=False))

    def _save_base64_file(self, data_url, default_name, file_filter, export_type):
        try:
            if not data_url:
                self.export_finished.emit(export_type, False, "No export data received.")
                return
            suggested_path = os.path.join(self.output_dir, default_name)
            file_path, _ = QFileDialog.getSaveFileName(None, f"Save {export_type}", suggested_path, file_filter)
            if not file_path:
                self.export_finished.emit(export_type, False, "Save cancelled.")
                return
            encoded = data_url.split(",", 1)[1] if "," in data_url else data_url
            file_bytes = base64.b64decode(encoded)
            with open(file_path, 'wb') as f:
                f.write(file_bytes)
            self.export_finished.emit(export_type, True, file_path)
        except Exception as e:
            self.export_finished.emit(export_type, False, f"Failed to save {export_type}: {e}")

    @pyqtSlot(str, str)
    def save_pdf_export(self, data_url, default_name):
        self._save_base64_file(data_url, default_name, "PDF Files (*.pdf)", "PDF")

    @pyqtSlot(str, str)
    def save_png_export(self, data_url, default_name):
        self._save_base64_file(data_url, default_name, "PNG Files (*.png)", "PNG")

    @pyqtSlot(str, str)
    def save_pdf_pages(self, bundle_json, default_name):
        try:
            bundle = json.loads(bundle_json)
            if not isinstance(bundle, list) or not bundle:
                self.export_finished.emit("PDF", False, "No PDF page data received.")
                return

            suggested_path = os.path.join(self.output_dir, default_name)
            file_path, _ = QFileDialog.getSaveFileName(None, "Save PDF", suggested_path, "PDF Files (*.pdf)")
            if not file_path:
                self.export_finished.emit("PDF", False, "Save cancelled.")
                return

            pages = []
            for item in bundle:
                data_url = item.get("dataUrl", "")
                encoded = data_url.split(",", 1)[1] if "," in data_url else data_url
                page = Image.open(BytesIO(base64.b64decode(encoded))).convert("RGB")
                pages.append(page)

            first, rest = pages[0], pages[1:]
            first.save(file_path, "PDF", resolution=300.0, save_all=True, append_images=rest)
            for page in pages:
                page.close()
            self.export_finished.emit("PDF", True, file_path)
        except Exception as e:
            self.export_finished.emit("PDF", False, f"Failed to save PDF: {e}")

    @pyqtSlot(str, str)
    def save_json_export(self, json_text, default_name):
        try:
            suggested_path = os.path.join(self.output_dir, default_name)
            file_path, _ = QFileDialog.getSaveFileName(None, "Save JSON", suggested_path, "JSON Files (*.json)")
            if not file_path:
                self.export_finished.emit("JSON", False, "Save cancelled.")
                return
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(json_text)
            self.export_finished.emit("JSON", True, file_path)
        except Exception as e:
            self.export_finished.emit("JSON", False, f"Failed to save JSON: {e}")

    @pyqtSlot(str)
    def save_png_exports(self, bundle_json):
        try:
            bundle = json.loads(bundle_json)
            if not isinstance(bundle, list) or not bundle:
                self.export_finished.emit("PNG", False, "No PNG page data received.")
                return
            folder = QFileDialog.getExistingDirectory(None, "Select folder for PNG pages", self.output_dir)
            if not folder:
                self.export_finished.emit("PNG", False, "Save cancelled.")
                return
            for item in bundle:
                name = str(item.get("name", "")).strip() or f"page-{int(time.time())}.png"
                data_url = item.get("dataUrl", "")
                encoded = data_url.split(",", 1)[1] if "," in data_url else data_url
                with open(os.path.join(folder, name), 'wb') as f:
                    f.write(base64.b64decode(encoded))
            self.export_finished.emit("PNG", True, folder)
        except Exception as e:
            self.export_finished.emit("PNG", False, f"Failed to save PNG pages: {e}")


class FlyerStudioApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Grow Green | Flyer Studio Pro")
        self.resize(1366, 768)
        self.showMaximized()

        self.browser = QWebEngineView()
        settings = self.browser.settings()
        settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, True)
        settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessRemoteUrls, True)
        settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True)

        self.setCentralWidget(self.browser)
        self.load_interface()

    def load_interface(self):
        base_dir = os.path.dirname(os.path.abspath(__file__))
        src_path = os.path.join(base_dir, 'src', 'index.html')

        if os.path.exists(src_path):
            local_dir = os.path.abspath(os.path.join(base_dir, 'src'))
            base_url = QUrl.fromLocalFile(local_dir + '/')
        else:
            self.browser.setHtml("<h2 style='color:red; text-align:center;'>ERROR: src/index.html not found!</h2>")
            return

        self.channel = QWebChannel()
        self.backend = Backend(base_dir)
        self.channel.registerObject("backend", self.backend)
        self.browser.page().setWebChannel(self.channel)

        try:
            with open(src_path, 'r', encoding='utf-8') as f:
                html_content = f.read()
        except Exception as e:
            self.browser.setHtml(f"<h1>Error reading HTML file</h1><p>{e}</p>")
            return

        all_products_list = self.backend.get_all_products()
        db_content = json.dumps(all_products_list, ensure_ascii=False)

        target_tag = '<script id="products-data" type="application/json">[]</script>'
        injected_tag = f'<script id="products-data" type="application/json">{db_content}</script>'
        html_content = html_content.replace(target_tag, injected_tag)

        qwebchannel_script = '<script src="qrc:///qtwebchannel/qwebchannel.js"></script>'
        html_content = html_content.replace('</head>', f'{qwebchannel_script}\n</head>')

        self.browser.setHtml(html_content, base_url)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = FlyerStudioApp()
    window.show()
    sys.exit(app.exec())
