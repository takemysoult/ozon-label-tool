import customtkinter as ctk
import requests, fitz, io, json, os, sys, time, threading, shutil, webbrowser
from datetime import datetime, timedelta, timezone
from PIL import Image, ImageDraw, ImageFont
from tkinter import filedialog, messagebox
import win32api, win32crypt

APP_NAME = "Ozon Label Tool"
CACHE_TTL_DAYS = 30
OZON_API_FBS_LIST = "https://api-seller.ozon.ru/v3/posting/fbs/list"
OZON_API_LABELS = "https://api-seller.ozon.ru/v2/posting/fbs/package-label"
OZON_PERIOD_DAYS = 365  # максимум, который принимает API

def resource_path(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)

def app_data_dir():
    base = os.environ.get("APPDATA") or os.path.dirname(os.path.abspath(sys.argv[0]))
    d = os.path.join(base, "OzonLabelTool")
    os.makedirs(d, exist_ok=True)
    return d

DATA = app_data_dir()
CONFIG_FILE = os.path.join(DATA, "config.json")
CACHE_FILE = os.path.join(DATA, "cache.json")

try:
    with open(resource_path("version.txt"), "r", encoding="utf-8") as _f:
        APP_VERSION = _f.read().strip()
except OSError:
    APP_VERSION = "0.0"

# ---------- DPAPI (защита Client-Id / API-Key в %APPDATA%) ----------
def _dp_encrypt(data: bytes) -> bytes:
    return win32crypt.CryptProtectData(data, "ozon-label-tool", None, None, None, 0)

def _dp_decrypt(blob: bytes) -> bytes:
    return win32crypt.CryptUnprotectData(blob, None, None, None, 0)[1]

def encrypt_str(s: str) -> str:
    return _dp_encrypt(s.encode("utf-8")).hex() if s else ""

def decrypt_str(s: str) -> str:
    if not s:
        return ""
    try:
        return _dp_decrypt(bytes.fromhex(s)).decode("utf-8")
    except Exception:
        return ""

# ---------- CONFIG ----------
DEFAULTS = {
    "client_id": "", "api_key": "",
    "label_w": 580, "label_h": 400,
    "font_main": 60, "font_sub": 28,
    "skip_preview": False,
}

def load_config():
    cfg = dict(DEFAULTS)
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg.update(json.load(f))
        except (OSError, json.JSONDecodeError):
            pass
    cfg["client_id"] = decrypt_str(cfg.get("client_id", ""))
    cfg["api_key"] = decrypt_str(cfg.get("api_key", ""))
    return cfg

def save_config(cfg):
    out = dict(cfg)
    out["client_id"] = encrypt_str(cfg.get("client_id", ""))
    out["api_key"] = encrypt_str(cfg.get("api_key", ""))
    tmp = CONFIG_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(out, f)
    os.replace(tmp, CONFIG_FILE)

# ---------- CACHE напечатанных отправлений (по posting_number) ----------
def load_cache():
    if not os.path.exists(CACHE_FILE):
        return {}
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}
    cutoff = time.time() - CACHE_TTL_DAYS * 86400
    return {k: v for k, v in data.items() if isinstance(v, (int, float)) and v > cutoff}

def save_cache(postings, existing):
    cache = dict(existing)
    now = time.time()
    for p in postings:
        cache[p] = now
    tmp = CACHE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cache, f)
    os.replace(tmp, CACHE_FILE)

def clear_cache():
    if os.path.exists(CACHE_FILE):
        os.remove(CACHE_FILE)
    messagebox.showinfo("Кеш", "Кеш напечатанных отправлений очищен.\nПри следующей загрузке будут показаны все отправления из «Ожидают отгрузки».")

# ---------- PRINT ----------
def print_file(path):
    try:
        win32api.ShellExecute(0, "print", path, None, ".", 0)
        return True
    except Exception:
        return False

# ---------- OZON ----------
class OzonError(Exception):
    pass

def ozon_post(url, cid, key, body):
    r = requests.post(
        url,
        headers={"Client-Id": cid, "Api-Key": key, "Content-Type": "application/json"},
        json=body,
        timeout=30,
    )
    if r.status_code != 200:
        try:
            msg = r.json().get("message", r.text[:200])
        except ValueError:
            msg = r.text[:200]
        raise OzonError(f"HTTP {r.status_code}: {msg}")
    return r.json()

def get_postings(cid, key):
    """Все отправления со статусом awaiting_deliver за максимально допустимый период."""
    items = []
    offset = 0
    page = 1000  # API допускает до 1000 — берём максимум, меньше пагинации
    now = datetime.now(timezone.utc)
    since = (now - timedelta(days=OZON_PERIOD_DAYS)).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    to = now.strftime("%Y-%m-%dT%H:%M:%S.000Z")
    while True:
        body = {
            "dir": "ASC",
            "filter": {"since": since, "to": to, "status": "awaiting_deliver"},
            "limit": page,
            "offset": offset,
            "with": {"analytics_data": False, "financial_data": False},
        }
        data = ozon_post(OZON_API_FBS_LIST, cid, key, body)
        chunk = data.get("result", {}).get("postings", [])
        items.extend(chunk)
        if len(chunk) < page:
            break
        offset += page
        if offset > 20000:
            break
    return items

def extract(postings):
    items = []
    for p in postings:
        for i, prod in enumerate(p.get("products", [])):
            items.append({
                "id": f"{p['posting_number']}_{i}",
                "posting": p["posting_number"],
                "article": prod.get("offer_id", ""),
                "name": prod.get("name", ""),
                "qty": prod.get("quantity", 1),
            })
    return items

def download_labels(postings_in_order, cid, key):
    unique = list(dict.fromkeys(postings_in_order))
    r = requests.post(
        OZON_API_LABELS,
        headers={"Client-Id": cid, "Api-Key": key, "Content-Type": "application/json"},
        json={"posting_number": unique},
        timeout=120,
    )
    ctype = r.headers.get("Content-Type", "").lower()
    if r.status_code != 200 or "pdf" not in ctype:
        try:
            msg = r.json().get("message", r.text[:200])
        except ValueError:
            msg = r.text[:200]
        raise OzonError(f"Ярлыки: HTTP {r.status_code}: {msg}")
    out = os.path.join(DATA, "ozon_raw_labels.pdf")
    with open(out, "wb") as f:
        f.write(r.content)
    return out, unique

def check_credentials(cid, key):
    """Минимальный запрос к Ozon для проверки доступов и связи. Возвращает (ok, message)."""
    if not cid or not key:
        return False, "Не заполнены Client ID или API Key"
    body = {
        "dir": "ASC",
        "filter": {
            "since": (datetime.now(timezone.utc) - timedelta(days=1)).strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "to": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "status": "awaiting_deliver",
        },
        "limit": 1,
        "offset": 0,
        "with": {"analytics_data": False, "financial_data": False},
    }
    try:
        r = requests.post(
            OZON_API_FBS_LIST,
            headers={"Client-Id": cid, "Api-Key": key, "Content-Type": "application/json"},
            json=body,
            timeout=10,
        )
    except requests.Timeout:
        return False, "Таймаут — Ozon не ответил за 10 сек"
    except requests.ConnectionError:
        return False, "Нет интернет-соединения"
    except requests.RequestException as e:
        return False, f"Ошибка сети: {e}"

    if r.status_code == 200:
        return True, "Подключение успешно — доступ к Ozon API подтверждён"
    if r.status_code in (401, 403):
        return False, "Неверный Client ID или API Key"
    try:
        msg = r.json().get("message", r.text[:120])
    except ValueError:
        msg = r.text[:120]
    return False, f"HTTP {r.status_code}: {msg}"

# ---------- LABEL ----------
def wrap_text(draw, text, font, max_w):
    words = (text or "").split()
    lines, line = [], ""
    for w in words:
        test = (line + " " + w).strip()
        if draw.textlength(test, font=font) <= max_w:
            line = test
        else:
            if line:
                lines.append(line)
            line = w
    if line:
        lines.append(line)
    return lines

def create_label_image(article, name, qty, w, h, f1, f2, font_path):
    img = Image.new("RGB", (w, h), "white")
    draw = ImageDraw.Draw(img)
    font_main = ImageFont.truetype(font_path, f1)
    font_sub = ImageFont.truetype(font_path, f2)
    margin = 20

    # Артикул — крупно сверху
    draw.text((margin, margin), article or "—", font=font_main, fill="black")

    # Количество — выделяем красным, если > 1, чтобы не пропустить мультитовар
    qty_y = margin + f1 + 10
    qty_color = "red" if qty and qty > 1 else "black"
    draw.text((margin, qty_y), f"Кол-во: {qty} шт.", font=font_main, fill=qty_color)

    # Название — переносы по словам
    y = int(h * 0.50)
    line_h = f2 + 6
    for line in wrap_text(draw, name, font_sub, w - 2 * margin):
        if y + line_h > h - margin:
            break
        draw.text((margin, y), line, font=font_sub, fill="black")
        y += line_h
    return img

def build_combined_pdf(items, ozon_pdf, ordered_postings, w, h, f1, f2, output_path):
    posting_to_page = {p: idx for idx, p in enumerate(ordered_postings)}
    font_path = resource_path("arial.ttf")
    src = fitz.open(ozon_pdf)
    out = fitz.open()
    try:
        for item in items:
            page_idx = posting_to_page.get(item["posting"])
            if page_idx is None or page_idx >= len(src):
                continue
            img = create_label_image(item["article"], item["name"], item["qty"], w, h, f1, f2, font_path)
            buf = io.BytesIO()
            img.save(buf, format="PNG", optimize=False, compress_level=1)
            with fitz.open("png", buf.getvalue()) as label_pdf:
                out.insert_pdf(label_pdf)
            out.insert_pdf(src, from_page=page_idx, to_page=page_idx)
        out.save(output_path, deflate=True, garbage=3)
    finally:
        src.close()
        out.close()

# ---------- PREVIEW WINDOW ----------
class PreviewWindow(ctk.CTkToplevel):
    PREVIEW_WIDTH_PX = 560
    MAX_PAGES = 60

    def __init__(self, parent, pdf_path, summary, on_print, on_cancel):
        super().__init__(parent)
        self.title(f"Предпросмотр • {summary}")
        self.geometry("700x820")
        self.pdf_path = pdf_path
        self._on_print = on_print
        self._on_cancel = on_cancel
        self._closed_by_action = False

        toolbar = ctk.CTkFrame(self)
        toolbar.pack(fill="x", padx=10, pady=10)

        ctk.CTkButton(
            toolbar, text="🖨  Печать", height=40, width=140,
            font=("Arial", 14, "bold"),
            command=self._click_print,
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            toolbar, text="Сохранить как…", height=40,
            fg_color="gray30", hover_color="gray25",
            command=self._save_as,
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            toolbar, text="Открыть в системе", height=40,
            fg_color="gray30", hover_color="gray25",
            command=lambda: webbrowser.open(self.pdf_path),
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            toolbar, text="Отмена", height=40, width=100,
            fg_color="#8a2a2a", hover_color="#6e2222",
            command=self._click_cancel,
        ).pack(side="right", padx=4)

        self.info = ctk.CTkLabel(self, text="Загрузка предпросмотра…", text_color="#ddd")
        self.info.pack(pady=(0, 5))

        self.scroll = ctk.CTkScrollableFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self._images = []
        self.protocol("WM_DELETE_WINDOW", self._click_cancel)
        self.after(80, self._render)

    def _render(self):
        try:
            doc = fitz.open(self.pdf_path)
            total = len(doc)
            limit = min(total, self.MAX_PAGES)
            for i in range(limit):
                page = doc[i]
                zoom = self.PREVIEW_WIDTH_PX / page.rect.width
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                pil_img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img,
                                       size=(pix.width, pix.height))
                self._images.append(ctk_img)
                ctk.CTkLabel(self.scroll, image=ctk_img, text="").pack(pady=4)
            if total > limit:
                ctk.CTkLabel(
                    self.scroll,
                    text=f"… ещё {total - limit} страниц не показаны (есть в PDF)",
                    text_color="gray",
                ).pack(pady=8)
            doc.close()
            self.info.configure(text=f"Страниц в PDF: {total} • файл: {os.path.basename(self.pdf_path)}")
        except Exception as e:
            self.info.configure(text=f"Ошибка предпросмотра: {e}", text_color="red")

    def _click_print(self):
        self._closed_by_action = True
        self._on_print()
        self.destroy()

    def _click_cancel(self):
        if self._closed_by_action:
            return
        self._closed_by_action = True
        self._on_cancel()
        self.destroy()

    def _save_as(self):
        dest = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile="ozon_labels.pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if not dest:
            return
        try:
            shutil.copyfile(self.pdf_path, dest)
            messagebox.showinfo("Сохранено", f"Файл сохранен:\n{dest}")
        except OSError as e:
            messagebox.showerror("Ошибка", str(e))


# ---------- UI ----------
ctk.set_appearance_mode("dark")
app = ctk.CTk()
app.title(f"{APP_NAME} {APP_VERSION}")
app.geometry("520x640")

cfg = load_config()

def labeled_entry(parent, label, value, show=None):
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    frame.pack(fill="x", padx=10, pady=3)
    ctk.CTkLabel(frame, text=label, anchor="w", width=150).pack(side="left", padx=(0, 10))
    e = ctk.CTkEntry(frame, show=show)
    e.insert(0, str(value))
    e.pack(side="right", fill="x", expand=True)
    return e

# Блок: API
frame_api = ctk.CTkFrame(app)
frame_api.pack(fill="x", padx=20, pady=10)
ctk.CTkLabel(frame_api, text="Доступы Ozon Seller API", font=("Arial", 14, "bold")).pack(pady=(8, 4))
entry_client = labeled_entry(frame_api, "Client ID", cfg["client_id"])
entry_key = labeled_entry(frame_api, "API Key", cfg["api_key"], show="*")

api_status_label = ctk.CTkLabel(frame_api, text="", text_color="#888", font=("Arial", 11))
api_status_label.pack(pady=(6, 2))

test_button = ctk.CTkButton(
    frame_api, text="🔌 Проверить подключение",
    height=32, font=("Arial", 12),
    fg_color="gray30", hover_color="gray25",
)
test_button.pack(pady=(0, 6))

ctk.CTkLabel(
    frame_api,
    text="Загружаются заказы FBS со статусом «Ожидают отгрузки» (за весь период)",
    text_color="#888", font=("Arial", 10),
).pack(pady=(2, 8))

# Блок: настройки этикетки
frame_label = ctk.CTkFrame(app)
frame_label.pack(fill="x", padx=20, pady=8)
ctk.CTkLabel(frame_label, text="Настройки этикетки", font=("Arial", 14, "bold")).pack(pady=(8, 4))
entry_w = labeled_entry(frame_label, "Ширина (px)", cfg["label_w"])
entry_h = labeled_entry(frame_label, "Высота (px)", cfg["label_h"])
entry_f1 = labeled_entry(frame_label, "Шрифт артикула", cfg["font_main"])
entry_f2 = labeled_entry(frame_label, "Шрифт названия", cfg["font_sub"])
ctk.CTkLabel(frame_label, text="", height=4).pack()

# Блок: действия
frame_actions = ctk.CTkFrame(app, fg_color="transparent")
frame_actions.pack(fill="x", padx=20, pady=(8, 0))

skip_preview_var = ctk.BooleanVar(value=cfg.get("skip_preview", False))
ctk.CTkCheckBox(
    frame_actions,
    text="Печатать сразу, без окна предпросмотра",
    variable=skip_preview_var,
).pack(pady=(4, 8))

run_button = ctk.CTkButton(
    frame_actions,
    text="🔄  Загрузить и сформировать",
    height=48, font=("Arial", 14, "bold"),
)
run_button.pack(fill="x", pady=4)

ctk.CTkButton(
    frame_actions, text="Очистить кеш напечатанного",
    fg_color="gray30", hover_color="gray25",
    command=clear_cache,
).pack(fill="x", pady=4)

status_label = ctk.CTkLabel(app, text="Готов к работе", text_color="#5cb85c")
status_label.pack(pady=10)

def set_status(text, color="white"):
    app.after(0, lambda: status_label.configure(text=text, text_color=color))

def set_busy(busy):
    state = "disabled" if busy else "normal"
    app.after(0, lambda: run_button.configure(state=state))

def show_error(title, msg):
    app.after(0, lambda: messagebox.showerror(title, msg))

def update_api_status(text, color="#888"):
    app.after(0, lambda: api_status_label.configure(text=text, text_color=color))

def save_credentials_now():
    """Сохранить текущие значения всех полей в config.json (DPAPI). Не падает на кривых числах."""
    cur = load_config()
    try:
        w = int(entry_w.get()); h = int(entry_h.get())
        f1 = int(entry_f1.get()); f2 = int(entry_f2.get())
    except ValueError:
        w, h = cur["label_w"], cur["label_h"]
        f1, f2 = cur["font_main"], cur["font_sub"]
    save_config({
        "client_id": entry_client.get().strip(),
        "api_key": entry_key.get().strip(),
        "label_w": w, "label_h": h, "font_main": f1, "font_sub": f2,
        "skip_preview": skip_preview_var.get(),
    })

def test_connection_worker():
    cid = entry_client.get().strip()
    key = entry_key.get().strip()
    if not cid or not key:
        update_api_status("○ Заполните Client ID и API Key", "#d9534f")
        app.after(0, lambda: test_button.configure(state="normal"))
        return
    update_api_status("⏳ Проверка соединения с Ozon…", "#f0ad4e")
    ok, msg = check_credentials(cid, key)
    if ok:
        update_api_status(f"● {msg}", "#5cb85c")
        try:
            save_credentials_now()
        except Exception:
            pass
    else:
        update_api_status(f"● {msg}", "#d9534f")
    app.after(0, lambda: test_button.configure(state="normal"))

def test_connection():
    test_button.configure(state="disabled")
    threading.Thread(target=test_connection_worker, daemon=True).start()

test_button.configure(command=test_connection)

# Стартовый индикатор: показываем, что доступы загружены из config.json
if cfg["client_id"] and cfg["api_key"]:
    update_api_status("○ Сохранено • нажмите «Проверить» для теста", "#888")
else:
    update_api_status("○ Введите Client ID и API Key", "#888")

def open_preview(pdf_path, items_postings, cache, summary):
    def do_print():
        if print_file(pdf_path):
            set_status("Отправлено на печать", "#5cb85c")
            save_cache(items_postings, existing=cache)
        else:
            set_status("PDF готов, но печать не запустилась автоматически", "orange")

    def do_cancel():
        set_status("Отменено. PDF сохранён в %APPDATA%/OzonLabelTool/", "#ddd")

    pw = PreviewWindow(app, pdf_path, summary, do_print, do_cancel)
    pw.lift()
    pw.focus_force()

def run_worker():
    try:
        cid = entry_client.get().strip()
        key = entry_key.get().strip()
        if not cid or not key:
            set_status("Заполните Client ID и API Key", "red")
            return
        try:
            w = int(entry_w.get()); h = int(entry_h.get())
            f1 = int(entry_f1.get()); f2 = int(entry_f2.get())
        except ValueError:
            set_status("Размеры и шрифты должны быть числами", "red")
            return

        save_config({
            "client_id": cid, "api_key": key,
            "label_w": w, "label_h": h, "font_main": f1, "font_sub": f2,
            "skip_preview": skip_preview_var.get(),
        })

        set_status("Загрузка отправлений «Ожидают отгрузки»…", "#f0ad4e")
        try:
            postings = get_postings(cid, key)
        except OzonError as e:
            set_status(f"Ozon API: {e}", "red")
            return

        if not postings:
            set_status("Во вкладке «Ожидают отгрузки» нет отправлений", "#5cb85c")
            return

        cache = load_cache()
        new_postings = [p for p in postings if p["posting_number"] not in cache]
        if not new_postings:
            set_status(f"Все {len(postings)} отправлений уже напечатаны (кеш)", "#5cb85c")
            return

        items = extract(new_postings)
        unique_postings_count = len(new_postings)
        set_status(f"Скачивание ярлыков Ozon ({unique_postings_count} отправлений)…", "#f0ad4e")
        try:
            ozon_pdf, ordered = download_labels(
                [i["posting"] for i in items], cid, key
            )
        except OzonError as e:
            set_status(f"Ozon API: {e}", "red")
            return

        out_path = os.path.join(DATA, "ozon_labels.pdf")
        set_status("Формирование PDF…", "#f0ad4e")
        build_combined_pdf(items, ozon_pdf, ordered, w, h, f1, f2, out_path)

        items_postings = [i["posting"] for i in items]
        summary = f"{len(items)} этикеток / {unique_postings_count} отправлений"
        set_status(f"Готово: {summary}", "#5cb85c")

        if skip_preview_var.get():
            if print_file(out_path):
                set_status(f"{summary} — отправлено на печать", "#5cb85c")
                save_cache(items_postings, existing=cache)
            else:
                set_status("PDF готов, но печать не запустилась", "orange")
        else:
            app.after(0, lambda: open_preview(out_path, items_postings, cache, summary))

    except Exception as e:
        set_status(f"Критическая ошибка: {e}", "red")
    finally:
        set_busy(False)

def run():
    set_busy(True)
    threading.Thread(target=run_worker, daemon=True).start()

run_button.configure(command=run)

def on_close():
    # Сохраняем поля при закрытии — даже если пользователь только ввёл данные и закрыл
    try:
        save_credentials_now()
    except Exception:
        pass
    app.destroy()

app.protocol("WM_DELETE_WINDOW", on_close)
app.mainloop()
