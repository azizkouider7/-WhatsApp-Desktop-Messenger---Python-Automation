# -*- coding: utf-8 -*-
"""
SIKA WhatsApp Desktop Messenger
يتحكم في WhatsApp Business Desktop المفتوح على Windows باستخدام pywinauto.
"""
import os
import re
import time
import ctypes
import queue
import logging
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

from pywinauto import Desktop
from pywinauto.keyboard import send_keys
import pyperclip
from openpyxl import load_workbook

# ======================= الإعدادات =======================
SEND_GAP_SECONDS = 15
STRICT_CHAT_CHECK = True     # لا تُرسل إلا بعد التأكد من المحادثة
LOG_FILE = "sika_log.txt"
SEND_BUTTON_NAMES = ("Send", "إرسال", "Envoyer")

PENDING, SENDING, SENT, FAILED = "في الانتظار", "جارٍ الإرسال", "تم الإرسال", "فشل الإرسال"

user32 = ctypes.windll.user32
GA_ROOT = 2

logging.basicConfig(filename=LOG_FILE, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s %(levelname)s %(message)s")


class ChatMismatch(Exception):
    """المحادثة المفتوحة ليست للمستلم المطلوب."""


class SendUncertain(Exception):
    """تم تنفيذ أمر الإرسال لكن لم نستطع تأكيد النتيجة."""


# ======================= دوال مساعدة =======================
_BIDI = "\u200e\u200f\u202a\u202b\u202c\u2066\u2067\u2068\u2069"


def chars_signature(s):
    return sorted(c for c in (s or "") if not c.isspace() and c not in _BIDI)


def digits_only(s):
    return re.sub(r"\D", "", s or "")


def short(items, n=8, width=40):
    return [(x[:width] + "…") if len(x) > width else x for x in items[:n]]


def load_phones(path):
    """يقرأ الأرقام (وأسماء جهات الاتصال اختيارياً) من Excel.
    يرجع قائمة [(phone, name)] وعدد القيم المتجاهلة."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise ValueError("الملف فارغ.")

    pkeys = ("phone", "tel", "mobile", "number", "هاتف", "رقم", "جوال", "موبايل", "numero", "numéro")
    nkeys = ("name", "الاسم", "اسم", "nom", "contact")
    pcol, ncol, start, found = 0, None, 0, False
    for i, c in enumerate(rows[0]):
        if not isinstance(c, str):
            continue
        low = c.lower()
        if any(k in low for k in pkeys) and not found:
            pcol, found, start = i, True, 1
        elif any(k in low for k in nkeys):
            ncol, start = i, 1
    if not found and rows[0] and isinstance(rows[0][0], str) and not re.search(r"\d", rows[0][0]):
        start = 1

    out, seen, skipped = [], set(), 0
    for row in rows[start:]:
        if row is None or len(row) <= pcol or row[pcol] is None:
            continue
        v = row[pcol]
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        d = digits_only(str(v))
        if not (8 <= len(d) <= 15):
            skipped += 1
            continue
        if d in seen:
            continue
        seen.add(d)
        name = ""
        if ncol is not None and len(row) > ncol and row[ncol] is not None:
            name = str(row[ncol]).strip()
        out.append((d, name))
    return out, skipped


# ======================= التحكم في WhatsApp =======================
class WhatsAppDriver:
    def __init__(self, log):
        self.log = log
        self.win = None
        self.root = None
        self.search = None
        self.msg = None

    def connect(self):
        desk = Desktop(backend="uia")
        bad = ("chrome", "edge", "firefox", "brave", "opera", "sika", "messenger", "chatgpt")
        exact, loose = [], []
        for w in desk.windows():
            try:
                t = w.window_text().strip()
            except Exception:
                continue
            if re.fullmatch(r"WhatsApp( Business)?", t, flags=re.I):
                exact.append(w)
            elif "whatsapp" in t.lower() and not any(b in t.lower() for b in bad):
                loose.append(w)
        cands = exact or loose
        if not cands:
            raise RuntimeError("لم أجد نافذة WhatsApp Desktop. افتحها وتأكد أنها غير مغلقة.")
        if len(cands) > 1:
            self.log("تحذير: وُجدت أكثر من نافذة WhatsApp، سأستخدم الأولى.")
        self.win = cands[0]
        self.root = user32.GetAncestor(self.win.handle, GA_ROOT)
        self.log(f"تم الاتصال بالنافذة: {self.win.window_text()!r}")
        self.locate()

    # ---------- التركيز ----------
    def is_fg(self):
        return user32.GetAncestor(user32.GetForegroundWindow(), GA_ROOT) == self.root

    def ensure_fg(self):
        try:
            if self.win.is_minimized():
                self.win.restore()
                time.sleep(0.4)
        except Exception:
            pass
        for _ in range(3):
            try:
                self.win.set_focus()
            except Exception:
                pass
            time.sleep(0.4)
            if self.is_fg():
                return True
            user32.keybd_event(0x12, 0, 0, 0)
            user32.keybd_event(0x12, 0, 2, 0)
            user32.SetForegroundWindow(self.root)
            time.sleep(0.4)
            if self.is_fg():
                return True
        return False

    def guard(self, step):
        if not self.ensure_fg():
            raise RuntimeError(f"WhatsApp ليست النافذة النشطة قبل: {step}. لم أكتب شيئاً.")

    # ---------- تحديد العناصر (بحث واحد، ثم تخزين) ----------
    def locate(self):
        edits = self.win.descendants(control_type="Edit")
        uniq = {}
        for e in edits:
            r = e.rectangle()
            uniq[(r.left, r.top, r.right, r.bottom)] = e
        search = [e for e in uniq.values() if e.element_info.automation_id == "_r_a_"]
        others = [e for e in uniq.values() if e.element_info.automation_id != "_r_a_"]
        if not search or not others:
            raise RuntimeError("لم أجد خانة البحث أو خانة الرسالة. افتح محادثة وأعد المحاولة.")
        self.search = search[0]
        self.msg = max(others, key=lambda e: e.rectangle().top)
        self.log("تم تحديد خانة البحث وخانة الرسالة.")

    # ---------- قراءة/مسح/لصق ----------
    def read_box(self, elem):
        try:
            return elem.get_value()
        except Exception:
            return None

    def clear_box(self, elem, label):
        for _ in range(3):
            self.guard(f"مسح {label}")
            elem.click_input()
            time.sleep(0.2)
            self.guard(f"مسح {label} بعد النقر")
            send_keys("^a{BACKSPACE}")
            time.sleep(0.4)
            v = self.read_box(elem)
            if v is not None and v.strip() == "":
                return
        raise RuntimeError(f"تعذر تفريغ {label}.")

    def paste(self, elem, text, label):
        pyperclip.copy(text)
        self.guard(f"لصق في {label}")
        elem.click_input()
        time.sleep(0.3)
        self.guard(f"لصق في {label} بعد النقر")
        send_keys("^v")
        time.sleep(0.6)

    # ---------- فتح المحادثة والتحقق منها ----------
    def open_chat(self, term):
        self.clear_box(self.search, "خانة البحث")
        self.paste(self.search, term, "خانة البحث")
        time.sleep(1.5)
        self.guard("فتح المحادثة")
        send_keys("{ENTER}")
        time.sleep(1.5)

    def header_texts(self):
        """نصوص أعلى منطقة المحادثة (الرأس) بدون تكرار."""
        sr = self.search.rectangle()
        mr = self.msg.rectangle()
        seen, items = set(), []
        for t in self.win.descendants(control_type="Text"):
            try:
                r = t.rectangle()
                key = (r.left, r.top, r.right, r.bottom)
                if key in seen:
                    continue
                seen.add(key)
                if r.left >= sr.right - 5 and r.bottom <= mr.top:
                    txt = t.window_text().strip()
                    if txt:
                        items.append((r.top, r.left, txt))
            except Exception:
                continue
        if not items:
            return []
        items.sort()
        top0 = items[0][0]
        return [txt for top, left, txt in items if top <= top0 + 60]

    def verify_chat(self, phone, name=""):
        if not STRICT_CHAT_CHECK:
            return
        header = self.header_texts()
        joined = " | ".join(header)
        if name:
            if name.casefold() not in joined.casefold():
                raise ChatMismatch(f"اسم المحادثة لا يطابق {name!r}. الرأس: {short(header)!r}")
            return
        tail = digits_only(phone)[-8:]
        if tail not in digits_only(joined):
            raise ChatMismatch(
                f"الرأس لا يحتوي الرقم {phone}. أضف عمود name في Excel بالاسم المحفوظ. "
                f"الرأس: {short(header)!r}")

    # ---------- كتابة الرسالة والإرسال ----------
    def type_message(self, message):
        self.clear_box(self.msg, "خانة الرسالة")
        self.paste(self.msg, message, "خانة الرسالة")
        rb = self.read_box(self.msg)
        if rb is None or chars_signature(rb) != chars_signature(message):
            raise RuntimeError(f"النص في الخانة لا يطابق الرسالة المطلوبة. المقروء: {(rb or '')[:80]!r}")

    def find_send_button(self):
        mr = self.msg.rectangle()
        cy = (mr.top + mr.bottom) // 2
        for b in self.win.descendants(control_type="Button"):
            try:
                if b.window_text() in SEND_BUTTON_NAMES:
                    r = b.rectangle()
                    if abs((r.top + r.bottom) // 2 - cy) < 90:
                        return b
            except Exception:
                continue
        return None

    def click_send(self):
        self.guard("الإرسال")
        btn = self.find_send_button()
        done = False
        if btn is not None:
            try:
                btn.invoke()
                done = True
            except Exception as ex:
                self.log(f"invoke فشل ({type(ex).__name__})، سأجرب Enter.")
        if not done:
            self.msg.click_input()
            time.sleep(0.2)
            self.guard("الإرسال بـ Enter")
            send_keys("{ENTER}")

    def wait_sent(self, timeout=8):
        """النجاح = تفريغ خانة الرسالة. هذا ليس إثباتاً للتسليم."""
        end = time.time() + timeout
        while time.time() < end:
            time.sleep(0.5)
            v = self.read_box(self.msg)
            if v is not None and v.strip() == "":
                return
        raise SendUncertain("بقي النص في الخانة بعد أمر الإرسال، لم أستطع تأكيد الإرسال.")

    def send_to(self, phone, message, name=""):
        term = name if name else phone
        for attempt in (1, 2):
            try:
                if self.msg is None or self.search is None:
                    self.locate()
                self.open_chat(term)
                self.verify_chat(phone, name)
                self.type_message(message)
                break
            except ChatMismatch:
                raise
            except Exception as ex:
                if attempt == 2:
                    raise
                self.log(f"إعادة محاولة بعد خطأ: {type(ex).__name__}: {ex}")
                self.search = self.msg = None
        try:
            self.click_send()
        except Exception:
            self._cleanup()
            raise
        self.wait_sent()

    def _cleanup(self):
        try:
            self.clear_box(self.msg, "خانة الرسالة")
        except Exception:
            pass


# ======================= الواجهة =======================
class App:
    def __init__(self, root):
        self.root = root
        root.title("SIKA WhatsApp Desktop Messenger")
        root.geometry("960x740")
        self.recs = []
        self.q = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.consent = tk.BooleanVar(value=False)
        self._build()
        self._refresh_buttons()
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(100, self._poll)

    def _build(self):
        top = ttk.Frame(self.root, padding=8)
        top.pack(fill="x")
        self.btn_import = ttk.Button(top, text="استيراد Excel", command=self.import_excel)
        self.btn_import.pack(side="left")
        self.lbl_file = ttk.Label(top, text="لم يتم اختيار ملف")
        self.lbl_file.pack(side="left", padx=10)

        mid = ttk.Frame(self.root, padding=(8, 0))
        mid.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(mid, columns=("n", "phone", "name", "status"),
                                 show="headings", height=9)
        for c, t, w in (("n", "#", 50), ("phone", "رقم الهاتف", 200),
                        ("name", "الاسم", 220), ("status", "الحالة", 160)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="center")
        self.tree.tag_configure(SENT, foreground="#0a7a2f")
        self.tree.tag_configure(FAILED, foreground="#c0392b")
        self.tree.tag_configure(SENDING, foreground="#b9770e")
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

        msgf = ttk.LabelFrame(self.root, text="الرسالة", padding=6)
        msgf.pack(fill="x", padx=8, pady=6)
        self.txt_msg = tk.Text(msgf, height=6, wrap="word", font=("Segoe UI", 11))
        self.txt_msg.pack(fill="x")

        ttk.Checkbutton(
            self.root, variable=self.consent,
            text="أؤكد أن جميع المستلمين في القائمة وافقوا على تلقي هذه الرسائل"
        ).pack(anchor="w", padx=10)

        ctl = ttk.Frame(self.root, padding=8)
        ctl.pack(fill="x")
        self.btn_start = ttk.Button(ctl, text="بدء الإرسال", command=self.start)
        self.btn_stop = ttk.Button(ctl, text="إيقاف الإرسال", command=self.stop)
        self.btn_resume = ttk.Button(ctl, text="استكمال الإرسال", command=self.resume)
        for b in (self.btn_start, self.btn_stop, self.btn_resume):
            b.pack(side="left", padx=4)

        self.progress = ttk.Progressbar(self.root, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=(4, 0))
        self.lbl_stats = ttk.Label(self.root, text="ناجحة: 0   فاشلة: 0   متبقية: 0")
        self.lbl_stats.pack(anchor="w", padx=10, pady=2)

        logf = ttk.LabelFrame(self.root, text="السجل", padding=4)
        logf.pack(fill="both", expand=True, padx=8, pady=6)
        self.log_box = scrolledtext.ScrolledText(logf, height=9, state="disabled", font=("Consolas", 9))
        self.log_box.pack(fill="both", expand=True)

    def _running(self):
        return self.worker is not None and self.worker.is_alive()

    def _pending_count(self):
        return sum(1 for r in self.recs if r["status"] == PENDING)

    def _refresh_buttons(self):
        run = self._running()
        has = bool(self.recs)
        self.btn_import.config(state="disabled" if run else "normal")
        self.btn_start.config(state="normal" if (has and not run) else "disabled")
        self.btn_stop.config(state="normal" if run else "disabled")
        resumable = (not run) and has and self._pending_count() > 0 and \
            any(r["status"] != PENDING for r in self.recs)
        self.btn_resume.config(state="normal" if resumable else "disabled")

    def _refresh_stats(self):
        ok = sum(1 for r in self.recs if r["status"] == SENT)
        bad = sum(1 for r in self.recs if r["status"] == FAILED)
        self.lbl_stats.config(text=f"ناجحة: {ok}   فاشلة: {bad}   متبقية: {self._pending_count()}")
        self.progress["maximum"] = max(len(self.recs), 1)
        self.progress["value"] = ok + bad

    def _set_status(self, idx, status):
        r = self.recs[idx]
        r["status"] = status
        self.tree.item(str(idx), values=(idx + 1, r["phone"], r["name"], status), tags=(status,))
        self._refresh_stats()

    def log(self, text):
        logging.info(text)
        self.q.put(("log", text))

    def _append_log(self, text):
        self.log_box.config(state="normal")
        self.log_box.insert("end", time.strftime("%H:%M:%S ") + text + "\n")
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def import_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            phones, skipped = load_phones(path)
        except Exception as ex:
            messagebox.showerror("خطأ", f"تعذر قراءة الملف:\n{ex}")
            return
        if not phones:
            messagebox.showwarning("تنبيه", "لم أجد أرقاماً صالحة (8 إلى 15 رقماً).")
            return
        self.recs = [{"phone": p, "name": n, "status": PENDING} for p, n in phones]
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(self.recs):
            self.tree.insert("", "end", iid=str(i),
                             values=(i + 1, r["phone"], r["name"], r["status"]))
        self.lbl_file.config(text=os.path.basename(path))
        self._append_log(f"تم استيراد {len(phones)} رقماً، وتجاهل {skipped} قيمة غير صالحة.")
        self._refresh_stats()
        self._refresh_buttons()

    def _validate(self):
        if not self.consent.get():
            messagebox.showwarning("تنبيه", "يجب تأكيد موافقة المستلمين أولاً.")
            return None
        msg = self.txt_msg.get("1.0", "end").strip()
        if not msg:
            messagebox.showwarning("تنبيه", "اكتب الرسالة أولاً.")
            return None
        return msg

    def start(self):
        msg = self._validate()
        if msg is None or self._running():
            return
        for i in range(len(self.recs)):
            self._set_status(i, PENDING)
        self._launch(msg)

    def resume(self):
        msg = self._validate()
        if msg is None or self._running():
            return
        self._launch(msg)

    def stop(self):
        self.stop_event.set()
        self._append_log("طُلب الإيقاف: سينتهي المستلم الحالي ثم يتوقف.")

    def _launch(self, msg):
        self.stop_event.clear()
        self.worker = threading.Thread(target=self._run, args=(msg,), daemon=True)
        self.worker.start()
        self._refresh_buttons()

    def _run(self, message):
        try:
            try:
                import comtypes
                comtypes.CoInitialize()
            except Exception:
                pass
            drv = WhatsAppDriver(self.log)
            drv.connect()
            pending = [i for i, r in enumerate(self.recs) if r["status"] == PENDING]
            self.log(f"بدء الإرسال إلى {len(pending)} مستلماً.")
            for n, i in enumerate(pending):
                if self.stop_event.is_set():
                    break
                phone = self.recs[i]["phone"]
                name = self.recs[i].get("name", "")
                self.q.put(("status", i, SENDING))
                try:
                    drv.send_to(phone, message, name)
                    self.q.put(("status", i, SENT))
                    self.log(f"[{phone}] تم الإرسال (تفريغ الخانة بعد الإرسال).")
                except SendUncertain as ex:
                    self.q.put(("status", i, FAILED))
                    self.log(f"[{phone}] غير مؤكد: {ex} تحقق يدوياً قبل إعادة الإرسال.")
                except Exception as ex:
                    self.q.put(("status", i, FAILED))
                    self.log(f"[{phone}] فشل: {type(ex).__name__}: {ex}")
                    logging.exception("send failure")
                if n < len(pending) - 1 and not self.stop_event.is_set():
                    self.log(f"انتظار {SEND_GAP_SECONDS} ثانية...")
                    for _ in range(SEND_GAP_SECONDS):
                        if self.stop_event.wait(1):
                            break
        except Exception as ex:
            self.log(f"خطأ عام: {type(ex).__name__}: {ex}")
            logging.exception("worker failure")
        finally:
            self.q.put(("done",))

    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "log":
                    self._append_log(item[1])
                elif item[0] == "status":
                    self._set_status(item[1], item[2])
                elif item[0] == "done":
                    for i, r in enumerate(self.recs):
                        if r["status"] == SENDING:
                            self._set_status(i, PENDING)
                    self._append_log("انتهت العملية أو توقفت.")
                    self.worker = None
                    self._refresh_buttons()
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _on_close(self):
        if self._running():
            if not messagebox.askyesno("تأكيد", "الإرسال جارٍ. هل تريد الإغلاق؟"):
                return
            self.stop_event.set()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()