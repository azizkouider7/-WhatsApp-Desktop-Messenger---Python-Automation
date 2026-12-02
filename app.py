# -*- coding: utf-8 -*-
"""
SIKA WhatsApp Desktop Messenger  (نسخة محسّنة)
يتحكم في WhatsApp Business Desktop المفتوح على Windows باستخدام pywinauto.
البحث بالرقم فقط. يُنشئ تقرير Excel تلقائياً بالأرقام التي لم يُؤكَّد الإرسال إليها.
"""
import os
import re
import time
import ctypes
import queue
import logging
import threading
import tkinter as tk
from datetime import datetime
from tkinter import ttk, filedialog, messagebox, scrolledtext

from pywinauto import Desktop
from pywinauto.keyboard import send_keys
import pyperclip
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ======================= الإعدادات (قابلة للتعديل) =======================
SEND_GAP_SECONDS = 15        # الفاصل بعد كل رسالة تم تنفيذ إرسالها (لا تخفضه كثيراً)
NO_SEND_GAP_SECONDS = 2      # الفاصل بعد رقم لم تُرسل إليه أي رسالة (غير موجود / فشل قبل الإرسال)
DRY_RUN = False              # True: يلصق الرسالة ولا يرسلها (للتجربة)
REQUIRE_CLOSE = True         # يرفض المستلم إذا تعذر إغلاق المحادثة المفتوحة قبل البحث

VERIFY_RECIPIENT = True      # فحص ترويسة المحادثة بعد فتحها
ALLOW_UNVERIFIED_HEADER = True
# True : إذا ظهر اسم جهة اتصال في الترويسة (لا يمكن مطابقته بالرقم) يُسمح بالإرسال مع تسجيل تحذير.
#        إذا ظهر رقم مختلف في الترويسة يُمنع الإرسال دائماً.
# False: لا يُرسل إلا إذا طابق الرقم في الترويسة (صارم؛ لن تُرسل لجهات الاتصال المحفوظة بأسماء).

MAX_CONSECUTIVE_ERRORS = 5   # إيقاف العملية بعد هذا العدد من الأخطاء التقنية المتتالية (الباقي يبقى PENDING)

SEARCH_MIN_WAIT = 0.5        # أقل انتظار لتحديث نتائج البحث
SEARCH_TIMEOUT = 4.0         # أقصى انتظار لاستقرار نتائج البحث / ظهور النص في خانة البحث
CHAT_TIMEOUT = 5.0           # أقصى انتظار لظهور خانة الرسالة بعد فتح المحادثة
MESSAGE_TIMEOUT = 4.0        # أقصى انتظار لتطابق النص الملصوق
SEND_TIMEOUT = 8.0           # أقصى انتظار لتفريغ خانة الرسالة بعد الإرسال
CLOSE_TIMEOUT = 1.5          # أقصى انتظار لإغلاق المحادثة بعد Esc
VERIFY_TIMEOUT = 2.0         # أقصى انتظار لظهور ترويسة المحادثة
POLL_INTERVAL = 0.15         # فاصل الفحص المتكرر
UI_SETTLE = 0.15             # توقف قصير بعد النقر
HEADER_ZONE_PX = 150         # ارتفاع منطقة ترويسة المحادثة من أعلى النافذة

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTS_DIR = os.path.join(BASE_DIR, "Reports")
LOG_FILE = os.path.join(BASE_DIR, "sika_log.txt")
SEND_BUTTON_NAMES = ("Send", "إرسال", "Envoyer")

PENDING, SENDING, SENT, FAILED, UNCERTAIN = "PENDING", "SENDING", "SENT", "FAILED", "UNCERTAIN"
ALL_STATUSES = (PENDING, SENDING, SENT, FAILED, UNCERTAIN)
STATUS_LABELS = {
    PENDING: "في الانتظار",
    SENDING: "جارٍ الإرسال",
    SENT: "تم الإرسال",
    FAILED: "فشل الإرسال",
    UNCERTAIN: "غير مؤكد",
}

user32 = ctypes.windll.user32
GA_ROOT = 2

logging.basicConfig(filename=LOG_FILE, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s %(levelname)s %(message)s")


class ChatMismatch(Exception):
    """لم تُفتح محادثة للمستلم، أو تعذر التأكد من أنها محادثته."""


class SendUncertain(Exception):
    """لم نستطع تأكيد الإرسال."""


# ======================= دوال مساعدة =======================
_BIDI = "\u200e\u200f\u202a\u202b\u202c\u2066\u2067\u2068\u2069"
_PHONE_LIKE = re.compile(r"^\+?[\d\s\-()]+$")
_ILLEGAL_XLSX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def chars_signature(s):
    return sorted(c for c in (s or "") if not c.isspace() and c not in _BIDI)


def digits_only(s):
    return re.sub(r"\D", "", s or "")


def phone_key(term):
    """الجزء الأخير من الرقم المستخدم لمطابقة ترويسة المحادثة."""
    return term[-8:] if len(term) >= 8 else term


def load_phones(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise ValueError("الملف فارغ.")

    keys = ("phone", "tel", "mobile", "number", "هاتف", "رقم", "جوال", "موبايل", "numero", "numéro")
    col, start, found = 0, 0, False
    for i, c in enumerate(rows[0]):
        if isinstance(c, str) and any(k in c.lower() for k in keys):
            col, start, found = i, 1, True
            break
    if not found and rows[0] and isinstance(rows[0][0], str) and not re.search(r"\d", rows[0][0]):
        start = 1

    phones, seen, skipped = [], set(), 0
    for row in rows[start:]:
        if row is None or len(row) <= col or row[col] is None:
            continue
        v = row[col]
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        d = digits_only(str(v))
        if not (8 <= len(d) <= 15):
            skipped += 1
            continue
        if d in seen:
            continue
        seen.add(d)
        phones.append(d)
    return phones, skipped


# ======================= تقارير Excel =======================
def _clean(text):
    return _ILLEGAL_XLSX.sub("", str(text or ""))


def _set_text(cell, value):
    """يكتب نصاً صرفاً (بدون تحويله إلى صيغة أو رقم)."""
    cell.value = _clean(value)
    cell.data_type = "s"
    cell.number_format = "@"


def latest_report():
    try:
        files = [os.path.join(REPORTS_DIR, f) for f in os.listdir(REPORTS_DIR)
                 if f.startswith("SIKA_Failed_Recipients_") and f.lower().endswith(".xlsx")]
    except OSError:
        return None
    return max(files, key=os.path.getmtime) if files else None


def build_report(recs, start_dt, end_dt, outcome, reports_dir=REPORTS_DIR):
    """يُنشئ ملف Excel (ورقتان) ويعيد مساره. SENT لا يُدرج أبداً في الورقة الأولى."""
    os.makedirs(reports_dir, exist_ok=True)

    rows, counts = [], {s: 0 for s in ALL_STATUSES}
    defaults = {
        FAILED: "فشل الإرسال / Send failed",
        PENDING: "لم تتم معالجة الرقم / Not processed",
        UNCERTAIN: "نتيجة الإرسال غير مؤكدة / Send result not confirmed",
    }
    for r in recs:
        st = UNCERTAIN if r["status"] == SENDING else r["status"]
        counts[st] += 1
        if st != SENT:
            rows.append((r["phone"], st, r.get("error") or defaults[st]))

    wb = Workbook()
    ws = wb.active
    ws.title = "Failed Recipients"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF", size=11)
    colors = {
        FAILED: ("F8D7DA", "842029"),
        PENDING: ("FFF3CD", "664D03"),
        UNCERTAIN: ("FCE4D6", "843C0C"),
    }

    headers = ("#", "Phone Number", "Status", "Error Details")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font, cell.border = head_fill, head_font, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    widths = [len(h) for h in headers]
    if rows:
        for n, (phone, st, err) in enumerate(rows, 1):
            r = n + 1
            c1 = ws.cell(row=r, column=1, value=n)
            c2 = ws.cell(row=r, column=2)
            _set_text(c2, phone)
            c3 = ws.cell(row=r, column=3)
            _set_text(c3, st)
            c4 = ws.cell(row=r, column=4)
            _set_text(c4, err)
            fill, fcolor = colors[st]
            for c in (c1, c2, c3, c4):
                c.border = border
                c.alignment = Alignment(vertical="top", wrap_text=(c is c4))
            c1.alignment = Alignment(horizontal="center", vertical="top")
            c2.alignment = Alignment(horizontal="center", vertical="top")
            c3.alignment = Alignment(horizontal="center", vertical="top")
            c3.fill = PatternFill("solid", fgColor=fill)
            c3.font = Font(bold=True, color=fcolor)
            widths[0] = max(widths[0], len(str(n)))
            widths[1] = max(widths[1], len(phone))
            widths[2] = max(widths[2], len(st))
            widths[3] = max(widths[3], min(len(err), 80))
        last_row = len(rows) + 1
    else:
        ws.cell(row=2, column=1, value="-").alignment = Alignment(horizontal="center")
        _set_text(ws.cell(row=2, column=2), "—")
        _set_text(ws.cell(row=2, column=3), SENT)
        _set_text(ws.cell(row=2, column=4),
                  "لا توجد أرقام فاشلة؛ نُفذت جميع عمليات الإرسال بنجاح / All sends were executed successfully")
        for c in range(1, 5):
            ws.cell(row=2, column=c).border = border
        widths[3] = 70
        last_row = 2

    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(max(w + 4, 8), 90)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:D{last_row}"

    # ---------- Summary ----------
    sm = wb.create_sheet("Summary")
    duration = max(0, int((end_dt - start_dt).total_seconds()))
    h, rem = divmod(duration, 3600)
    m, s = divmod(rem, 60)
    outcome_text = {
        "completed": "Completed / اكتمل",
        "stopped": "Stopped by user / أوقفه المستخدم",
        "error": "Stopped by error / توقف بسبب خطأ",
        "closed": "Application closed / أُغلق البرنامج",
    }.get(outcome, outcome)
    info = [
        ("Total Recipients", len(recs), "إجمالي المستلمين"),
        ("Successfully Sent", counts[SENT], "تم تأكيد تنفيذ الإرسال"),
        ("Failed", counts[FAILED], "فشل الإرسال"),
        ("Pending", counts[PENDING], "لم تتم معالجتها"),
        ("Uncertain", counts[UNCERTAIN], "نتيجة غير مؤكدة"),
        ("Execution Start Time", start_dt.strftime("%Y-%m-%d %H:%M:%S"), "وقت البدء"),
        ("Execution End Time", end_dt.strftime("%Y-%m-%d %H:%M:%S"), "وقت الانتهاء"),
        ("Total Execution Duration", f"{h:02d}:{m:02d}:{s:02d}", "مدة التنفيذ"),
        ("Run Outcome", outcome_text, "حالة التشغيل"),
    ]
    for c, t in enumerate(("Metric", "Value", "الوصف"), 1):
        cell = sm.cell(row=1, column=c, value=t)
        cell.fill, cell.font, cell.border = head_fill, head_font, border
        cell.alignment = Alignment(horizontal="center")
    for r, (label, value, ar) in enumerate(info, 2):
        a = sm.cell(row=r, column=1, value=label)
        a.font = Font(bold=True)
        b = sm.cell(row=r, column=2)
        if isinstance(value, int):
            b.value = value
        else:
            _set_text(b, value)
        c = sm.cell(row=r, column=3, value=ar)
        for x in (a, b, c):
            x.border = border
        b.alignment = Alignment(horizontal="center")
    sm.column_dimensions["A"].width = 28
    sm.column_dimensions["B"].width = 40
    sm.column_dimensions["C"].width = 28
    sm.freeze_panes = "A2"

    stamp = end_dt.strftime("%Y-%m-%d_%H-%M-%S")
    path = os.path.join(reports_dir, f"SIKA_Failed_Recipients_{stamp}.xlsx")
    k = 2
    while os.path.exists(path):
        path = os.path.join(reports_dir, f"SIKA_Failed_Recipients_{stamp}_{k}.xlsx")
        k += 1
    wb.save(path)
    return path


# ======================= التحكم في WhatsApp =======================
class WhatsAppDriver:
    def __init__(self, log):
        self.log = log
        self.win = None
        self.root = None
        self.search = None
        self.msg = None
        self._btn = None
        self.attempted_send = False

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
        self.guard("تحديد خانة البحث")
        self.locate_search()

    # ---------- التركيز ----------
    def is_fg(self):
        return user32.GetAncestor(user32.GetForegroundWindow(), GA_ROOT) == self.root

    def _wait_fg(self, timeout):
        end = time.time() + timeout
        while True:
            if self.is_fg():
                return True
            if time.time() >= end:
                return False
            time.sleep(0.05)

    def ensure_fg(self):
        if self.is_fg():
            return True
        try:
            if self.win.is_minimized():
                self.win.restore()
                end = time.time() + 1.5
                while time.time() < end and self.win.is_minimized():
                    time.sleep(0.05)
        except Exception:
            pass
        for _ in range(3):
            try:
                self.win.set_focus()
            except Exception:
                pass
            if self._wait_fg(0.6):
                return True
            user32.keybd_event(0x12, 0, 0, 0)   # Alt
            user32.keybd_event(0x12, 0, 2, 0)
            user32.SetForegroundWindow(self.root)
            if self._wait_fg(0.6):
                return True
        return False

    def guard(self, step):
        if not self.is_fg() and not self.ensure_fg():
            raise RuntimeError(f"WhatsApp ليست النافذة النشطة قبل: {step}. لم أكتب شيئاً.")

    # ---------- تحديد العناصر ----------
    @staticmethod
    def _alive(elem):
        try:
            r = elem.rectangle()
            return r.width() > 0 and r.height() > 0
        except Exception:
            return False

    def _unique_edits(self):
        uniq = {}
        for e in self.win.descendants(control_type="Edit"):
            try:
                r = e.rectangle()
                uniq[(r.left, r.top, r.right, r.bottom)] = e
            except Exception:
                continue
        return uniq

    def locate_search(self):
        uniq = self._unique_edits()
        if not uniq:
            raise RuntimeError("لم أجد أي خانة إدخال في نافذة WhatsApp.")
        by_id = [e for e in uniq.values() if e.element_info.automation_id == "_r_a_"]
        self.search = by_id[0] if by_id else min(uniq.values(), key=lambda e: e.rectangle().top)
        self.log(f"خانة البحث: {self.search.rectangle()}")

    def ensure_search(self):
        """يعيد استخدام خانة البحث المخزنة ما دامت صالحة."""
        if self.search is None or not self._alive(self.search):
            self.locate_search()

    def _msg_candidate(self, uniq):
        """أدنى خانة تختلف عن خانة البحث وتقع تحتها، أو None."""
        sr = self.search.rectangle()
        others = [e for k, e in uniq.items() if (k[0], k[1]) != (sr.left, sr.top) and k[1] > sr.top]
        return max(others, key=lambda e: e.rectangle().top) if others else None

    def _scan_msg(self):
        return self._msg_candidate(self._unique_edits())

    def locate_msg(self, timeout=None):
        """يتوقف فور ظهور خانة الرسالة؛ الرقم غير المحفوظ يفشل عند انتهاء المهلة."""
        end = time.time() + (CHAT_TIMEOUT if timeout is None else timeout)
        while True:
            cand = self._scan_msg()
            if cand is not None:
                self.msg = cand
                self._btn = None
                return
            if time.time() >= end:
                break
            time.sleep(POLL_INTERVAL)
        raise ChatMismatch("لم تُفتح محادثة: الرقم غير محفوظ أو غير موجود في WhatsApp.")

    def close_chat(self):
        """يغلق المحادثة المفتوحة بـ Esc ويتوقف فور اختفائها."""
        for _ in range(3):
            if self._scan_msg() is None:
                return True
            self.guard("إغلاق المحادثة")
            send_keys("{ESC}")
            end = time.time() + CLOSE_TIMEOUT
            while time.time() < end:
                time.sleep(POLL_INTERVAL)
                if self._scan_msg() is None:
                    return True
        return self._scan_msg() is None

    # ---------- قراءة ----------
    @staticmethod
    def read_box(elem):
        try:
            return elem.get_value()
        except Exception:
            return None

    def _ensure_clipboard(self, text):
        norm = text.replace("\r\n", "\n")
        try:
            cur = pyperclip.paste()
        except Exception:
            cur = None
        if cur is None or cur.replace("\r\n", "\n") != norm:
            pyperclip.copy(text)

    # ---------- فتح المحادثة ----------
    def _results_count(self):
        try:
            return len(self.win.descendants(control_type="ListItem"))
        except Exception:
            return -1

    def _wait_results(self):
        """ينتظر حتى يستقر عدد نتائج البحث (قراءتان متتاليتان متساويتان) أو انتهاء المهلة."""
        time.sleep(SEARCH_MIN_WAIT)
        end = time.time() + SEARCH_TIMEOUT
        prev = None
        while time.time() < end:
            n = self._results_count()
            if n == prev:
                return
            prev = n
            time.sleep(POLL_INTERVAL)

    def _type_search(self, term):
        self.guard("كتابة البحث")
        self.search.click_input()
        time.sleep(UI_SETTLE)
        self.guard("كتابة البحث بعد النقر")
        send_keys("^a" + term, pause=0.01)     # يستبدل أي نص قديم دفعة واحدة
        end = time.time() + SEARCH_TIMEOUT / 2
        while True:
            v = self.read_box(self.search)
            if v is not None and digits_only(v) == term and len(v.strip()) <= len(term) + 6:
                return True
            if time.time() >= end:
                return False
            time.sleep(0.1)

    def open_chat(self, term):
        self.ensure_search()
        if not self._type_search(term):
            self.guard("تفريغ البحث")
            send_keys("^a{BACKSPACE}")
            time.sleep(UI_SETTLE)
            if not self._type_search(term):
                raise RuntimeError("تعذر كتابة الرقم في خانة البحث والتحقق منه.")
        self._wait_results()
        self.guard("فتح المحادثة")
        send_keys("{ENTER}")

    # ---------- التحقق من المستلم ----------
    def _header_texts(self):
        try:
            wr = self.win.rectangle()
            sr = self.search.rectangle()
            out = []
            for t in self.win.descendants(control_type="Text"):
                try:
                    r = t.rectangle()
                    if r.left >= sr.right - 5 and (r.top - wr.top) < HEADER_ZONE_PX:
                        txt = "".join(c for c in t.window_text() if c not in _BIDI).strip()
                        if txt:
                            out.append(txt)
                except Exception:
                    continue
            return out
        except Exception:
            return []

    def verify_recipient(self, term):
        if not VERIFY_RECIPIENT:
            return
        key = phone_key(term)
        end = time.time() + VERIFY_TIMEOUT
        texts = []
        while True:
            texts = self._header_texts()
            if texts or time.time() >= end:
                break
            time.sleep(POLL_INTERVAL)
        phones = [digits_only(t) for t in texts if _PHONE_LIKE.match(t) and len(digits_only(t)) >= 7]
        if any(key in p for p in phones):
            return
        if phones:
            raise ChatMismatch(f"المحادثة المفتوحة تعرض رقماً مختلفاً {phones[0]!r}؛ لم يُرسل شيء.")
        if ALLOW_UNVERIFIED_HEADER:
            self.log(f"تحذير: لا يمكن مطابقة الرقم مع الترويسة (اسم جهة اتصال؟) {texts[:4]!r}")
            return
        raise ChatMismatch(f"تعذر التحقق من أن المحادثة تخص الرقم؛ الترويسة: {texts[:4]!r}")

    # ---------- كتابة الرسالة والإرسال ----------
    def type_message(self, message):
        want = chars_signature(message)
        rb = None
        for attempt in (1, 2):
            self._ensure_clipboard(message)
            self.guard("لصق الرسالة")
            self.msg.click_input()
            time.sleep(UI_SETTLE)
            self.guard("لصق الرسالة بعد النقر")
            send_keys("^a^v")                   # استبدال المحتوى القديم بلصقة واحدة
            end = time.time() + MESSAGE_TIMEOUT
            while True:
                rb = self.read_box(self.msg)
                if rb is not None and chars_signature(rb) == want:
                    return
                if time.time() >= end:
                    break
                time.sleep(0.1)
            self.log(f"لصق الرسالة، محاولة {attempt}: المقروء {(rb or '')[:60]!r}")
            self.locate_msg()
        raise RuntimeError(f"النص في الخانة لا يطابق الرسالة بعد محاولتين. آخر قراءة: {(rb or '')[:80]!r}")

    def find_send_button(self):
        mr = self.msg.rectangle()
        cy = (mr.top + mr.bottom) // 2

        def ok(b):
            try:
                if b.window_text() in SEND_BUTTON_NAMES:
                    r = b.rectangle()
                    return abs((r.top + r.bottom) // 2 - cy) < 90
            except Exception:
                pass
            return False

        if self._btn is not None and ok(self._btn):
            return self._btn
        self._btn = None
        for b in self.win.descendants(control_type="Button"):
            if ok(b):
                self._btn = b
                return b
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
                self.log(f"invoke فشل ({type(ex).__name__})")
                v = self.read_box(self.msg)
                if v is not None and v.strip() == "":
                    return                      # أُرسلت فعلاً على الأرجح؛ لا Enter ثانية
        if not done:
            self.msg.click_input()
            time.sleep(UI_SETTLE)
            self.guard("الإرسال بـ Enter")
            send_keys("{ENTER}")

    def wait_sent(self):
        """النجاح = تفريغ خانة الرسالة. هذا ليس إثباتاً للتسليم أو القراءة."""
        end = time.time() + SEND_TIMEOUT
        while time.time() < end:
            time.sleep(POLL_INTERVAL)
            v = self.read_box(self.msg)
            if v is not None and v.strip() == "":
                return
        raise SendUncertain("بقي النص في الخانة بعد أمر الإرسال، لم أستطع تأكيد الإرسال.")

    def send_to(self, phone, message):
        self.attempted_send = False
        term = digits_only(phone).lstrip("0")
        if not term:
            raise ChatMismatch("رقم غير صالح.")
        self.guard("بدء المستلم")
        self.ensure_search()
        if not self.close_chat():
            self.log("تحذير: تعذر إغلاق المحادثة المفتوحة بـ Esc.")
            if REQUIRE_CLOSE:
                raise ChatMismatch("المحادثة السابقة ما زالت مفتوحة؛ لن أرسل حتى لا تصل الرسالة إلى محادثة خاطئة.")
        self.msg = None
        self._btn = None
        self.open_chat(term)
        self.locate_msg()                      # لا تظهر الخانة إلا إذا فُتحت محادثة
        self.verify_recipient(term)            # لا نكتفي بظهور خانة الرسالة
        self.type_message(message)
        if DRY_RUN:
            self.log(f"[تجربة] لُصقت الرسالة ولم تُرسل. تحقق بعينك أنها محادثة {phone}.")
            self._cleanup()
            raise SendUncertain("وضع التجربة: لم يُرسل شيء (متوقع).")
        self.attempted_send = True
        try:
            self.click_send()
        except Exception:
            v = self.read_box(self.msg)
            if v is not None and v.strip() == "":
                raise SendUncertain("حدث خطأ أثناء الإرسال لكن الخانة فُرّغت؛ النتيجة غير مؤكدة.")
            self._cleanup()
            raise
        self.wait_sent()

    def _cleanup(self):
        try:
            self.guard("تنظيف خانة الرسالة")
            self.msg.click_input()
            time.sleep(UI_SETTLE)
            send_keys("^a{BACKSPACE}")
        except Exception:
            pass


# ======================= الواجهة =======================
class App:
    def __init__(self, root):
        self.root = root
        root.title("SIKA WhatsApp Desktop Messenger")
        root.geometry("920x780")
        self.recs = []
        self.counts = {s: 0 for s in ALL_STATUSES}
        self.q = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.run_start = datetime.now()
        self.last_report = latest_report()
        self.closing = False
        self.close_deadline = 0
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
        self.tree = ttk.Treeview(mid, columns=("n", "phone", "status"), show="headings", height=9)
        for c, t, w in (("n", "#", 50), ("phone", "رقم الهاتف", 260), ("status", "الحالة", 160)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="center")
        self.tree.tag_configure(SENT, foreground="#0a7a2f")
        self.tree.tag_configure(FAILED, foreground="#c0392b")
        self.tree.tag_configure(SENDING, foreground="#b9770e")
        self.tree.tag_configure(UNCERTAIN, foreground="#d35400")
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

        ctl = ttk.Frame(self.root, padding=(8, 8, 8, 2))
        ctl.pack(fill="x")
        self.btn_start = ttk.Button(ctl, text="بدء الإرسال", command=self.start)
        self.btn_stop = ttk.Button(ctl, text="إيقاف الإرسال", command=self.stop)
        self.btn_resume = ttk.Button(ctl, text="استكمال الإرسال", command=self.resume)
        self.btn_retry = ttk.Button(ctl, text="إعادة محاولة الفاشلة", command=self.retry_failed)
        for b in (self.btn_start, self.btn_stop, self.btn_resume, self.btn_retry):
            b.pack(side="left", padx=4)

        rep = ttk.Frame(self.root, padding=(8, 2, 8, 8))
        rep.pack(fill="x")
        self.btn_report = ttk.Button(rep, text="فتح تقرير Excel", command=self.open_report)
        self.btn_folder = ttk.Button(rep, text="فتح مجلد التقارير", command=self.open_reports_folder)
        for b in (self.btn_report, self.btn_folder):
            b.pack(side="left", padx=4)

        self.progress = ttk.Progressbar(self.root, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=(4, 0))
        self.lbl_stats = ttk.Label(self.root, text="ناجحة: 0   فاشلة: 0   غير مؤكدة: 0   متبقية: 0")
        self.lbl_stats.pack(anchor="w", padx=10, pady=2)

        logf = ttk.LabelFrame(self.root, text="السجل", padding=4)
        logf.pack(fill="both", expand=True, padx=8, pady=6)
        self.log_box = scrolledtext.ScrolledText(logf, height=9, state="disabled", font=("Consolas", 9))
        self.log_box.pack(fill="both", expand=True)

    # ---------- حالة الأزرار والإحصائيات ----------
    def _running(self):
        return self.worker is not None and self.worker.is_alive()

    def _pending_count(self):
        return self.counts[PENDING]

    def _refresh_buttons(self):
        run = self._running() or self.worker is not None
        has = bool(self.recs)
        self.btn_import.config(state="disabled" if run else "normal")
        self.btn_start.config(state="normal" if (has and not run) else "disabled")
        self.btn_stop.config(state="normal" if run else "disabled")
        resumable = (not run) and has and self._pending_count() > 0 and \
            self._pending_count() < len(self.recs)
        self.btn_resume.config(state="normal" if resumable else "disabled")
        self.btn_retry.config(state="normal" if ((not run) and self.counts[FAILED] > 0) else "disabled")
        has_report = bool(self.last_report and os.path.exists(self.last_report))
        self.btn_report.config(state="normal" if has_report else "disabled")

    def _refresh_stats(self):
        c = self.counts
        self.lbl_stats.config(text=f"ناجحة: {c[SENT]}   فاشلة: {c[FAILED]}   "
                                   f"غير مؤكدة: {c[UNCERTAIN]}   متبقية: {c[PENDING] + c[SENDING]}")
        self.progress["maximum"] = max(len(self.recs), 1)
        self.progress["value"] = c[SENT] + c[FAILED] + c[UNCERTAIN]

    def _set_status(self, idx, status, err=None):
        r = self.recs[idx]
        self.counts[r["status"]] -= 1
        self.counts[status] += 1
        r["status"] = status
        if err is not None:
            r["error"] = err
        self.tree.item(str(idx), values=(idx + 1, r["phone"], STATUS_LABELS[status]), tags=(status,))
        self._refresh_stats()

    def log(self, text):
        """آمنة للاستدعاء من أي Thread."""
        logging.info(text)
        self.q.put(("log", text))

    def _append_log(self, text):
        self.log_box.config(state="normal")
        self.log_box.insert("end", time.strftime("%H:%M:%S ") + text + "\n")
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    # ---------- الاستيراد ----------
    def import_excel(self):
        if self._running():
            return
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
        self.recs = [{"phone": p, "status": PENDING, "error": ""} for p in phones]
        self.counts = {s: 0 for s in ALL_STATUSES}
        self.counts[PENDING] = len(phones)
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(self.recs):
            self.tree.insert("", "end", iid=str(i),
                             values=(i + 1, r["phone"], STATUS_LABELS[PENDING]), tags=(PENDING,))
        self.lbl_file.config(text=os.path.basename(path))
        self._append_log(f"تم استيراد {len(phones)} رقماً، وتجاهل {skipped} قيمة غير صالحة.")
        self._refresh_stats()
        self._refresh_buttons()

    # ---------- التحكم ----------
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
        if self._running() or self.worker is not None:
            return
        msg = self._validate()
        if msg is None:
            return
        if self._pending_count() != len(self.recs):
            if not messagebox.askyesno(
                    "تأكيد",
                    "ستُعاد كل الحالات إلى «في الانتظار» وقد تُرسل الرسالة مرة ثانية لأرقام سبق الإرسال إليها.\n"
                    "للمتابعة من حيث توقفت استخدم «استكمال الإرسال».\n\nهل تريد البدء من جديد؟"):
                return
        for i in range(len(self.recs)):
            self._set_status(i, PENDING, "")
        self._launch(msg)

    def resume(self):
        if self._running() or self.worker is not None:
            return
        msg = self._validate()
        if msg is None:
            return
        self._launch(msg)

    def retry_failed(self):
        if self._running() or self.worker is not None:
            return
        failed = [i for i, r in enumerate(self.recs) if r["status"] == FAILED]
        if not failed:
            return
        if not messagebox.askyesno(
                "إعادة محاولة الفاشلة",
                f"سيُعاد {len(failed)} رقماً فاشلاً إلى «في الانتظار» ثم اضغط «استكمال الإرسال».\n"
                "الأرقام «غير المؤكدة» لن تُعاد تلقائياً لأنها قد تكون أُرسلت فعلاً.\n\nمتابعة؟"):
            return
        for i in failed:
            self._set_status(i, PENDING, "")
        self._append_log(f"أُعيد {len(failed)} رقماً فاشلاً إلى قائمة الانتظار.")
        self._refresh_buttons()

    def stop(self):
        if not self.stop_event.is_set():
            self.stop_event.set()
            self._append_log("طُلب الإيقاف: سينتهي المستلم الحالي ثم يتوقف وينشئ التقرير.")

    def _launch(self, msg):
        pending = [i for i, r in enumerate(self.recs) if r["status"] == PENDING]
        if not pending:
            return
        self.stop_event.clear()
        self.run_start = datetime.now()
        self.worker = threading.Thread(target=self._run, args=(msg, pending), daemon=True)
        self.worker.start()
        self._refresh_buttons()

    # ---------- العامل (لا يلمس Tkinter إطلاقاً) ----------
    def _wait_gap(self, seconds):
        end = time.time() + seconds
        while time.time() < end:
            if self.stop_event.wait(0.25):
                return

    def _run(self, message, pending):
        outcome, processed, consecutive = "completed", 0, 0
        com_ready = False
        try:
            try:
                import comtypes
                comtypes.CoInitialize()
                com_ready = True
            except Exception:
                pass
            drv = WhatsAppDriver(self.log)
            drv.connect()
            self.log(f"بدء الإرسال إلى {len(pending)} مستلماً." + (" (وضع التجربة)" if DRY_RUN else ""))
            for n, i in enumerate(pending):
                if self.stop_event.is_set():
                    break
                phone = self.recs[i]["phone"]
                self.q.put(("status", i, SENDING, ""))
                try:
                    drv.send_to(phone, message)
                    status, err = SENT, ""
                    consecutive = 0
                    self.log(f"[{phone}] تم تنفيذ الإرسال (تفريغ الخانة؛ ليس إثباتاً للتسليم).")
                except SendUncertain as ex:
                    status, err = UNCERTAIN, str(ex)
                    consecutive = 0
                    self.log(f"[{phone}] غير مؤكد: {ex}")
                except ChatMismatch as ex:
                    status, err = FAILED, str(ex)
                    consecutive = 0
                    self.log(f"[{phone}] فشل: {ex}")
                except Exception as ex:
                    status, err = FAILED, f"{type(ex).__name__}: {ex}"
                    consecutive += 1
                    self.log(f"[{phone}] فشل: {err}")
                    logging.exception("send failure")
                self.q.put(("status", i, status, err))
                processed += 1

                if consecutive >= MAX_CONSECUTIVE_ERRORS:
                    self.log(f"توقف تلقائي: {consecutive} أخطاء تقنية متتالية. تبقى الأرقام المتبقية PENDING.")
                    outcome = "error"
                    break
                if n < len(pending) - 1 and not self.stop_event.is_set():
                    gap = SEND_GAP_SECONDS if drv.attempted_send else NO_SEND_GAP_SECONDS
                    self.log(f"انتظار {gap} ثانية...")
                    self._wait_gap(gap)
            if outcome == "completed" and processed < len(pending):
                outcome = "stopped"
        except Exception as ex:
            outcome = "error"
            self.log(f"خطأ عام: {type(ex).__name__}: {ex}")
            logging.exception("worker failure")
        finally:
            if com_ready:
                try:
                    import comtypes
                    comtypes.CoUninitialize()
                except Exception:
                    pass
            self.q.put(("done", outcome, datetime.now()))

    # ---------- التقرير ----------
    def _finalize(self, outcome, end_dt, notify=True):
        for i, r in enumerate(self.recs):
            if r["status"] == SENDING:
                self._set_status(i, UNCERTAIN, "انقطعت العملية أثناء معالجة هذا الرقم؛ النتيجة غير مؤكدة.")
        if not self.recs:
            return
        try:
            path = build_report(self.recs, self.run_start, end_dt, outcome)
        except Exception as ex:
            self._append_log(f"تعذر إنشاء تقرير Excel: {type(ex).__name__}: {ex}")
            logging.exception("report failure")
            for r in self.recs:       # لا تضيع النتائج: تُحفظ في ملف السجل
                if r["status"] != SENT:
                    logging.error("UNSENT %s %s %s", r["phone"], r["status"], r.get("error", ""))
            if notify:
                self.root.after(50, lambda: messagebox.showerror(
                    "تقرير Excel", f"تعذر إنشاء التقرير:\n{ex}\n\nحُفظت الأرقام غير المرسلة في {LOG_FILE}"))
            return
        self.last_report = path
        c = self.counts
        self._append_log(f"تم إنشاء التقرير: {path}")
        self._append_log(f"الملخص: ناجحة {c[SENT]} | فاشلة {c[FAILED]} | غير مؤكدة {c[UNCERTAIN]} | متبقية {c[PENDING]}")
        if notify:
            self.root.after(50, lambda: messagebox.showinfo("تقرير Excel", f"تم إنشاء التقرير:\n{path}"))

    def open_report(self):
        path = self.last_report
        if not path or not os.path.exists(path):
            self.last_report = latest_report()
            path = self.last_report
        if not path:
            messagebox.showwarning("تنبيه", "لا يوجد تقرير بعد.")
            self._refresh_buttons()
            return
        try:
            os.startfile(path)
        except Exception as ex:
            messagebox.showerror("خطأ", f"تعذر فتح التقرير:\n{ex}")

    def open_reports_folder(self):
        try:
            os.makedirs(REPORTS_DIR, exist_ok=True)
            os.startfile(REPORTS_DIR)
        except Exception as ex:
            messagebox.showerror("خطأ", f"تعذر فتح مجلد التقارير:\n{ex}")

    # ---------- حلقة الواجهة ----------
    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "log":
                    self._append_log(item[1])
                elif item[0] == "status":
                    self._set_status(item[1], item[2], item[3])
                elif item[0] == "done":
                    self.worker = None
                    self._append_log("انتهت العملية أو توقفت.")
                    self._finalize(item[1], item[2], notify=not self.closing)
                    self._refresh_buttons()
        except queue.Empty:
            pass
        if self.closing:
            if self.worker is None:
                self.root.destroy()
                return
            if time.time() > self.close_deadline:
                self._finalize("closed", datetime.now(), notify=False)
                self.root.destroy()
                return
        self.root.after(100, self._poll)

    def _on_close(self):
        if self._running():
            if not messagebox.askyesno("تأكيد", "الإرسال جارٍ. سينتهي المستلم الحالي ثم يُنشأ التقرير ويُغلق البرنامج. متابعة؟"):
                return
            self.closing = True
            self.close_deadline = time.time() + 90
            self.stop_event.set()
            self.btn_stop.config(state="disabled")
            self._append_log("جارٍ إنهاء المستلم الحالي قبل الإغلاق...")
            return
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()