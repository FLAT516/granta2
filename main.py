# -*- coding: utf-8 -*-
"""Гранта — учёт расходов на автомобиль. Android (Kivy)."""
import os, io, json, uuid, calendar, zipfile
from datetime import datetime, date
from xml.sax.saxutils import escape

from kivy.app import App
from kivy.lang import Builder
from kivy.metrics import dp, sp
from kivy.utils import platform, get_color_from_hex as hx
from kivy.clock import Clock
from kivy.animation import Animation
from kivy.properties import (NumericProperty, StringProperty, ListProperty,
                             ObjectProperty, BooleanProperty)
from kivy.core.window import Window
from kivy.core.text import Label as CoreLabel
from kivy.graphics import Color, Rectangle, RoundedRectangle, Ellipse, Line
from kivy.uix.widget import Widget
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.togglebutton import ToggleButton
from kivy.uix.textinput import TextInput
from kivy.uix.spinner import Spinner
from kivy.uix.dropdown import DropDown
from kivy.uix.modalview import ModalView
from kivy.uix.behaviors import ButtonBehavior
from kivy.uix.screenmanager import ScreenManager, Screen, SlideTransition

IS_ANDROID = platform == "android"

C = {
    "bg":      hx("#F4EEFB"),
    "bg2":     hx("#FBF7FF"),
    "purple":  hx("#6750A4"),
    "purple2": hx("#7E67C0"),
    "deep":    hx("#3B2C6B"),
    "magenta": hx("#E91E63"),
    "amber":   hx("#FF9800"),
    "green":   hx("#2E9E5B"),
    "blue":    hx("#2196F3"),
    "text":    hx("#332B4D"),
    "gray":    hx("#8E88A6"),
    "chip":    hx("#E7DEF7"),
    "field":   hx("#F1EAFB"),
    "white":   (1, 1, 1, 1),
    "scrim":   (0.16, 0.11, 0.28, 0.55),
    "snack":   hx("#2E2545"),
}
PIE = ["#6750A4", "#E91E63", "#FF9800", "#2E9E5B", "#2196F3",
       "#9C27B0", "#00897B", "#795548"]

MAIN = ["Бензин", "ТО", "Ремонт авто", "Автотовары", "Разное"]
SECTIONS = MAIN[1:]
MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
          "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
MONTHS_S = ["янв", "фев", "мар", "апр", "мая", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]
WD = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
WDL = ["П", "В", "С", "Ч", "П", "С", "В"]
# доли ширины колонок таблицы истории (в сумме 1.0) и короткие заголовки для экрана
COLW = [0.16, 0.18, 0.24, 0.11, 0.12, 0.06, 0.13]
THEAD = ["Дата", "Категория", "Название", "Литры", "Км", "Шт.", "Сумма"]
HEAD = ["Дата", "Категория", "Название", "Литры", "Км", "Кол-во", "Сумма"]


# ---------------------------------------------------------------- утилиты
def money(v):
    s = f"{v:,.2f}".replace(",", " ")
    return s[:-3] if s.endswith(".00") else s


def num(s):
    return float(str(s).strip().replace(",", ".").replace(" ", ""))


def amount_of(s):
    s = (s or "").strip()
    if not s:
        raise ValueError("Введите сумму")
    try:
        v = num(s)
    except Exception:
        raise ValueError("Сумма должна быть числом")
    if v < 0:
        raise ValueError("Сумма не может быть отрицательной")
    return v


def opt_num(s, label):
    s = (s or "").strip()
    if not s:
        return None
    try:
        v = num(s)
    except Exception:
        raise ValueError(f"{label} должно быть числом")
    if v < 0:
        raise ValueError(f"{label} не может быть отрицательным")
    return v


def dshow(iso):
    return datetime.strptime(iso, "%Y-%m-%d").strftime("%d.%m.%Y")


def fkm(v):
    if v is None:
        return ""
    return f"{v:,.0f}".replace(",", " ") if float(v).is_integer() else f"{v:g}"


def fqty(v):
    return "" if v is None else f"{v:g}"


def plabel(sel):
    if sel["mode"] == "month":
        return f"{MONTHS[sel['month'] - 1]} {sel['year']}"
    if sel["mode"] == "year":
        return f"{sel['year']} год"
    return "Всё время"


def normalize(d):
    d["categories"] = list(MAIN)
    d.setdefault("records", [])
    nbc = d.get("names_by_cat")
    if not isinstance(nbc, dict):
        nbc = {}
        for r in d["records"]:
            c, n = r.get("category"), r.get("name")
            if c in SECTIONS and n:
                nbc.setdefault(c, [])
                if n not in nbc[c]:
                    nbc[c].append(n)
    for c in SECTIONS:
        nbc[c] = [x for x in nbc.get(c, []) if isinstance(x, str) and x.strip()]
    d["names_by_cat"] = nbc
    d.pop("names", None)
    return d


def check_backup(d):
    """Бросает исключение, если файл не похож на копию «Гранты»."""
    if not isinstance(d.get("records"), list):
        raise ValueError("нет записей")
    for r in d["records"]:
        datetime.strptime(r["date"], "%Y-%m-%d")
        if not isinstance(r["amount"], (int, float)):
            raise ValueError("неверная сумма")
        if not all(isinstance(r[k], str) for k in ("id", "type", "category", "name")):
            raise ValueError("неверная запись")


def write_xlsx(header, rows, sheet="Гранта"):
    """Минимальный корректный .xlsx без внешних зависимостей."""
    def col(i):
        s = ""
        i += 1
        while i:
            i, r = divmod(i - 1, 26)
            s = chr(65 + r) + s
        return s

    def cell(i, j, v, style=0):
        ref = f"{col(i)}{j}"
        st = f' s="{style}"' if style else ""
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}"{st}><v>{v}</v></c>'
        if v is None or v == "":
            return f'<c r="{ref}"{st}/>'
        return (f'<c r="{ref}"{st} t="inlineStr"><is>'
                f'<t xml:space="preserve">{escape(str(v))}</t></is></c>')

    data = [header] + rows
    body = []
    for j, row in enumerate(data, 1):
        cells = "".join(cell(i, j, v, 1 if j == 1 else 0) for i, v in enumerate(row))
        body.append(f'<row r="{j}">{cells}</row>')
    widths = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>'
                     for i, w in enumerate([12, 15, 30, 9, 13, 9, 13]))
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '</sheetView></sheetViews>'
        f'<cols>{widths}</cols><sheetData>{"".join(body)}</sheetData></worksheet>')
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF3B2C6B"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
        '</styleSheet>')
    ct = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>')
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    wb = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>')
    wbrels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wbrels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


# ---------------------------------------------------------------- хранилище
def _activity():
    from jnius import autoclass
    return autoclass("org.kivy.android.PythonActivity").mActivity


class Storage:
    def __init__(self, app):
        self.internal = app.user_data_dir
        os.makedirs(self.internal, exist_ok=True)
        self.external = None
        if IS_ANDROID:
            try:
                f = _activity().getExternalFilesDir(None)
                if f:
                    self.external = f.getAbsolutePath()
            except Exception:
                pass
        else:
            self.external = os.path.join(os.path.expanduser("~"), "Granta")
        if self.external:
            try:
                os.makedirs(self.external, exist_ok=True)
            except Exception:
                self.external = None

    def dirs(self):
        return [d for d in (self.internal, self.external) if d]

    def save_public(self, name, data, mime):
        if IS_ANDROID:
            try:
                from jnius import autoclass
                if autoclass("android.os.Build$VERSION").SDK_INT >= 29:
                    loc = self._ms_save(name, data, mime)
                    if loc:
                        return loc
            except Exception:
                pass
            try:
                from jnius import autoclass
                Env = autoclass("android.os.Environment")
                base = Env.getExternalStoragePublicDirectory(
                    Env.DIRECTORY_DOWNLOADS).getAbsolutePath()
                folder = os.path.join(base, "Granta")
                os.makedirs(folder, exist_ok=True)
                with open(os.path.join(folder, name), "wb") as f:
                    f.write(data)
                return "Download/Granta/" + name
            except Exception:
                pass
        if self.external:
            with open(os.path.join(self.external, name), "wb") as f:
                f.write(data)
            return self.external + "/" + name
        with open(os.path.join(self.internal, name), "wb") as f:
            f.write(data)
        return "внутренняя память приложения"

    def _ms_save(self, name, data, mime):
        from jnius import autoclass
        act = _activity()
        CV = autoclass("android.content.ContentValues")
        MS = autoclass("android.provider.MediaStore$Downloads")
        v = CV()
        v.put("_display_name", name)
        v.put("mime_type", mime)
        v.put("relative_path", "Download/Granta")
        res = act.getContentResolver()
        uri = res.insert(MS.EXTERNAL_CONTENT_URI, v)
        if uri is None:
            return None
        out = res.openOutputStream(uri)
        out.write(data)
        out.flush()
        out.close()
        return "Download/Granta/" + name

    def list_backups(self):
        items = []
        for d in self.dirs():
            try:
                for fn in sorted(os.listdir(d)):
                    if fn.lower().endswith(".json"):
                        p = os.path.join(d, fn)
                        items.append({"name": fn, "where": "память приложения",
                                      "read": lambda p=p: open(p, "rb").read()})
            except Exception:
                pass
        if IS_ANDROID:
            try:
                items.extend(self._ms_list())
            except Exception:
                pass
        return items

    def _ms_list(self):
        from jnius import autoclass
        if autoclass("android.os.Build$VERSION").SDK_INT < 29:
            return []
        act = _activity()
        MS = autoclass("android.provider.MediaStore$Downloads")
        CU = autoclass("android.content.ContentUris")
        res = act.getContentResolver()
        proj = ["_id", "_display_name"]
        cur = res.query(MS.EXTERNAL_CONTENT_URI, proj,
                        "relative_path LIKE ?",
                        ["Download/Granta/%"], None)
        out = []
        if cur is None:
            return out
        while cur.moveToNext():
            _id, nm = cur.getLong(0), cur.getString(1)
            if not nm.lower().endswith(".json"):
                continue
            uri = CU.withAppendedId(MS.EXTERNAL_CONTENT_URI, _id)
            out.append({"name": nm, "where": "Download/Granta",
                        "read": lambda u=uri: self._ms_read(u)})
        cur.close()
        return out

    def _ms_read(self, uri):
        res = _activity().getContentResolver()
        ins = res.openInputStream(uri)
        data = bytearray()
        chunk = bytearray(8192)
        try:
            while True:
                n = ins.read(chunk)
                if n < 0:
                    break
                data += chunk[:n]
                if len(data) > 10 * 1024 * 1024:
                    raise ValueError("Файл слишком большой")
        finally:
            ins.close()
        return bytes(data)

    def pick_file(self, on_done, on_error):
        """Системный выбор файла: память телефона, карта памяти, Диск и т.д."""
        from jnius import autoclass
        from android import activity
        Intent = autoclass("android.content.Intent")
        code = 4711

        def result(request, status, intent):
            if request != code:
                return
            activity.unbind(on_activity_result=result)
            if status != -1 or intent is None:  # -1 = RESULT_OK, иначе отмена
                return
            uri = intent.getData()

            def load(dt):
                try:
                    item = {"name": self._file_name(uri), "read": lambda: self._ms_read(uri)}
                except Exception as e:
                    on_error(e)
                    return
                on_done(item)
            Clock.schedule_once(load, 0)  # вернуться в поток интерфейса

        intent = Intent(Intent.ACTION_OPEN_DOCUMENT)
        intent.addCategory(Intent.CATEGORY_OPENABLE)
        intent.setType("*/*")  # у .json на разных телефонах разный тип
        activity.bind(on_activity_result=result)
        try:
            _activity().startActivityForResult(intent, code)
        except Exception:
            activity.unbind(on_activity_result=result)
            raise

    def _file_name(self, uri):
        cur = _activity().getContentResolver().query(uri, None, None, None, None)
        name = None
        if cur is not None:
            i = cur.getColumnIndex("_display_name")
            if i >= 0 and cur.moveToFirst():
                name = cur.getString(i)
            cur.close()
        return name or "выбранный файл"

# ---------------------------------------------------------------- KV
KV = """
<PillButton>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: 1,1,1,1
    bold: True
    font_size: sp(16)
    size_hint_y: None
    height: dp(56)
    canvas.before:
        Color:
            rgba: 0.15,0.10,0.28,0.16
        RoundedRectangle:
            pos: self.x + dp(2), self.y - dp(4)
            size: self.size
            radius: [self.height/2]
        Color:
            rgba: root.bg
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [self.height/2]
        Color:
            rgba: 1,1,1,0.10
        RoundedRectangle:
            pos: self.x, self.y + self.height*0.48
            size: self.width, self.height*0.52
            radius: [self.height/2]
        Color:
            rgba: root.dot
        Ellipse:
            pos: self.x + dp(18), self.center_y - dp(6)
            size: dp(12), dp(12)

<Card>:
    canvas.before:
        Color:
            rgba: 0.15,0.10,0.28,0.10
        RoundedRectangle:
            pos: self.x + dp(1), self.y - dp(3)
            size: self.size
            radius: [dp(22)]
        Color:
            rgba: root.bg
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(22)]

<Sheet>:
    canvas.before:
        Color:
            rgba: 0.15,0.10,0.28,0.22
        RoundedRectangle:
            pos: self.x + dp(2), self.y - dp(6)
            size: self.size
            radius: [dp(26)]
        Color:
            rgba: 1,1,1,1
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(26)]
        Color:
            rgba: app.C['purple']
        RoundedRectangle:
            pos: self.x, self.top - dp(6)
            size: self.width, dp(6)
            radius: [dp(26), dp(26), 0, 0]

<Chip>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: app.C['text'] if self.state == 'normal' else (1,1,1,1)
    bold: True
    font_size: sp(13)
    size_hint: None, None
    height: dp(36)
    width: max(dp(56), self.texture_size[0] + dp(26))
    canvas.before:
        Color:
            rgba: app.C['purple'] if self.state == 'down' else app.C['chip']
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(18)]

<MiniBtn>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: app.C['purple']
    bold: True
    font_size: sp(13)
    size_hint: None, None
    height: dp(34)
    width: max(dp(52), self.texture_size[0] + dp(20))
    canvas.before:
        Color:
            rgba: app.C['field']
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(17)]

<Field>:
    multiline: False
    input_type: 'text'
    keyboard_suggestions: False
    write_tab: False
    font_size: sp(16)
    padding: [dp(14), dp(15), dp(14), dp(12)]
    background_color: 0,0,0,0
    foreground_color: app.C['text']
    hint_text_color: app.C['gray']
    cursor_color: app.C['purple']
    selection_color: 0.40,0.31,0.64,0.25
    size_hint_y: None
    height: dp(52)
    canvas.before:
        Color:
            rgba: app.C['field']
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(14)]
        # последний цвет в canvas.before — это цвет текста и подсказки
        Color:
            rgba: app.C['gray'] if not self.text else app.C['text']
    canvas.after:
        Color:
            rgba: app.C['purple'] if self.focus else (0.15,0.10,0.28,0.10)
        Line:
            rounded_rectangle: (self.x, self.y, self.width, self.height, dp(14))
            width: dp(1.3)

<Spin>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: 1,1,1,1
    bold: True
    font_size: sp(14)
    size_hint: None, None
    height: dp(40)
    canvas.before:
        Color:
            rgba: app.C['purple']
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(12)]
    option_cls: 'DropItem'

<DropItem>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: app.C['text']
    font_size: sp(15)
    size_hint_y: None
    height: dp(44)
    canvas.before:
        Color:
            rgba: app.C['field'] if self.state == 'down' else (1,1,1,1)
        Rectangle:
            pos: self.pos
            size: self.size

<SuggestItem>:
    background_normal: ''
    background_down: ''
    background_color: 0,0,0,0
    color: app.C['text']
    font_size: sp(15)
    size_hint_y: None
    height: dp(42)
    canvas.before:
        Color:
            rgba: app.C['field'] if self.state == 'down' else (1,1,1,1)
        Rectangle:
            pos: self.pos
            size: self.size
"""


class PillButton(Button):
    bg = ListProperty(C["purple"])
    dot = ListProperty((0, 0, 0, 0))

    def on_state(self, *_):
        self.bg = C["purple2"] if self.state == "down" else C["purple"]


class Card(BoxLayout):
    bg = ListProperty((1, 1, 1, 1))


class Sheet(BoxLayout):
    pass


class Chip(ToggleButton):
    pass


class MiniBtn(Button):
    pass


class Field(TextInput):
    pass


class Spin(Spinner):
    pass


class DropItem(Button):
    pass


class SuggestItem(Button):
    pass


class Backdrop(Widget):
    def __init__(self, **kw):
        super().__init__(**kw)
        self.bind(pos=self.redraw, size=self.redraw)
        Clock.schedule_once(self.redraw, 0)

    def redraw(self, *_):
        self.canvas.clear()
        w, h = self.width, self.height
        if w <= 1 or h <= 1:
            return
        top, bot = hx("#E9DEF9"), hx("#FBF7FF")
        steps = 28
        with self.canvas:
            for i in range(steps):
                t = i / (steps - 1)
                col = [top[k] + (bot[k] - top[k]) * t for k in range(3)]
                Color(rgba=col + [1])
                Rectangle(pos=(self.x, self.y + h * (1 - (i + 1) / steps)),
                          size=(w, h / steps + 1))
            Color(rgba=C["purple"][:3] + [0.10])
            Ellipse(pos=(self.x - w * 0.35, self.top - w * 0.55), size=(w * 0.95, w * 0.95))
            Color(rgba=C["magenta"][:3] + [0.07])
            Ellipse(pos=(self.x + w * 0.55, self.top - w * 0.42), size=(w * 0.7, w * 0.7))
            Color(rgba=C["blue"][:3] + [0.06])
            Ellipse(pos=(self.x + w * 0.1, self.y - w * 0.3), size=(w * 0.8, w * 0.8))


class CountLabel(Label):
    value = NumericProperty(0)

    def on_value(self, *_):
        self.text = money(self.value) + " ₽"


def lbl(text, size=15, color=None, bold=False, halign="left", **kw):
    l = Label(text=text, font_size=sp(size), color=color or C["text"], bold=bold,
              halign=halign, valign="middle", size_hint_y=None, **kw)
    l.bind(width=lambda i, w: setattr(i, "text_size", (w, None)))
    l.bind(texture_size=lambda i, s: setattr(i, "height", max(dp(24), s[1] + dp(4))))
    return l


# ---------------------------------------------------------------- диалоги
class BaseModal(ModalView):
    def __init__(self, **kw):
        super().__init__(size_hint=(0.94, None), background_color=(0, 0, 0, 0),
                         overlay_color=C["scrim"], auto_dismiss=True, **kw)
        self.sheet = Sheet(orientation="vertical", padding=[dp(20), dp(22), dp(20), dp(18)],
                           spacing=dp(10), size_hint_y=None)
        self.sheet.bind(minimum_height=self.sheet.setter("height"))
        self.add_widget(self.sheet)
        self.bind(height=lambda *_: None)
        self.sheet.bind(height=self._fit)
        self.opacity = 0

    def _fit(self, inst, h):
        self.height = min(h + dp(4), Window.height * 0.9)

    def on_open(self):
        Animation(opacity=1, d=0.16, t="out_quad").start(self)

    def title(self, text, sub=None):
        self.sheet.add_widget(lbl(text, 20, C["deep"], True))
        if sub:
            self.sheet.add_widget(lbl(sub, 12, C["gray"]))

    def buttons(self, items):
        row = BoxLayout(size_hint_y=None, height=dp(46), spacing=dp(8))
        row.add_widget(Widget())
        for text, cb, primary in items:
            b = MiniBtn(text=text) if not primary else PillButton(text=text, height=dp(44),
                                                                  font_size=sp(14),
                                                                  size_hint_x=None, width=dp(130))
            b.bind(on_release=lambda _b, c=cb: c())
            row.add_widget(b)
        self.sheet.add_widget(row)


class Confirm(BaseModal):
    def __init__(self, title, text, on_yes, yes="Да", **kw):
        super().__init__(**kw)
        self.title(title)
        self.sheet.add_widget(lbl(text, 15, C["text"]))
        self.buttons([("Отмена", self.dismiss, False), (yes, lambda: (self.dismiss(), on_yes()), True)])


class NameDialog(BaseModal):
    def __init__(self, app, section, old=None, **kw):
        super().__init__(**kw)
        self.app, self.section, self.old = app, section, old
        self.title("Новое название" if not old else "Переименовать", section)
        self.f = Field(hint_text="Название")
        if old:
            self.f.text = old
        self.sheet.add_widget(self.f)
        self.buttons([("Отмена", self.dismiss, False), ("Сохранить", self.save, True)])

    def save(self):
        new = self.f.text.strip()
        if not new:
            self.app.notify("Введите название")
            return
        lst = self.app.data["names_by_cat"].setdefault(self.section, [])
        if new in lst and new != self.old:
            self.app.notify("Такое название уже есть в разделе")
            return
        if self.old:
            self.app.data["names_by_cat"][self.section] = [new if x == self.old else x for x in lst]
            for r in self.app.data["records"]:
                if r.get("category") == self.section and r.get("name") == self.old:
                    r["name"] = new
        else:
            lst.append(new)
        self.app.save()
        self.dismiss()
        self.app.refresh_all()
        self.app.notify("Сохранено")


class DateDialog(BaseModal):
    def __init__(self, initial, on_pick, **kw):
        super().__init__(**kw)
        self.sel = datetime.strptime(initial, "%Y-%m-%d").date()
        self.vy, self.vm = self.sel.year, self.sel.month
        self.on_pick = on_pick
        head = Card(orientation="vertical", padding=[dp(16), dp(12)], spacing=dp(2),
                    size_hint_y=None, height=dp(84), bg=C["deep"])
        self.ylab = Label(text=str(self.vy), font_size=sp(13), color=hx("#D9CCF2"),
                          size_hint_y=None, height=dp(20), halign="left")
        self.ylab.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.big = Label(font_size=sp(24), bold=True, color=(1, 1, 1, 1),
                         size_hint_y=None, height=dp(36), halign="left")
        self.big.bind(size=lambda i, s: setattr(i, "text_size", s))
        head.add_widget(self.ylab)
        head.add_widget(self.big)
        self.sheet.add_widget(head)
        nav = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        b1 = MiniBtn(text="<", width=dp(44))
        b1.bind(on_release=lambda *_: self.shift(-1))
        self.mlab = Label(font_size=sp(15), bold=True, color=C["text"])
        b2 = MiniBtn(text=">", width=dp(44))
        b2.bind(on_release=lambda *_: self.shift(1))
        nav.add_widget(b1); nav.add_widget(self.mlab); nav.add_widget(b2)
        self.sheet.add_widget(nav)
        wdrow = GridLayout(cols=7, size_hint_y=None, height=dp(24))
        for x in WDL:
            wdrow.add_widget(Label(text=x, font_size=sp(12), color=C["gray"]))
        self.sheet.add_widget(wdrow)
        self.grid = GridLayout(cols=7, size_hint_y=None, spacing=dp(2))
        self.grid.bind(minimum_height=self.grid.setter("height"))
        self.sheet.add_widget(self.grid)
        self.buttons([("Отмена", self.dismiss, False), ("OK", self.ok, True)])
        self.redraw()

    def shift(self, d):
        self.vm += d
        if self.vm < 1:
            self.vm, self.vy = 12, self.vy - 1
        if self.vm > 12:
            self.vm, self.vy = 1, self.vy + 1
        self.redraw()

    def redraw(self):
        self.ylab.text = str(self.vy)
        self.big.text = f"{WD[self.sel.weekday()]}, {self.sel.day} {MONTHS_S[self.sel.month-1]}."
        self.mlab.text = f"{MONTHS[self.vm-1]} {self.vy}"
        self.grid.clear_widgets()
        weeks = calendar.monthcalendar(self.vy, self.vm)
        self.grid.height = dp(44) * len(weeks)
        for week in weeks:
            for day in week:
                if not day:
                    self.grid.add_widget(Widget(size_hint_y=None, height=dp(42)))
                    continue
                on = (day == self.sel.day and self.vm == self.sel.month and self.vy == self.sel.year)
                b = Button(text=str(day), background_normal="", background_color=(0, 0, 0, 0),
                           color=(1, 1, 1, 1) if on else C["text"], bold=on,
                           font_size=sp(15), size_hint_y=None, height=dp(42))
                b.bind(on_release=lambda _b, d=day: self.pick(d))
                with b.canvas.before:
                    b._c = Color(rgba=C["purple"] if on else (0, 0, 0, 0))
                    b._e = Ellipse(pos=(b.center_x - dp(19), b.center_y - dp(19)), size=(dp(38), dp(38)))
                b.bind(pos=self._mv, size=self._mv)
                self.grid.add_widget(b)

    def _mv(self, b, *_):
        b._e.pos = (b.center_x - dp(19), b.center_y - dp(19))

    def pick(self, d):
        self.sel = date(self.vy, self.vm, d)
        self.redraw()

    def ok(self):
        self.on_pick(self.sel.isoformat())
        self.dismiss()


class PeriodDialog(BaseModal):
    def __init__(self, app, current, on_pick, **kw):
        super().__init__(**kw)
        self.app, self.on_pick = app, on_pick
        today = date.today()
        ys = {datetime.strptime(r["date"], "%Y-%m-%d").year for r in app.data["records"]}
        lo, hi = min(ys | {today.year}) - 1, max(ys | {today.year}) + 1
        self.years = [str(y) for y in range(hi, lo - 1, -1)]
        self.title("Период", "Любой месяц и год")
        self.mode = current["mode"]
        row = BoxLayout(size_hint_y=None, height=dp(38), spacing=dp(6))
        self.tabs = {}
        for key, name in (("month", "Месяц"), ("year", "Год"), ("all", "Всё время")):
            c = Chip(text=name, group="per", state="down" if self.mode == key else "normal")
            c.bind(on_release=lambda _c, k=key: self.set_mode(k))
            self.tabs[key] = c
            row.add_widget(c)
        self.sheet.add_widget(row)

        r1 = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(6))
        prev = MiniBtn(text="<", width=dp(44)); prev.bind(on_release=lambda *_: self.shift(-1))
        nxt = MiniBtn(text=">", width=dp(44)); nxt.bind(on_release=lambda *_: self.shift(1))
        self.sm = Spin(text=MONTHS[current.get("month", today.month) - 1], values=MONTHS, width=dp(126))
        self.sy = Spin(text=str(current.get("year", today.year)), values=self.years, width=dp(88))
        r1.add_widget(prev); r1.add_widget(self.sm); r1.add_widget(self.sy); r1.add_widget(nxt)
        self.sheet.add_widget(r1)

        r2 = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(6))
        r2.add_widget(lbl("Год целиком:", 14, C["gray"], size_hint_x=None, width=dp(110)))
        self.sy2 = Spin(text=str(current.get("year", today.year)), values=self.years, width=dp(88))
        r2.add_widget(self.sy2); r2.add_widget(Widget())
        self.sheet.add_widget(r2)
        self.buttons([("Отмена", self.dismiss, False), ("Показать", self.ok, True)])
        self.set_mode(self.mode)

    def set_mode(self, k):
        self.mode = k
        for key, c in self.tabs.items():
            c.state = "down" if key == k else "normal"
        self.sm.disabled = k != "month"
        self.sy.disabled = k != "month"
        self.sy2.disabled = k != "year"

    def shift(self, d):
        m = MONTHS.index(self.sm.text) + 1 + d
        y = int(self.sy.text)
        if m < 1:
            m, y = 12, y - 1
        if m > 12:
            m, y = 1, y + 1
        if str(y) not in self.years:
            self.years = sorted(set(self.years) | {str(y)}, key=int, reverse=True)
            self.sy.values = self.years
            self.sy2.values = self.years
        self.sm.text, self.sy.text = MONTHS[m - 1], str(y)
        self.set_mode("month")

    def ok(self):
        if self.mode == "month":
            sel = {"mode": "month", "month": MONTHS.index(self.sm.text) + 1, "year": int(self.sy.text)}
        elif self.mode == "year":
            sel = {"mode": "year", "year": int(self.sy2.text)}
        else:
            sel = {"mode": "all"}
        self.dismiss()
        self.on_pick(sel)


class FilesDialog(BaseModal):
    def __init__(self, app, on_pick, **kw):
        super().__init__(**kw)
        self.title("Восстановить", "Выберите файл резервной копии")
        items = app.storage.list_backups()
        if IS_ANDROID:
            browse = PillButton(text="Найти файл в памяти", height=dp(46), font_size=sp(14))
            browse.bind(on_release=lambda *_: (self.dismiss(), app.browse_backup(on_pick)))
            self.sheet.add_widget(browse)
        sv = ScrollView(size_hint_y=None, height=min(dp(300), max(dp(120), len(items) * dp(62))),
                        bar_width=dp(5), bar_color=C["purple"], bar_inactive_color=C["chip"],
                        scroll_type=["bars", "content"])
        box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(6))
        box.bind(minimum_height=box.setter("height"))
        if not items:
            box.add_widget(lbl("Копии не найдены. Создайте их кнопкой «Резервная копия».", 14, C["gray"]))
        for it in items:
            b = Button(text=f"{it['name']}\n{it['where']}", halign="left",
                       background_normal="", background_color=(0, 0, 0, 0),
                       color=C["text"], font_size=sp(14), size_hint_y=None, height=dp(58))
            b.bind(texture_size=lambda i, s: setattr(i, "text_size", (i.width - dp(24), None)))
            b.bind(width=lambda i, w: setattr(i, "text_size", (w - dp(24), None)))
            with b.canvas.before:
                Color(rgba=C["field"])
                rr = RoundedRectangle(pos=b.pos, size=b.size, radius=[dp(14)])
            b.bind(pos=lambda i, v, r=rr: setattr(r, "pos", v),
                   size=lambda i, v, r=rr: setattr(r, "size", v))
            b.bind(on_release=lambda _b, i=it: (self.dismiss(), on_pick(i)))
            box.add_widget(b)
        sv.add_widget(box)
        self.sheet.add_widget(sv)
        self.buttons([("Закрыть", self.dismiss, False)])


class SuggestField(BoxLayout):
    """Поле названия с выпадающим списком подсказок своего раздела."""
    def __init__(self, app, cat_idx, hint, **kw):
        super().__init__(orientation="vertical", size_hint_y=None, height=dp(52), **kw)
        self.app, self.cat_idx = app, cat_idx
        self.inp = Field(hint_text=hint)
        self.add_widget(self.inp)
        self.dd = DropDown(auto_width=False)
        self.dd.bind(on_select=lambda _i, v: setattr(self.inp, "text", v))
        self.inp.bind(text=self._on_text)
        self.inp.bind(on_text_validate=lambda *_: self.dd.dismiss())

    def _on_text(self, inst, val):
        t = val.strip().lower()
        self.dd.clear_widgets()
        if not t:
            self.dd.dismiss()
            return
        pool = self.app.suggestions(self.cat_idx)
        starts = [s for s in pool if s.lower().startswith(t)]
        rest = [s for s in pool if t in s.lower() and s not in starts]
        items = (starts + rest)[:6]
        if not items or (len(items) == 1 and items[0].lower() == t):
            self.dd.dismiss()
            return
        for s in items:
            b = SuggestItem(text=s, size_hint_x=None, width=self.inp.width)
            b.bind(on_release=lambda btn: self.dd.select(btn.text))
            self.dd.add_widget(b)
        self.dd.width = self.inp.width
        try:
            self.dd.open(self.inp)
        except Exception:
            pass

    @property
    def text(self):
        return self.inp.text

    @text.setter
    def text(self, v):
        self.inp.text = str(v)

    def dismiss(self):
        self.dd.dismiss()


class RecordDialog(BaseModal):
    def __init__(self, app, kind, cat_idx, rec=None, **kw):
        super().__init__(**kw)
        self.app, self.kind, self.cat_idx, self.rec = app, kind, cat_idx, rec
        self.title(app.cat(cat_idx) if not rec else "Редактирование",
                   None if not rec else app.cat(cat_idx))
        self.f_first = None
        self.f_km = self.f_qty = None
        if kind == "fuel":
            self.f_first = Field(hint_text="Например: 40", input_type="tel")
            self.add_field("Сколько литров залили", self.f_first)
        else:
            hints = {1: ("Что сделано по ТО", "Например: замена масла"),
                     2: ("Что ремонтировали", "Например: передние колодки"),
                     3: ("Что купили", "Например: щётки, незамерзайка"),
                     4: ("На что потратили", "Например: мойка, парковка")}
            caption, hint = hints[cat_idx]
            self.f_first = SuggestField(app, cat_idx, hint)
            self.add_field(caption, self.f_first)
            if cat_idx in (1, 2):
                self.f_km = Field(hint_text="Например: 125000", input_type="tel")
                self.add_field("Пробег, км (можно не заполнять)", self.f_km)
            if cat_idx == 3:
                self.f_qty = Field(hint_text="Например: 2", input_type="tel")
                self.add_field("Количество, шт. (можно не заполнять)", self.f_qty)
        self.f_sum = Field(hint_text="Например: 2500", input_type="tel")
        self.add_field("Сумма, руб. (можно 0)", self.f_sum)
        self.date_iso = rec["date"] if rec else date.today().isoformat()
        self.dbtn = PillButton(text="Дата: " + dshow(self.date_iso), height=dp(46),
                               font_size=sp(14), size_hint_x=None, width=dp(230))
        self.dbtn.bind(on_release=lambda *_: DateDialog(self.date_iso, self.set_date).open())
        self.sheet.add_widget(self.dbtn)
        if rec:
            self.f_first.text = f"{rec['liters']:g}" if kind == "fuel" else rec["name"]
            self.f_sum.text = f"{rec['amount']:g}"
            if self.f_km and rec.get("km") is not None:
                self.f_km.text = f"{rec['km']:g}"
            if self.f_qty and rec.get("qty") is not None:
                self.f_qty.text = f"{rec['qty']:g}"
            self.buttons([("Удалить", self.remove, False), ("Отмена", self.dismiss, False),
                          ("Сохранить", self.save, True)])
        else:
            self.buttons([("Отмена", self.dismiss, False), ("Добавить", self.save, True)])

    def add_field(self, caption, widget):
        self.sheet.add_widget(lbl(caption, 13, C["deep"], True))
        self.sheet.add_widget(widget)

    def set_date(self, iso):
        self.date_iso = iso
        self.dbtn.text = "Дата: " + dshow(iso)

    def _first_text(self):
        return self.f_first.text if isinstance(self.f_first, SuggestField) else self.f_first.text

    def save(self):
        try:
            first = self._first_text().strip()
            if not first:
                raise ValueError("Заполните первое поле")
            amt = amount_of(self.f_sum.text)
            km = opt_num(self.f_km.text, "Километраж") if self.f_km else None
            qty = opt_num(self.f_qty.text, "Кол-во") if self.f_qty else None
            liters = num(first) if self.kind == "fuel" else None
            if liters is not None and liters < 0:
                raise ValueError("Количество не может быть отрицательным")
        except ValueError as e:
            self.app.notify(str(e))
            return
        cat = self.app.cat(self.cat_idx)
        if self.rec:
            r = self.rec
            r.update({"name": cat if self.kind == "fuel" else first, "liters": liters,
                      "km": km, "qty": qty, "amount": amt, "date": self.date_iso})
            r.pop("demo", None)
        else:
            r = {"id": uuid.uuid4().hex, "type": self.kind, "category": cat,
                 "name": cat if self.kind == "fuel" else first, "liters": liters,
                 "km": km, "qty": qty, "amount": amt, "date": self.date_iso}
            self.app.data["records"].append(r)
        if self.kind != "fuel":
            self.app.remember_name(self.cat_idx, first)
        self.app.save()
        if isinstance(self.f_first, SuggestField):
            self.f_first.dismiss()
        self.dismiss()
        self.app.refresh_all()
        self.app.notify("Запись сохранена")

    def remove(self):
        self.dismiss()
        self.app.delete_records([self.rec["id"]])


class DetailDialog(BaseModal):
    def __init__(self, app, rec, **kw):
        super().__init__(**kw)
        self.app, self.rec = app, rec
        self.title(rec["name"], f"{rec['category']} · {dshow(rec['date'])}")
        card = Card(orientation="vertical", padding=[dp(16), dp(12)], spacing=dp(4),
                    size_hint_y=None, bg=C["field"])
        card.bind(minimum_height=card.setter("height"))
        rows = [("Сумма", money(rec["amount"]) + " ₽")]
        if rec.get("liters") is not None:
            rows.append(("Литры", f"{rec['liters']:g} л"))
            if rec["amount"] and rec["liters"]:
                rows.append(("Цена за литр", f"{rec['amount']/rec['liters']:.2f} ₽"))
        if rec.get("km") is not None:
            rows.append(("Километраж", fkm(rec["km"]) + " км"))
        if rec.get("qty") is not None:
            rows.append(("Кол-во", fqty(rec["qty"]) + " шт."))
        for k, v in rows:
            r = BoxLayout(size_hint_y=None, height=dp(30))
            r.add_widget(lbl(k, 14, C["gray"]))
            r.add_widget(lbl(v, 15, C["deep"], True, halign="right"))
            card.add_widget(r)
        self.sheet.add_widget(card)
        self.buttons([("Удалить", self.remove, False), ("Закрыть", self.dismiss, False),
                      ("Изменить", self.edit, True)])

    def edit(self):
        self.dismiss()
        self.app.edit_record(self.rec)

    def remove(self):
        self.dismiss()
        self.app.delete_records([self.rec["id"]])


class Snack(BoxLayout):
    def __init__(self, text, action=None, cb=None, **kw):
        super().__init__(size_hint=(None, None), height=dp(52), spacing=dp(8),
                         padding=[dp(18), dp(8)], **kw)
        self.cb = cb
        l = Label(text=text, font_size=sp(14), color=(1, 1, 1, 1), size_hint_x=None)
        l.bind(texture_size=lambda i, s: setattr(i, "width", s[0]))
        self.add_widget(l)
        if action:
            b = Button(text=action, font_size=sp(14), bold=True, color=hx("#C9B6FF"),
                       background_normal="", background_color=(0, 0, 0, 0),
                       size_hint_x=None, width=dp(96))
            b.bind(on_release=lambda *_: self.fire())
            self.add_widget(b)
        with self.canvas.before:
            Color(rgba=C["snack"])
            self._r = RoundedRectangle(pos=self.pos, size=self.size, radius=[dp(16)])
        self.bind(pos=self._sync, size=self._sync, minimum_width=self._w)
        Window.bind(on_resize=self._on_resize)
        Clock.schedule_once(self._w, 0)

    def _w(self, *_):
        self.width = min(max(self.minimum_width, dp(160)), Window.width - dp(24))
        self.place()

    def _sync(self, *_):
        self._r.pos, self._r.size = self.pos, self.size

    def _on_resize(self, *_):
        self.place()

    def place(self):
        self.x = (Window.width - self.width) / 2
        self.y = dp(22)

    def fire(self):
        if self.cb:
            self.cb()
        self.close()

    def close(self):
        Window.unbind(on_resize=self._on_resize)
        if self.parent:
            Window.remove_widget(self)


# ---------------------------------------------------------------- экраны
class BaseScreen(Screen):
    app = ObjectProperty(None)

    def topbar(self, title, right=None):
        bar = BoxLayout(size_hint_y=None, height=dp(58), spacing=dp(8), padding=[dp(12), dp(6)])
        back = Chip(text="<  Назад", state="normal")
        back.bind(on_release=lambda *_: self.app.go("home", "right"))
        bar.add_widget(back)
        t = Label(text=title, font_size=sp(18), bold=True, color=C["deep"])
        bar.add_widget(t)
        if right:
            bar.add_widget(right)
        return bar


class HomeScreen(BaseScreen):
    def build(self):
        self.clear_widgets()
        root = BoxLayout(orientation="vertical")
        self.add_widget(Backdrop())
        head = BoxLayout(orientation="vertical", size_hint_y=None, height=dp(150),
                         padding=[dp(22), dp(18), dp(22), dp(6)], spacing=dp(2))
        head.add_widget(Label(text="Гранта", font_size=sp(38), bold=True, color=C["deep"],
                              size_hint_y=None, height=dp(50), halign="left"))
        head.add_widget(lbl("Учёт расходов на автомобиль", 14, C["gray"]))
        self.sum = Card(padding=[dp(18), dp(12)], spacing=dp(10), size_hint_y=None,
                        height=dp(76), bg=(1, 1, 1, 0.92))
        self.s_total = CountLabel(font_size=sp(24), bold=True, color=C["deep"],
                                  size_hint_y=None, height=dp(34), halign="left")
        self.s_total.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.s_sub = lbl("", 12, C["gray"])
        left = BoxLayout(orientation="vertical")
        left.add_widget(lbl("Расходы за текущий месяц", 12, C["gray"]))
        left.add_widget(self.s_total)
        self.sum.add_widget(left)
        self.s_right = lbl("", 13, C["purple"], True, halign="right", size_hint_x=None, width=dp(120))
        self.sum.add_widget(self.s_right)
        head.add_widget(self.sum)
        root.add_widget(head)

        self.demo = Card(padding=[dp(16), dp(10)], size_hint_y=None, height=dp(52),
                         bg=hx("#FFF3E0"))
        self.demo_l = lbl("", 13, hx("#8A5A00"))
        self.demo.add_widget(self.demo_l)
        clr = MiniBtn(text="Очистить")
        clr.bind(on_release=lambda *_: self.app.clear_demo())
        self.demo.add_widget(clr)
        root.add_widget(self.demo)

        sv = ScrollView(bar_width=dp(6), bar_color=C["purple"], bar_inactive_color=C["chip"],
                        scroll_type=["bars", "content"], effect_cls="ScrollEffect")
        col = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(12),
                        padding=[dp(20), dp(10), dp(20), dp(28)])
        col.bind(minimum_height=col.setter("height"))
        specs = [(0, "Бензин", lambda: self.app.add_dialog("fuel", 0)),
                 (1, "ТО", lambda: self.app.add_dialog("other", 1)),
                 (2, "Ремонт авто", lambda: self.app.add_dialog("other", 2)),
                 (3, "Автотовары", lambda: self.app.add_dialog("other", 3)),
                 (4, "Разное", lambda: self.app.add_dialog("other", 4))]
        self.cat_btns = []
        for idx, name, cb in specs:
            b = PillButton(text=name, dot=hx(PIE[idx]))
            b.bind(on_release=lambda _b, c=cb: c())
            self.cat_btns.append(b)
            col.add_widget(b)
        for text, cb in (("Статистика", lambda: self.app.go("stats")),
                         ("История", lambda: self.app.go("history")),
                         ("Категории", lambda: self.app.go("cats")),
                         ("Диаграмма расходов", lambda: self.app.go("chart")),
                         ("Резервная копия", self.app.backup),
                         ("Восстановить", self.app.restore),
                         ("Выгрузка в Excel", self.app.export_excel)):
            b = PillButton(text=text)
            b.bind(on_release=lambda _b, c=cb: c())
            col.add_widget(b)
        sv.add_widget(col)
        root.add_widget(sv)
        self.add_widget(root)
        self.refresh()

    def refresh(self):
        app = self.app
        today = date.today()
        recs = [r for r in app.data["records"]
                if (lambda d: (d.year, d.month) == (today.year, today.month))(
                    datetime.strptime(r["date"], "%Y-%m-%d").date())]
        total = sum(r["amount"] for r in recs)
        lit = sum(r.get("liters") or 0 for r in recs)
        Animation(value=total, d=0.6, t="out_cubic").start(self.s_total)
        self.s_sub.text = f"{len(recs)} записей"
        self.s_right.text = f"{lit:g} л\nбензина" if lit else f"{len(app.data['records'])}\nвсего записей"
        n = sum(1 for r in app.data["records"] if r.get("demo"))
        self.demo.height = dp(52) if n else 0
        self.demo.opacity = 1 if n else 0
        self.demo.disabled = not n
        self.demo_l.text = f"Демо-записи: {n}"
        for i, b in enumerate(self.cat_btns):
            b.text = app.cat(i)


def table_cells(row, values, size, color, bold=False, min_h=36):
    """Ячейки строки таблицы: длинный текст переносится, высота строки растёт."""
    cells = []

    def fit(*_):
        row.height = max([dp(min_h)] + [c.texture_size[1] + dp(10) for c in cells])

    for i, v in enumerate(values):
        c = Label(text=v, font_size=sp(size), color=color, bold=bold,
                  size_hint_x=COLW[i], halign="center", valign="middle")
        c.bind(width=lambda inst, w: setattr(inst, "text_size", (max(1, w - dp(3)), None)))
        c.bind(texture_size=fit)
        cells.append(c)
        row.add_widget(c)


class RecordRow(ButtonBehavior, BoxLayout):
    def __init__(self, app, rec, **kw):
        super().__init__(size_hint_y=None, height=dp(36), **kw)
        self.app, self.rec = app, rec
        self._ev, self._fired = None, False
        nb = "\u00a0"  # неразрывный пробел: числа не переносятся
        table_cells(self, [dshow(rec["date"]), rec["category"], rec["name"],
                           fqty(rec.get("liters")), fkm(rec.get("km")).replace(" ", nb),
                           fqty(rec.get("qty")), money(rec["amount"]).replace(" ", nb)],
                    11, C["text"])
        with self.canvas.before:
            self._c = Color(rgba=(1, 1, 1, 0.75))
            self._r = Rectangle(pos=self.pos, size=self.size)
            Color(rgba=(0.40, 0.31, 0.64, 0.18))
            self._line = Rectangle(pos=self.pos, size=(self.width, dp(1)))
        self.bind(pos=self._sync, size=self._sync)

    def _sync(self, *_):
        self._r.pos, self._r.size = self.pos, self.size
        self._line.pos, self._line.size = self.pos, (self.width, dp(1))

    def paint(self, selected, zebra):
        self._c.rgba = C["chip"] if selected else ((1, 1, 1, 0.95) if zebra else (1, 1, 1, 0.70))

    def on_press(self):
        self._fired = False
        self._c.rgba = C["chip"]
        if not self.app.history.select_mode:
            self._ev = Clock.schedule_once(self._long, 0.5)

    def _long(self, dt):
        self._ev, self._fired = None, True
        self.app.edit_record(self.rec)

    def on_release(self):
        if self._ev:
            self._ev.cancel()
            self._ev = None
        if self._fired:
            return
        if self.app.history.select_mode:
            self.app.history.toggle(self.rec["id"])
        else:
            DetailDialog(self.app, self.rec).open()


class HistoryScreen(BaseScreen):
    def __init__(self, **kw):
        super().__init__(**kw)
        self.query = ""
        self.fcat = "Все"
        self.sort = "Новые"
        self.select_mode = False
        self.selected = set()

    def build(self):
        self.clear_widgets()
        self.add_widget(Backdrop())
        root = BoxLayout(orientation="vertical")
        self.selbtn = Chip(text="Выбрать", state="normal")
        self.selbtn.bind(on_release=lambda *_: self.set_select(self.selbtn.state == "down"))
        root.add_widget(self.topbar("История", self.selbtn))
        pad = BoxLayout(orientation="vertical", size_hint_y=None, height=dp(104),
                        padding=[dp(14), 0], spacing=dp(6))
        self.search = Field(hint_text="Поиск по названию, категории, дате")
        self.search.bind(text=lambda _i, v: self.set_query(v))
        pad.add_widget(self.search)
        row = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(6))
        sv = ScrollView(size_hint_x=1, do_scroll_y=False, bar_width=0)
        chips = BoxLayout(size_hint_x=None, spacing=dp(6))
        chips.bind(minimum_width=chips.setter("width"))
        for name in ["Все"] + MAIN:
            c = Chip(text=name, group="hf", state="down" if name == self.fcat else "normal")
            c.bind(on_release=lambda _c, n=name: self.set_cat(n))
            chips.add_widget(c)
        sv.add_widget(chips)
        row.add_widget(sv)
        self.spin = Spin(text=self.sort, values=["Новые", "Старые", "Дорогие", "Дешёвые"], width=dp(104))
        self.spin.bind(text=lambda _i, v: self.set_sort(v))
        row.add_widget(self.spin)
        pad.add_widget(row)
        root.add_widget(pad)

        box = BoxLayout(orientation="vertical", padding=[dp(4), dp(6), dp(4), 0])
        head = BoxLayout(size_hint_y=None, height=dp(34))
        with head.canvas.before:
            Color(rgba=C["chip"])
            hr = Rectangle(pos=head.pos, size=head.size)
        head.bind(pos=lambda i, v: setattr(hr, "pos", v), size=lambda i, v: setattr(hr, "size", v))
        table_cells(head, THEAD, 10.5, C["purple"], True, 34)
        box.add_widget(head)
        self.table = ScrollView(do_scroll_x=False, bar_width=dp(3),
                                bar_color=C["purple"], bar_inactive_color=C["chip"])
        self.grid = GridLayout(cols=1, size_hint_y=None)
        self.grid.bind(minimum_height=self.grid.setter("height"))
        self.table.add_widget(self.grid)
        box.add_widget(self.table)
        root.add_widget(box)

        self.foot = BoxLayout(size_hint_y=None, height=dp(52), padding=[dp(16), dp(6)], spacing=dp(8))
        self.foot_l = lbl("", 13, C["gray"])
        self.foot.add_widget(self.foot_l)
        self.delbtn = PillButton(text="Удалить", height=dp(40), font_size=sp(14),
                                 size_hint_x=None, width=dp(150))
        self.delbtn.bg = C["magenta"]
        self.delbtn.bind(on_release=lambda *_: self.bulk_delete())
        self.foot.add_widget(self.delbtn)
        root.add_widget(self.foot)
        self.add_widget(root)
        self.refresh()

    def set_query(self, v):
        self.query = v.strip().lower()
        self.refresh()

    def set_cat(self, n):
        self.fcat = n
        self.refresh()

    def set_sort(self, v):
        self.sort = v
        self.refresh()

    def set_select(self, on):
        self.select_mode = on
        self.selbtn.state = "down" if on else "normal"
        self.selected.clear()
        self.refresh()

    def toggle(self, rid):
        self.selected.symmetric_difference_update({rid})
        self.refresh()

    def bulk_delete(self):
        if not self.selected:
            self.app.notify("Ничего не выбрано")
            return
        ids = list(self.selected)
        Confirm("Удалить записи", f"Удалить выбранные записи: {len(ids)}?",
                lambda: self.app.delete_records(ids)).open()

    def rows(self):
        out = []
        for r in self.app.data["records"]:
            if self.fcat != "Все" and r["category"] != self.fcat:
                continue
            if self.query:
                hay = f"{r['name']} {r['category']} {dshow(r['date'])}".lower()
                if self.query not in hay:
                    continue
            out.append(r)
        rev = self.sort in ("Новые", "Дорогие")
        by_sum = self.sort in ("Дорогие", "Дешёвые")
        key = (lambda r: r["amount"]) if by_sum else (lambda r: r["date"])
        return sorted(out, key=key, reverse=rev)

    def refresh(self):
        if not self.grid:
            return
        self.grid.clear_widgets()
        rows = self.rows()
        for k, r in enumerate(rows):
            row = RecordRow(self.app, r)
            row.paint(r["id"] in self.selected, k % 2 == 0)
            self.grid.add_widget(row)
        if not rows:
            self.grid.add_widget(Label(text="Записей не найдено", font_size=sp(15),
                                       color=C["gray"], size_hint_y=None, height=dp(90)))
        total = sum(r["amount"] for r in rows)
        self.foot_l.text = (f"Выбрано: {len(self.selected)}" if self.select_mode
                            else f"Записей: {len(rows)} · {money(total)} ₽")
        self.delbtn.opacity = 1 if self.select_mode else 0
        self.delbtn.disabled = not self.select_mode
        self.delbtn.width = dp(150) if self.select_mode else 0


class CatsScreen(BaseScreen):
    def __init__(self, **kw):
        super().__init__(**kw)
        self.section = SECTIONS[0]

    def build(self):
        self.clear_widgets()
        self.add_widget(Backdrop())
        root = BoxLayout(orientation="vertical")
        add = Chip(text="+  Название", state="normal")
        add.bind(on_release=lambda *_: NameDialog(self.app, self.section).open())
        root.add_widget(self.topbar("Категории", add))
        root.add_widget(lbl("Названия хранятся по разделам и не смешиваются.", 12, C["gray"],
                            padding=[dp(16), 0]))
        sv = ScrollView(size_hint_y=None, height=dp(52), do_scroll_y=False, bar_width=0)
        chips = BoxLayout(size_hint_x=None, spacing=dp(6), padding=[dp(14), dp(6)])
        chips.bind(minimum_width=chips.setter("width"))
        self.tabs = {}
        for s in SECTIONS:
            c = Chip(text=s, group="cs", state="down" if s == self.section else "normal")
            c.bind(on_release=lambda _c, x=s: self.set_section(x))
            self.tabs[s] = c
            chips.add_widget(c)
        sv.add_widget(chips)
        root.add_widget(sv)
        self.list_sv = ScrollView(bar_width=dp(6), bar_color=C["purple"],
                                  bar_inactive_color=C["chip"], scroll_type=["bars", "content"])
        self.box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(8),
                             padding=[dp(14), dp(8), dp(14), dp(24)])
        self.box.bind(minimum_height=self.box.setter("height"))
        self.list_sv.add_widget(self.box)
        root.add_widget(self.list_sv)
        self.add_widget(root)
        self.refresh()

    def set_section(self, s):
        self.section = s
        for k, c in self.tabs.items():
            c.state = "down" if k == s else "normal"
        self.refresh()

    def refresh(self):
        self.box.clear_widgets()
        names = self.app.data["names_by_cat"].get(self.section, [])
        if not names:
            self.box.add_widget(lbl("Пока пусто. Названия появятся автоматически после добавления записей.",
                                    14, C["gray"]))
        for n in names:
            card = Card(size_hint_y=None, height=dp(58), padding=[dp(16), dp(8)],
                        spacing=dp(6), bg=(1, 1, 1, 0.92))
            card.add_widget(lbl(n, 15, C["text"], True))
            e = MiniBtn(text="Изм.")
            e.bind(on_release=lambda _b, x=n: NameDialog(self.app, self.section, x).open())
            d = MiniBtn(text="Удал.")
            d.bind(on_release=lambda _b, x=n: Confirm(
                "Удалить название", f"Убрать «{x}» из раздела «{self.section}»?\nЗаписи в истории останутся.",
                lambda x=x: self.app.forget_name(self.section, x)).open())
            card.add_widget(e)
            card.add_widget(d)
            self.box.add_widget(card)


class StatsScreen(BaseScreen):
    def __init__(self, **kw):
        super().__init__(**kw)
        t = date.today()
        self.sel = {"mode": "month", "month": t.month, "year": t.year}

    def build(self):
        self.clear_widgets()
        self.add_widget(Backdrop())
        root = BoxLayout(orientation="vertical")
        self.pbtn = Chip(text=plabel(self.sel), state="normal")
        self.pbtn.bind(on_release=lambda *_: PeriodDialog(self.app, self.sel, self.set_period).open())
        root.add_widget(self.topbar("Статистика", self.pbtn))
        sv = ScrollView(bar_width=dp(6), bar_color=C["purple"], bar_inactive_color=C["chip"],
                        scroll_type=["bars", "content"])
        self.box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(10),
                             padding=[dp(16), dp(8), dp(16), dp(26)])
        self.box.bind(minimum_height=self.box.setter("height"))
        sv.add_widget(self.box)
        root.add_widget(sv)
        self.add_widget(root)
        self.refresh()

    def set_period(self, sel):
        self.sel = sel
        self.pbtn.text = plabel(sel)
        self.refresh()

    def refresh(self):
        self.box.clear_widgets()
        recs = self.app.filtered(self.sel)
        total = sum(r["amount"] for r in recs)
        head = Card(orientation="vertical", padding=[dp(18), dp(14)], spacing=dp(2),
                    size_hint_y=None, height=dp(112), bg=C["deep"])
        head.add_widget(lbl(f"Период: {plabel(self.sel)}", 12, hx("#CDBBF2")))
        cl = CountLabel(font_size=sp(30), bold=True, color=(1, 1, 1, 1),
                        size_hint_y=None, height=dp(42), halign="left")
        cl.bind(size=lambda i, s: setattr(i, "text_size", s))
        head.add_widget(cl)
        head.add_widget(lbl(f"Записей: {len(recs)}", 13, hx("#CDBBF2")))
        self.box.add_widget(head)
        Animation(value=total, d=0.7, t="out_cubic").start(cl)
        for i, c in enumerate(self.app.data["categories"]):
            sub = [r for r in recs if r["category"] == c]
            s = sum(r["amount"] for r in sub)
            card = Card(orientation="vertical", padding=[dp(16), dp(12)], spacing=dp(6),
                        size_hint_y=None, bg=(1, 1, 1, 0.94))
            card.bind(minimum_height=card.setter("height"))
            row = BoxLayout(size_hint_y=None, height=dp(28), spacing=dp(8))
            dot = Widget(size_hint=(None, None), size=(dp(12), dp(12)))
            with dot.canvas:
                Color(rgba=hx(PIE[i % len(PIE)]))
                e = Ellipse(pos=dot.pos, size=dot.size)
            dot.bind(pos=lambda inst, v, ee=e: setattr(ee, "pos", v))
            row.add_widget(dot)
            row.add_widget(lbl(c, 15, C["text"], True))
            row.add_widget(lbl(money(s) + " ₽", 15, C["deep"], True, halign="right"))
            card.add_widget(row)
            bar = Widget(size_hint_y=None, height=dp(8))
            frac = (s / total) if total else 0
            with bar.canvas:
                Color(rgba=C["chip"])
                r1 = RoundedRectangle(pos=bar.pos, size=bar.size, radius=[dp(4)])
                Color(rgba=hx(PIE[i % len(PIE)]))
                r2 = RoundedRectangle(pos=bar.pos, size=(bar.width * frac, bar.height), radius=[dp(4)])
            def upd(inst, _v, a=r1, b=r2, f=frac):
                a.pos, a.size = inst.pos, inst.size
                b.pos, b.size = inst.pos, (inst.width * f, inst.height)
            bar.bind(pos=upd, size=upd)
            card.add_widget(bar)
            card.add_widget(lbl(f"{len(sub)} записей · {frac*100:.1f}%", 12, C["gray"]))
            if i == 0 and sub:
                lit = sum(r.get("liters") or 0 for r in sub)
                if lit:
                    card.add_widget(lbl(f"Топливо: {lit:g} л · средняя цена {s/lit:.2f} ₽/л", 13, C["purple"], True))
            if i == 3 and sub:
                q = sum(r.get("qty") or 0 for r in sub)
                if q:
                    card.add_widget(lbl(f"Куплено: {q:g} шт.", 13, C["purple"], True))
            self.box.add_widget(card)


class Donut(Widget):
    sweep = NumericProperty(0)
    data = ListProperty([])
    total = NumericProperty(0)

    def __init__(self, **kw):
        super().__init__(**kw)
        self.bind(pos=self.redraw, size=self.redraw, sweep=self.redraw, data=self.redraw)

    def redraw(self, *_):
        self.canvas.clear()
        w, h = self.width, self.height
        if w < 10 or h < 10:
            return
        cx, cy = self.center_x, self.center_y
        r = min(w, h) / 2 - dp(16)
        if r <= 0:
            return
        with self.canvas:
            Color(rgba=(1, 1, 1, 0.55))
            Ellipse(pos=(cx - r - dp(6), cy - r - dp(6)), size=(2 * r + dp(12), 2 * r + dp(12)))
            data = self.data if self.total > 0 else []
            if not data:
                Color(rgba=C["chip"])
                Ellipse(pos=(cx - r, cy - r), size=(2 * r, 2 * r))
            start = 0.0
            bounds = []
            for i, (name, val) in enumerate(data):
                ext = 360.0 * val / self.total * self.sweep
                Color(rgba=hx(PIE[i % len(PIE)]))
                Ellipse(pos=(cx - r, cy - r), size=(2 * r, 2 * r),
                        angle_start=start, angle_end=start + ext)
                bounds.append(start)
                start += ext
            Color(rgba=(1, 1, 1, 1))
            for a in bounds:
                import math
                rad = math.radians(90 - a)
                Line(points=[cx + math.cos(rad) * r * 0.56, cy + math.sin(rad) * r * 0.56,
                             cx + math.cos(rad) * r, cy + math.sin(rad) * r], width=dp(1.4))
            Color(rgba=(1, 1, 1, 1))
            Ellipse(pos=(cx - r * 0.56, cy - r * 0.56), size=(r * 1.12, r * 1.12))
            if self.sweep > 0.98:
                import math
                start = 0.0
                for i, (name, val) in enumerate(data):
                    ext = 360.0 * val / self.total
                    if ext >= 22:
                        mid = math.radians(90 - (start + ext / 2))
                        t = CoreLabel(text=f"{val/self.total*100:.1f}%", font_size=sp(13),
                                      bold=True, color=(1, 1, 1, 1))
                        t.refresh()
                        tex = t.texture
                        Rectangle(texture=tex, size=tex.size,
                                  pos=(cx + math.cos(mid) * r * 0.79 - tex.width / 2,
                                       cy + math.sin(mid) * r * 0.79 - tex.height / 2))
                    start += ext
            t = CoreLabel(text=money(self.total), font_size=sp(21), bold=True, color=C["deep"])
            t.refresh()
            Rectangle(texture=t.texture, size=t.texture.size,
                      pos=(cx - t.texture.width / 2, cy - t.texture.height / 2 + dp(4)))
            t2 = CoreLabel(text="руб.", font_size=sp(12), color=C["gray"])
            t2.refresh()
            Rectangle(texture=t2.texture, size=t2.texture.size,
                      pos=(cx - t2.texture.width / 2, cy - t2.texture.height / 2 - dp(16)))


class ChartScreen(BaseScreen):
    def __init__(self, **kw):
        super().__init__(**kw)
        t = date.today()
        self.sel = {"mode": "month", "month": t.month, "year": t.year}

    def build(self):
        self.clear_widgets()
        self.add_widget(Backdrop())
        root = BoxLayout(orientation="vertical")
        self.pbtn = Chip(text=plabel(self.sel), state="normal")
        self.pbtn.bind(on_release=lambda *_: PeriodDialog(self.app, self.sel, self.set_period).open())
        root.add_widget(self.topbar("Диаграмма", self.pbtn))
        self.donut = Donut(size_hint_y=None, height=dp(300))
        root.add_widget(self.donut)
        self.info = lbl("", 13, C["gray"], halign="center", padding=[dp(16), 0])
        root.add_widget(self.info)
        sv = ScrollView(bar_width=dp(6), bar_color=C["purple"], bar_inactive_color=C["chip"],
                        scroll_type=["bars", "content"])
        self.box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(6),
                             padding=[dp(16), dp(8), dp(16), dp(24)])
        self.box.bind(minimum_height=self.box.setter("height"))
        sv.add_widget(self.box)
        root.add_widget(sv)
        self.add_widget(root)
        self.refresh()

    def set_period(self, sel):
        self.sel = sel
        self.pbtn.text = plabel(sel)
        self.refresh()

    def refresh(self):
        recs = self.app.filtered(self.sel)
        totals = {}
        for r in recs:
            totals[r["category"]] = totals.get(r["category"], 0) + r["amount"]
        items = sorted(((k, v) for k, v in totals.items() if v > 0),
                       key=lambda kv: kv[1], reverse=True)
        total = sum(v for _, v in items)
        self.donut.total, self.donut.data = total, items
        self.donut.sweep = 0
        Animation(sweep=1, d=0.85, t="out_cubic").start(self.donut)
        self.box.clear_widgets()
        if not recs:
            self.info.text = "Нет записей за выбранный период"
        elif not items:
            self.info.text = "Сумма расходов за период: 0 ₽"
        else:
            self.info.text = f"{plabel(self.sel)} · {len(recs)} записей"
        for i, (name, val) in enumerate(items):
            row = Card(size_hint_y=None, height=dp(50), padding=[dp(14), dp(8)],
                       spacing=dp(10), bg=(1, 1, 1, 0.92))
            sw = Widget(size_hint=(None, None), size=(dp(16), dp(16)))
            with sw.canvas:
                Color(rgba=hx(PIE[i % len(PIE)]))
                rr = RoundedRectangle(pos=sw.pos, size=sw.size, radius=[dp(5)])
            sw.bind(pos=lambda inst, v, a=rr: setattr(a, "pos", v))
            row.add_widget(sw)
            row.add_widget(lbl(name, 15, C["text"], True))
            row.add_widget(lbl(f"{money(val)} ₽\n{val/total*100:.1f}%", 13, C["deep"], True,
                               halign="right", size_hint_x=None, width=dp(120)))
            self.box.add_widget(row)


# ---------------------------------------------------------------- приложение
class GrantaApp(App):
    title = "Гранта"

    def build(self):
        self.C = C
        Window.clearcolor = C["bg"]
        try:
            Window.softinput_mode = "below_target"
        except Exception:
            pass
        if not IS_ANDROID:
            Window.size = (dp(420), dp(820))
        Builder.load_string(KV)
        self.storage = Storage(self)
        self.data = self.load()
        self._snack = None
        self.sm = ScreenManager(transition=SlideTransition(duration=0.22))
        self.home = HomeScreen(name="home", app=self)
        self.history = HistoryScreen(name="history", app=self)
        self.cats = CatsScreen(name="cats", app=self)
        self.stats = StatsScreen(name="stats", app=self)
        self.chart = ChartScreen(name="chart", app=self)
        for s in (self.home, self.history, self.cats, self.stats, self.chart):
            self.sm.add_widget(s)
        self.home.build()
        self.history.build()
        self.cats.build()
        self.stats.build()
        self.chart.build()
        Window.bind(on_keyboard=self._keys)
        if IS_ANDROID:
            try:
                from jnius import autoclass
                if autoclass("android.os.Build$VERSION").SDK_INT < 29:
                    from android.permissions import request_permissions, Permission
                    request_permissions([Permission.WRITE_EXTERNAL_STORAGE,
                                         Permission.READ_EXTERNAL_STORAGE])
            except Exception:
                pass
        return self.sm

    def _keys(self, window, key, *args):
        if key == 27:
            if self._snack:
                self._snack.close()
                self._snack = None
                return True
            if self.sm.current != "home":
                self.go("home", "right")
                return True
        return False

    # --- данные ---
    def cat(self, i):
        return self.data["categories"][i]

    def suggestions(self, idx):
        if idx not in (1, 2, 3, 4):
            return []
        return list(self.data["names_by_cat"].get(self.cat(idx), []))

    def remember_name(self, idx, name):
        if idx not in (1, 2, 3, 4) or not name:
            return
        lst = self.data["names_by_cat"].setdefault(self.cat(idx), [])
        if name not in lst:
            lst.append(name)

    def forget_name(self, section, name):
        self.data["names_by_cat"][section] = [x for x in
                                              self.data["names_by_cat"].get(section, []) if x != name]
        self.save()
        self.refresh_all()
        self.notify("Название удалено")

    def load(self):
        p = os.path.join(self.storage.internal, "data.json")
        if os.path.exists(p):
            try:
                with open(p, encoding="utf-8") as f:
                    return normalize(json.load(f))
            except Exception:
                pass
        d = normalize({"records": []})
        self.seed(d)
        return d

    def seed(self, d):
        t = date.today()
        def iso(mback, day):
            y, m = t.year, t.month - mback
            while m < 1:
                m += 12
                y -= 1
            return date(y, m, min(day, calendar.monthrange(y, m)[1])).isoformat()
        demo = [
            ("fuel", 0, 42, None, None, 2394, 0, 4),
            ("fuel", 0, 38, None, None, 2128, 0, 18),
            ("other", 1, None, 128500, None, 4200, 0, 9, "Замена масла и фильтра"),
            ("other", 2, None, 127200, None, 3600, 0, 12, "Передние колодки"),
            ("other", 3, None, None, 2, 1450, 0, 15, "Щётки стеклоочистителя"),
            ("other", 4, None, None, None, 500, 0, 20, "Мойка кузова"),
            ("fuel", 0, 45, None, None, 2520, 1, 6),
            ("other", 1, None, 121000, None, 2800, 1, 11, "Воздушный фильтр"),
            ("other", 3, None, None, 4, 1960, 1, 14, "Незамерзайка"),
            ("other", 2, None, 119800, None, 5400, 1, 22, "Замена стойки"),
            ("fuel", 0, 40, None, None, 2200, 2, 8),
            ("other", 4, None, None, None, 1200, 2, 17, "Парковка в центре"),
            ("other", 3, None, None, 1, 3300, 2, 21, "Коврики в салон"),
            ("other", 1, None, 112000, None, 0, 3, 5, "Проверка по гарантии"),
        ]
        for row in demo:
            kind, ci, lit, km, qty, amt, mb, day = row[:8]
            name = row[8] if len(row) > 8 else MAIN[ci]
            cat = MAIN[ci]
            d["records"].append({"id": uuid.uuid4().hex, "type": kind, "category": cat,
                                 "name": name, "liters": lit, "km": km, "qty": qty,
                                 "amount": amt, "date": iso(mb, day), "demo": True})
            if kind != "fuel":
                lst = d["names_by_cat"].setdefault(cat, [])
                if name not in lst:
                    lst.append(name)

    def save(self):
        p = os.path.join(self.storage.internal, "data.json")
        with open(p, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def filtered(self, sel):
        out = []
        for r in self.data["records"]:
            d = datetime.strptime(r["date"], "%Y-%m-%d").date()
            if sel["mode"] == "month" and (d.year, d.month) != (sel["year"], sel["month"]):
                continue
            if sel["mode"] == "year" and d.year != sel["year"]:
                continue
            out.append(r)
        return out

    # --- действия ---
    def go(self, name, direction="left"):
        self.sm.transition = SlideTransition(direction=direction, duration=0.22)
        self.sm.current = name
        if name == "history":
            self.history.refresh()
        elif name == "cats":
            self.cats.refresh()
        elif name == "stats":
            self.stats.refresh()
        elif name == "chart":
            self.chart.refresh()

    def refresh_all(self):
        self.home.refresh()
        self.history.refresh()
        self.cats.refresh()
        self.stats.refresh()
        self.chart.refresh()

    def add_dialog(self, kind, idx):
        RecordDialog(self, kind, idx).open()

    def edit_record(self, rec):
        idx = self.data["categories"].index(rec["category"]) if rec["category"] in self.data["categories"] else 4
        RecordDialog(self, rec["type"], idx, rec).open()

    def delete_records(self, ids):
        removed = [r for r in self.data["records"] if r["id"] in ids]
        if not removed:
            return
        self.data["records"] = [r for r in self.data["records"] if r["id"] not in ids]
        self.history.selected.clear()
        self.save()
        self.refresh_all()

        def undo():
            self.data["records"].extend(removed)
            self.save()
            self.refresh_all()
            self.notify("Восстановлено")
        self.notify(f"Удалено записей: {len(removed)}", "Отменить", undo)

    def clear_demo(self):
        def do():
            self.data["records"] = [r for r in self.data["records"] if not r.get("demo")]
            self.save()
            self.refresh_all()
            self.notify("Демо-записи удалены")
        Confirm("Очистить демо", "Удалить демонстрационные записи? Ваши собственные записи останутся.", do).open()

    def notify(self, text, action=None, cb=None):
        if self._snack:
            self._snack.close()
        s = Snack(text, action, cb)
        Window.add_widget(s)
        self._snack = s

        def kill(dt):
            if self._snack is s:
                s.close()
                self._snack = None
        Clock.schedule_once(kill, 6 if action else 3)

    def backup(self):
        name = f"granta_backup_{datetime.now():%Y%m%d_%H%M}.json"
        data = json.dumps(self.data, ensure_ascii=False, indent=2).encode("utf-8")
        try:
            where = self.storage.save_public(name, data, "application/json")
            Confirm("Копия сохранена", f"{name}\n\n{where}", lambda: None, "OK").open()
        except Exception as e:
            self.notify(f"Не удалось сохранить: {e}")

    def restore(self):
        def pick(item):
            try:
                d = json.loads(item["read"]().decode("utf-8-sig"))
                check_backup(d)
            except Exception:
                self.notify("Неверный файл копии")
                return

            def do():
                self.data = normalize(d)
                self.save()
                self.refresh_all()
                self.notify("Данные восстановлены")
            Confirm("Восстановить", f"Заменить текущие данные файлом\n{item['name']}?", do).open()
        FilesDialog(self, pick).open()

    def browse_backup(self, on_pick):
        def fail(e):
            self.notify(f"Не удалось открыть файл: {e}")
        try:
            self.storage.pick_file(on_pick, fail)
        except Exception as e:
            fail(e)

    def export_excel(self):
        rows = []
        for r in sorted(self.data["records"], key=lambda x: x["date"]):
            rows.append([dshow(r["date"]), r["category"], r["name"],
                         r.get("liters") if r.get("liters") is not None else "",
                         r.get("km") if r.get("km") is not None else "",
                         r.get("qty") if r.get("qty") is not None else "",
                         r["amount"]])
        try:
            data = write_xlsx(HEAD, rows)
            name = f"granta_{date.today():%Y%m%d}.xlsx"
            where = self.storage.save_public(
                name, data,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            Confirm("Excel готов", f"{name}\nКолонок: {len(HEAD)} · строк: {len(rows)}\n\n{where}",
                    lambda: None, "OK").open()
        except Exception as e:
            self.notify(f"Ошибка выгрузки: {e}")

    def on_pause(self):
        self.save()
        return True

    def on_stop(self):
        self.save()

if __name__ == "__main__":
    GrantaApp().run()
