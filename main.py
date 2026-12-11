# ScrapCalc Pro v2 - Professional Scrap Billing & Analytics Suite
# Inspired by EduPulse Pro (Dark Slate Card UI + Splash Screen + Admin PIN Security)
#
# Key Features:
# 1. Animated Custom 'SC' Pulse Splash Screen with Smooth Fade Transition.
# 2. Dark Slate Card UI with Live Today's Sales Header Badge & Status Indicator.
# 3. Searchable Material Picker + 1-Tap Favorite Chips + Custom Rate Override.
# 4. Digital Scale Display with Optional Tare Weight Deduction & Live Price Preview.
# 5. Scrollable Bill Card with Total Weight, Item Delete, Undo, Customer Tag & Round-Off.
# 6. Multi-Tab Billing (Daily Auto-Tabs + Custom Customer Tabs + Manage/Switch/Clear/Delete).
# 7. Password-Protected Admin Panel (Default PIN: 7999) for Rate Management,
#    Add/Delete Materials, Reset Defaults, Shop Branding, and PIN Lock Toggle.
# 8. Zero-Dependency Built-in PDF Receipt & Daily Report Generator + TXT & CSV (Excel) Exports.
# 9. Automatic Persistent JSON Storage (scrapcalc_v2_data.json).

from kivy.app import App
from kivy.animation import Animation
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.floatlayout import FloatLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.scrollview import ScrollView
from kivy.uix.popup import Popup
from kivy.uix.spinner import Spinner
from kivy.uix.screenmanager import ScreenManager, Screen, FadeTransition
from kivy.clock import Clock
from kivy.lang import Builder
from kivy.metrics import dp, sp
from kivy.properties import StringProperty, ListProperty, NumericProperty
from datetime import datetime
import csv
import json
import os
import re

# ---------- Config / Defaults ----------
DATA_FILE = "scrapcalc_v2_data.json"
DEFAULT_PIN = "7999"

DEFAULT_SETTINGS = {
    "shop_name": "ScrapCalc Pro",
    "shop_subtitle": "Scrap & Recycling Traders",
    "shop_phone": "",
    "admin_pin": DEFAULT_PIN,
    "pin_lock_rates": True,
    "favorites": ["Iron MS", "Copper", "Plastic", "Paper I", "Books", "Attai"]
}

DEFAULT_MATERIALS = {
    "Iron MS": 25.0, "Thagaram": 15.0, "VMS": 24.0, "Copper": 650.0,
    "Pithalai": 450.0, "MA": 130.0, "AC": 150.0, "SS": 40.0,
    "Plastic": 12.0, "Plastic II": 7.0, "Black Plastic": 3.0, "PVC": 16.0,
    "Paper II": 6.0, "Paper I": 20.0, "Books": 14.0, "Note": 16.0,
    "Notebooks": 12.0, "BP": 4.0, "Attai": 10.0, "Kon": 8.0,
    "Jakkaadu": 8.0, "PET Bottle": 18.0, "Ice Bottle": 0.5, "Beer Bottle": 1.5,
    "Battery": 80.0, "J-Cover": 15.0, "LD-Cover": 15.0, "Wood": 10.0,
    "Tire": 5.0, "Tube": 20.0, "E-waste": 40.0, "Cell Phone": 25.0,
    "S-TV": 50.0, "B-TV": 100.0, "LCD": 10.0, "Mixie": 80.0,
    "Table Fan": 80.0, "Grinder I": 600.0, "Grinder II": 230.0
}


# ---------- ZERO-DEPENDENCY PURE-PYTHON PDF GENERATOR ----------
class SimplePDFWriter:
    """
    Lightweight, zero-dependency PDF 1.4 receipt/report writer using Courier monospace.
    Works reliably on Desktop and Android without needing ReportLab or FPDF.
    """
    PAGE_W = 595
    PAGE_H = 842
    MARGIN_X = 42
    MARGIN_TOP = 50
    MARGIN_BOTTOM = 48
    LINE_H = 15

    @staticmethod
    def _sanitize(text):
        # Replace Rupee & multiplication symbols for clean Type1 Courier rendering
        text = str(text)
        text = text.replace("₹", "Rs.").replace("×", "x").replace("●", "*").replace("—", "-")
        # Keep printable ASCII only
        cleaned = "".join(ch if 32 <= ord(ch) <= 126 else " " for ch in text)
        # Escape PDF string special chars
        cleaned = cleaned.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        return cleaned

    @classmethod
    def write_lines(cls, filepath, title, lines):
        max_lines_per_page = int((cls.PAGE_H - cls.MARGIN_TOP - cls.MARGIN_BOTTOM) // cls.LINE_H)
        pages_lines = [
            lines[i:i + max_lines_per_page]
            for i in range(0, max(1, len(lines)), max_lines_per_page)
        ]

        # Build PDF objects
        # 1: Catalog, 2: Pages, 3: Font Courier, 4: Font Courier-Bold
        objects = []

        def add_obj(body_bytes):
            objects.append(body_bytes)
            return len(objects)

        # Reserve slots 1..4
        add_obj(b"")  # 1 Catalog
        add_obj(b"")  # 2 Pages
        add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>")       # 3
        add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold >>")  # 4

        page_ids = []
        total_pages = len(pages_lines)

        for p_idx, page_chunk in enumerate(pages_lines, start=1):
            stream_cmds = []
            y = cls.PAGE_H - cls.MARGIN_TOP

            for idx, raw_line in enumerate(page_chunk):
                is_bold = False
                font_size = 10
                line_text = raw_line

                if raw_line.startswith("##"):
                    is_bold = True
                    font_size = 14
                    line_text = raw_line[2:].strip()
                elif raw_line.startswith("**"):
                    is_bold = True
                    font_size = 10
                    line_text = raw_line[2:].strip()

                safe_txt = cls._sanitize(line_text)
                font_ref = "/F2" if is_bold else "/F1"
                stream_cmds.append(
                    f"BT {font_ref} {font_size} Tf {cls.MARGIN_X} {y} Td ({safe_txt}) Tj ET"
                )
                y -= (cls.LINE_H + (4 if font_size > 10 else 0))

            # Footer page number
            footer = cls._sanitize(f"{title}   |   Page {p_idx} of {total_pages}")
            stream_cmds.append(
                f"BT /F1 8 Tf {cls.MARGIN_X} 26 Td ({footer}) Tj ET"
            )

            stream_data = "\n".join(stream_cmds).encode("latin-1")
            content_obj = (
                f"<< /Length {len(stream_data)} >>\nstream\n".encode("latin-1")
                + stream_data
                + b"\nendstream"
            )
            content_id = add_obj(content_obj)

            page_obj = (
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {cls.PAGE_W} {cls.PAGE_H}] "
                f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> "
                f"/Contents {content_id} 0 R >>"
            ).encode("latin-1")
            page_id = add_obj(page_obj)
            page_ids.append(page_id)

        kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
        objects[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
        objects[1] = f"<< /Type /Pages /Kids [{kids_str}] /Count {len(page_ids)} >>".encode("latin-1")

        # Assemble final PDF with accurate xref byte offsets
        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for obj_num, body in enumerate(objects, start=1):
            offsets.append(len(out))
            out.extend(f"{obj_num} 0 obj\n".encode("latin-1"))
            out.extend(body)
            out.extend(b"\nendobj\n")

        xref_pos = len(out)
        out.extend(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
        out.extend(b"0000000000 65535 f \n")
        for off in offsets[1:]:
            out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))

        out.extend(
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
            f"startxref\n{xref_pos}\n%%EOF\n".encode("latin-1")
        )

        with open(filepath, "wb") as f:
            f.write(out)


# ---------- KV STYLES & LAYOUT ----------
KV = """
#:import hex kivy.utils.get_color_from_hex

# --- 1. SPLASH SCREEN UI ---
<SplashScreen>:
    canvas.before:
        Color:
            rgba: hex('#0F172A')
        Rectangle:
            pos: self.pos
            size: self.size

    BoxLayout:
        id: splash_box
        orientation: 'vertical'
        size_hint: None, None
        size: dp(260), dp(260)
        pos_hint: {'center_x': 0.5, 'center_y': 0.54}
        spacing: dp(16)
        opacity: 0

        # Custom SC Logo Circle
        FloatLayout:
            size_hint: None, None
            size: dp(110), dp(110)
            pos_hint: {'center_x': 0.5}
            canvas:
                Color:
                    rgba: hex('#3B82F6')
                Line:
                    circle: (self.center_x, self.center_y, dp(52))
                    width: 3.2
                Color:
                    rgba: hex('#22C55E')
                Line:
                    circle: (self.center_x, self.center_y, dp(44))
                    width: 1.6
            Label:
                text: "SC"
                font_size: sp(32)
                bold: True
                color: 1, 1, 1, 1
                pos_hint: {'center_x': 0.5, 'center_y': 0.5}

        Label:
            text: "ScrapCalc Pro"
            font_size: sp(30)
            bold: True
            color: 1, 1, 1, 1
            size_hint_y: None
            height: dp(38)

        Label:
            id: splash_sub
            text: "Loading Rates & Bills..."
            font_size: sp(13)
            color: hex('#94A3B8')
            size_hint_y: None
            height: dp(20)

        # Animated Progress Track
        Widget:
            id: prog_track
            size_hint: None, None
            size: dp(180), dp(5)
            pos_hint: {'center_x': 0.5}
            canvas:
                Color:
                    rgba: hex('#1E293B')
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [3]
                Color:
                    rgba: hex('#3B82F6')
                RoundedRectangle:
                    pos: self.pos
                    size: (self.width * root.progress_val, self.height)
                    radius: [3]

# --- 2. MAIN APP UI ---
<ScrapCalcRoot>:
    canvas.before:
        Color:
            rgba: hex('#0F172A')
        Rectangle:
            pos: self.pos
            size: self.size

<HeaderBar@BoxLayout>:
    size_hint_y: None
    height: dp(60)
    padding: [dp(15), dp(6)]
    spacing: dp(8)
    canvas.before:
        Color:
            rgba: hex('#111C33')
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: hex('#1E293B')
        Rectangle:
            pos: (self.x, self.y)
            size: (self.width, dp(1.5))

<Card@BoxLayout>:
    orientation: 'vertical'
    padding: dp(14)
    spacing: dp(10)
    canvas.before:
        Color:
            rgba: hex('#1E293B')
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [10]

<DisplayBox@BoxLayout>:
    padding: [dp(14), dp(8)]
    canvas.before:
        Color:
            rgba: hex('#0F172A')
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [8]
        Color:
            rgba: hex('#334155')
        Line:
            rounded_rectangle: (self.x, self.y, self.width, self.height, 8)
            width: 1.2

<PillBadge@Label>:
    size_hint: None, None
    height: dp(28)
    font_size: sp(12)
    bold: True
    color: hex('#E2E8F0')
    padding: [dp(10), dp(4)]
    canvas.before:
        Color:
            rgba: hex('#1E3A5F')
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [14]

<NiceButton@Button>:
    background_normal: ''
    background_color: 0, 0, 0, 0
    bg_color: hex('#3B82F6')
    color: 1, 1, 1, 1
    font_size: sp(14)
    bold: True
    canvas.before:
        Color:
            rgba: self.bg_color if self.state == 'normal' else [x * 0.72 for x in self.bg_color[:3]] + [1]
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [6]

<NumpadButton@NiceButton>:
    bg_color: hex('#334155')
    font_size: sp(22)

<ChipButton@NiceButton>:
    bg_color: hex('#283548')
    font_size: sp(12)

<NiceSpinner@Spinner>:
    background_normal: ''
    background_color: hex('#334155')
    color: 1, 1, 1, 1
    font_size: sp(14)
    bold: True

<NiceInput@TextInput>:
    background_normal: ''
    background_active: ''
    background_color: hex('#334155')
    foreground_color: 1, 1, 1, 1
    hint_text_color: hex('#94A3B8')
    padding: [dp(10), dp(10)]
    cursor_color: hex('#3B82F6')
    font_size: sp(14)
    multiline: False
    write_tab: False
    canvas.after:
        Color:
            rgba: hex('#3B82F6') if self.focus else [0, 0, 0, 0]
        Line:
            rounded_rectangle: (self.x, self.y, self.width, self.height, 6)
            width: 1.2

<SectionLabel@Label>:
    color: hex('#94A3B8')
    font_size: sp(12)
    bold: True
    text_size: self.size
    halign: 'left'
    valign: 'bottom'
    size_hint_y: None
    height: dp(22)

<PopupContent@BoxLayout>:
    orientation: 'vertical'
    padding: dp(15)
    spacing: dp(10)
    canvas.before:
        Color:
            rgba: hex('#1E293B')
        Rectangle:
            pos: self.pos
            size: self.size
"""


# --- HELPER CLASSES ---
class HeaderBar(BoxLayout):
    pass


class Card(BoxLayout):
    pass


class DisplayBox(BoxLayout):
    pass


class PillBadge(Label):
    pass


class NiceButton(Button):
    bg_color = ListProperty([0.23, 0.51, 0.96, 1])


class NumpadButton(NiceButton):
    bg_color = ListProperty([0.20, 0.25, 0.33, 1])


class ChipButton(NiceButton):
    bg_color = ListProperty([0.16, 0.21, 0.28, 1])


class NiceSpinner(Spinner):
    pass


class NiceInput(TextInput):
    pass


class PopupContent(BoxLayout):
    pass


class SectionLabel(Label):
    pass


def make_popup(title, content, size_hint=(0.92, 0.7)):
    return Popup(
        title=title,
        content=content,
        size_hint=size_hint,
        title_color=(0.95, 0.97, 1, 1),
        separator_color=(0.23, 0.51, 0.96, 1),
        background_color=(0.06, 0.09, 0.16, 0.96)
    )


def safe_filename(text):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(text).strip()) or "Bill"


# --- SPLASH SCREEN LOGIC ---
class SplashScreen(Screen):
    progress_val = NumericProperty(0.0)

    def on_enter(self):
        self.progress_val = 0.0
        box = self.ids.splash_box
        box.opacity = 0
        Animation(opacity=1, duration=0.55, t='out_quad').start(box)
        anim = Animation(progress_val=1.0, duration=1.8, t='in_out_cubic')
        anim.bind(on_complete=self._on_ready)
        anim.start(self)

    def _on_ready(self, *args):
        self.ids.splash_sub.text = "System Ready"
        Clock.schedule_once(self.switch_to_main, 0.35)

    def switch_to_main(self, dt):
        if self.manager:
            self.manager.current = 'dashboard'


# --- MAIN APP LOGIC ---
class ScrapCalcRoot(BoxLayout):
    current_tab = StringProperty("")

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.orientation = "vertical"

        # Persistent State
        self.settings = DEFAULT_SETTINGS.copy()
        self.materials = DEFAULT_MATERIALS.copy()
        self.bills = {}          # tab_name -> list of entry dicts
        self.tab_dates = {}      # tab_name -> YYYY-MM-DD
        self.tab_meta = {}       # tab_name -> {"customer": "", "adjustment": 0.0}
        self.material_usage = {} # material -> usage count (for smart favorites)

        # Transient Calculator State
        self.weight_str = ""
        self.tare_weight = 0.0
        self.custom_rate = None
        self.last_removed = None
        self.title_tap_count = 0
        self.day_date = datetime.now().strftime("%Y-%m-%d")

        self._load_data()
        self._ensure_today_tab()

        # ================= HEADER =================
        header = HeaderBar()
        self.title_btn = Button(
            text=self.settings.get("shop_name", "ScrapCalc Pro"),
            font_size=sp(19),
            bold=True,
            color=(1, 1, 1, 1),
            halign='left',
            valign='middle',
            background_normal='',
            background_color=(0, 0, 0, 0)
        )
        self.title_btn.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        self.title_btn.bind(on_press=self._on_title_tap)

        self.today_pill = PillBadge(text="Today: ₹0", width=dp(122))
        self.today_pill.pos_hint = {'center_y': 0.5}

        self.admin_btn = NiceButton(
            text="Admin",
            size_hint=(None, None),
            size=(dp(64), dp(34)),
            pos_hint={'center_y': 0.5},
            bg_color=(0.25, 0.32, 0.44, 1),
            font_size=sp(12)
        )
        self.admin_btn.bind(on_press=lambda *_: self.request_admin_access(self.popup_admin_hub))

        self.status_dot = Label(
            text="●",
            color=(0.2, 0.85, 0.45, 1),
            font_size=sp(22),
            size_hint_x=None,
            width=dp(24)
        )

        header.add_widget(self.title_btn)
        header.add_widget(self.today_pill)
        header.add_widget(self.admin_btn)
        header.add_widget(self.status_dot)
        self.add_widget(header)

        # ================= SCROLLABLE DASHBOARD =================
        self.main_scroll = ScrollView()
        self.content = BoxLayout(
            orientation="vertical",
            size_hint_y=None,
            spacing=dp(12),
            padding=[dp(14), dp(8), dp(14), dp(18)]
        )
        self.content.bind(minimum_height=self.content.setter("height"))
        self.main_scroll.add_widget(self.content)
        self.add_widget(self.main_scroll)

        # --- 1. ACTIVE BILL / CUSTOMER TAB ---
        self.content.add_widget(SectionLabel(text="ACTIVE BILL & CUSTOMER"))
        card_tab = Card(size_hint_y=None, height=dp(116))
        row_tab = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        self.tab_spinner = NiceSpinner(
            text=self.current_tab,
            values=list(self.bills.keys()),
            size_hint_x=0.54
        )
        self.tab_spinner.bind(text=self.switch_tab)
        new_tab_btn = NiceButton(text="+ New", size_hint_x=0.23, bg_color=(0.13, 0.65, 0.42, 1))
        new_tab_btn.bind(on_press=self.new_tab)
        manage_tab_btn = NiceButton(text="Manage", size_hint_x=0.23, bg_color=(0.35, 0.40, 0.48, 1))
        manage_tab_btn.bind(on_press=self.popup_manage_tabs)
        row_tab.add_widget(self.tab_spinner)
        row_tab.add_widget(new_tab_btn)
        row_tab.add_widget(manage_tab_btn)

        # Customer name tag row
        row_cust = BoxLayout(size_hint_y=None, height=dp(38), spacing=dp(8))
        self.customer_in = NiceInput(
            hint_text="Customer name / note (optional)",
            text=self._get_tab_meta(self.current_tab)["customer"],
            size_hint_x=0.74
        )
        self.customer_in.bind(text=self._on_customer_change)
        round_btn = NiceButton(text="Round ₹", size_hint_x=0.26, bg_color=(0.30, 0.38, 0.52, 1), font_size=sp(12))
        round_btn.bind(on_press=self.popup_adjustment)
        row_cust.add_widget(self.customer_in)
        row_cust.add_widget(round_btn)

        card_tab.add_widget(row_tab)
        card_tab.add_widget(row_cust)
        self.content.add_widget(card_tab)

        # --- 2. MATERIAL & DIGITAL SCALE CALCULATOR ---
        self.content.add_widget(SectionLabel(text="WEIGHING & CALCULATOR"))
        card_calc = Card(size_hint_y=None, height=dp(508))

        # Material selector + search + rate override
        row_mat = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        self.mat_spinner = NiceSpinner(
            text="Select Material",
            values=list(self.materials.keys()),
            size_hint_x=0.52
        )
        self.mat_spinner.bind(text=self.on_material_select)
        search_mat_btn = NiceButton(text="Search", size_hint_x=0.22, bg_color=(0.23, 0.51, 0.96, 1), font_size=sp(13))
        search_mat_btn.bind(on_press=self.popup_search_material)
        self.rate_btn = NiceButton(text="₹0/kg", size_hint_x=0.26, bg_color=(0.16, 0.28, 0.45, 1), font_size=sp(13))
        self.rate_btn.bind(on_press=self.popup_custom_rate)
        row_mat.add_widget(self.mat_spinner)
        row_mat.add_widget(search_mat_btn)
        row_mat.add_widget(self.rate_btn)
        card_calc.add_widget(row_mat)

        # Quick-Access Favorite Material Chips (2 rows x 3 cols)
        self.fav_grid = GridLayout(cols=3, spacing=dp(6), size_hint_y=None, height=dp(68))
        card_calc.add_widget(self.fav_grid)
        self._rebuild_favorite_chips()

        # Digital Scale Display (Gross/Net + Tare + Live Estimate)
        disp_box = DisplayBox(size_hint_y=None, height=dp(66), spacing=dp(8))
        left_disp = BoxLayout(orientation='vertical', spacing=dp(2))
        self.weight_lbl = Label(
            text="Net: 0 kg",
            font_size=sp(20),
            bold=True,
            color=(1, 1, 1, 1),
            halign='left',
            valign='middle'
        )
        self.weight_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        self.tare_sub_lbl = Label(
            text="Tare: 0 kg  |  Tap Tare to deduct sack",
            font_size=sp(11),
            color=(0.58, 0.64, 0.72, 1),
            halign='left',
            valign='middle',
            size_hint_y=None,
            height=dp(16)
        )
        self.tare_sub_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        left_disp.add_widget(self.weight_lbl)
        left_disp.add_widget(self.tare_sub_lbl)

        self.preview_lbl = Label(
            text="₹0.00",
            font_size=sp(21),
            bold=True,
            color=(0.25, 0.85, 0.50, 1),
            halign='right',
            valign='middle',
            size_hint_x=0.42
        )
        self.preview_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        disp_box.add_widget(left_disp)
        disp_box.add_widget(self.preview_lbl)
        card_calc.add_widget(disp_box)

        # Quick Weight / Tare Helpers Row
        quick_row = BoxLayout(size_hint_y=None, height=dp(34), spacing=dp(6))
        for q_txt, q_val in [("+0.5", 0.5), ("+1", 1.0), ("+5", 5.0), ("+10", 10.0)]:
            qb = ChipButton(text=q_txt)
            qb.bind(on_press=lambda inst, v=q_val: self.quick_add_weight(v))
            quick_row.add_widget(qb)
        self.tare_btn = NiceButton(text="Tare", bg_color=(0.55, 0.36, 0.14, 1), font_size=sp(12))
        self.tare_btn.bind(on_press=self.popup_tare)
        quick_row.add_widget(self.tare_btn)
        card_calc.add_widget(quick_row)

        # Numpad Grid
        numpad = GridLayout(cols=3, spacing=dp(7), size_hint_y=None, height=dp(196))
        for digit in ['7', '8', '9', '4', '5', '6', '1', '2', '3', '00', '0', '.']:
            btn = NumpadButton(text=digit)
            btn.bind(on_press=self.numpad_input)
            numpad.add_widget(btn)
        card_calc.add_widget(numpad)

        # Control Buttons Row
        ctrl_row = BoxLayout(size_hint_y=None, height=dp(46), spacing=dp(8))
        clear_btn = NiceButton(text="Clear", bg_color=(0.82, 0.24, 0.24, 1), size_hint_x=0.26)
        clear_btn.bind(on_press=self.clear_input)
        back_btn = NiceButton(text="←", bg_color=(0.35, 0.40, 0.48, 1), size_hint_x=0.22, font_size=sp(20))
        back_btn.bind(on_press=self.backspace)
        add_btn = NiceButton(text="ADD ITEM", bg_color=(0.13, 0.65, 0.42, 1), size_hint_x=0.52)
        add_btn.bind(on_press=self.add_item)
        ctrl_row.add_widget(clear_btn)
        ctrl_row.add_widget(back_btn)
        ctrl_row.add_widget(add_btn)
        card_calc.add_widget(ctrl_row)

        self.content.add_widget(card_calc)

        # --- 3. CURRENT BILL ITEMS CARD ---
        row_bill_head = BoxLayout(size_hint_y=None, height=dp(28), spacing=dp(6))
        self.bill_head_lbl = SectionLabel(text="BILL ITEMS (0)")
        self.total_lbl = Label(
            text="Total: ₹0.00",
            font_size=sp(15),
            bold=True,
            color=(0.25, 0.85, 0.50, 1),
            halign='right',
            valign='bottom'
        )
        self.total_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        row_bill_head.add_widget(self.bill_head_lbl)
        row_bill_head.add_widget(self.total_lbl)
        self.content.add_widget(row_bill_head)

        card_bill = Card(size_hint_y=None, height=dp(248))
        # Bill mini-summary strip (Weight + Undo + Clear)
        bill_bar = BoxLayout(size_hint_y=None, height=dp(30), spacing=dp(6))
        self.bill_wt_lbl = Label(
            text="Total Weight: 0.00 kg",
            font_size=sp(12),
            color=(0.58, 0.64, 0.72, 1),
            halign='left',
            valign='middle'
        )
        self.bill_wt_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        undo_btn = NiceButton(text="Undo", size_hint_x=None, width=dp(58), bg_color=(0.30, 0.38, 0.52, 1), font_size=sp(12))
        undo_btn.bind(on_press=self.undo_last_delete)
        clr_bill_btn = NiceButton(text="Clear Bill", size_hint_x=None, width=dp(78), bg_color=(0.65, 0.20, 0.22, 1), font_size=sp(12))
        clr_bill_btn.bind(on_press=self.confirm_clear_bill)
        bill_bar.add_widget(self.bill_wt_lbl)
        bill_bar.add_widget(undo_btn)
        bill_bar.add_widget(clr_bill_btn)
        card_bill.add_widget(bill_bar)

        self.bill_scroll = ScrollView()
        self.bill_list = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        self.bill_list.bind(minimum_height=self.bill_list.setter('height'))
        self.bill_scroll.add_widget(self.bill_list)
        card_bill.add_widget(self.bill_scroll)
        self.content.add_widget(card_bill)

        # --- 4. EXPORT, ANALYTICS & RATE TOOLS ---
        self.content.add_widget(SectionLabel(text="EXPORT, REPORTS & TOOLS"))
        card_actions = Card(size_hint_y=None, height=dp(168))

        act_row1 = BoxLayout(spacing=dp(8), size_hint_y=None, height=dp(42))
        pdf_btn = NiceButton(text="PDF Receipt", bg_color=(0.86, 0.24, 0.34, 1))
        pdf_btn.bind(on_press=self.export_bill_pdf)
        txt_btn = NiceButton(text="Save TXT Bill", bg_color=(0.23, 0.51, 0.96, 1))
        txt_btn.bind(on_press=self.save_bill_txt)
        act_row1.add_widget(pdf_btn)
        act_row1.add_widget(txt_btn)

        act_row2 = BoxLayout(spacing=dp(8), size_hint_y=None, height=dp(42))
        rates_btn = NiceButton(text="Edit Rates", bg_color=(0.82, 0.52, 0.16, 1))
        rates_btn.bind(on_press=lambda *_: self.request_rate_access(self.popup_edit_rates))
        analytics_btn = NiceButton(text="Day Analytics", bg_color=(0.12, 0.58, 0.56, 1))
        analytics_btn.bind(on_press=self.popup_day_analytics)
        act_row2.add_widget(rates_btn)
        act_row2.add_widget(analytics_btn)

        act_row3 = BoxLayout(spacing=dp(8), size_hint_y=None, height=dp(42))
        close_btn = NiceButton(text="Close Day & Export (PDF + CSV + TXT)", bg_color=(0.55, 0.30, 0.82, 1))
        close_btn.bind(on_press=self.show_summary_and_export)
        act_row3.add_widget(close_btn)

        card_actions.add_widget(act_row1)
        card_actions.add_widget(act_row2)
        card_actions.add_widget(act_row3)
        self.content.add_widget(card_actions)

        # --- FOOTER STATUS ---
        self.status_lbl = Label(
            text="Ready  |  Triple-tap title or tap Admin for settings (PIN: 7999)",
            size_hint_y=None,
            height=dp(26),
            color=(0.58, 0.64, 0.72, 1),
            font_size=sp(11)
        )
        self.content.add_widget(self.status_lbl)

        self._refresh_bill_view()
        self._refresh_today_pill()

    # ================= DATA PERSISTENCE =================
    def _load_data(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data.get("settings"), dict):
                    merged = DEFAULT_SETTINGS.copy()
                    merged.update(data["settings"])
                    self.settings = merged
                if isinstance(data.get("materials"), dict) and data["materials"]:
                    self.materials = {k: float(v) for k, v in data["materials"].items()}
                if isinstance(data.get("bills"), dict):
                    self.bills = data["bills"]
                if isinstance(data.get("tab_dates"), dict):
                    self.tab_dates = data["tab_dates"]
                if isinstance(data.get("tab_meta"), dict):
                    self.tab_meta = data["tab_meta"]
                if isinstance(data.get("material_usage"), dict):
                    self.material_usage = data["material_usage"]
            except Exception:
                self.materials = DEFAULT_MATERIALS.copy()

    def _save_data(self):
        try:
            payload = {
                "settings": self.settings,
                "materials": self.materials,
                "bills": self.bills,
                "tab_dates": self.tab_dates,
                "tab_meta": self.tab_meta,
                "material_usage": self.material_usage
            }
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=4, ensure_ascii=False)
        except Exception:
            pass

    def _get_tab_meta(self, tab_name):
        if tab_name not in self.tab_meta or not isinstance(self.tab_meta[tab_name], dict):
            self.tab_meta[tab_name] = {"customer": "", "adjustment": 0.0}
        meta = self.tab_meta[tab_name]
        meta.setdefault("customer", "")
        meta.setdefault("adjustment", 0.0)
        return meta

    def _ensure_today_tab(self):
        today = datetime.now().strftime("%Y-%m-%d")
        self.day_date = today
        today_tab = f"Day-{today}"
        if today_tab not in self.bills:
            self.bills[today_tab] = []
            self.tab_dates[today_tab] = today
            self._get_tab_meta(today_tab)
            self._save_data()
        if not self.current_tab or self.current_tab not in self.bills:
            self.current_tab = today_tab

    # ================= UI HELPERS =================
    def set_status(self, txt, error=False):
        self.status_lbl.text = txt
        self.status_lbl.color = (0.94, 0.35, 0.35, 1) if error else (0.25, 0.85, 0.50, 1)
        self.status_dot.color = self.status_lbl.color

    def _get_active_rate(self):
        if self.custom_rate is not None:
            return self.custom_rate
        mat = self.mat_spinner.text
        return self.materials.get(mat, 0.0)

    def _compute_tab_totals(self, tab_name):
        entries = self.bills.get(tab_name, [])
        subtotal = 0.0
        total_weight = 0.0
        for item in entries:
            if isinstance(item, dict):
                subtotal += float(item.get("price", 0.0))
                total_weight += float(item.get("weight", 0.0))
        adj = float(self._get_tab_meta(tab_name).get("adjustment", 0.0))
        grand = round(subtotal + adj, 2)
        return round(subtotal, 2), round(total_weight, 2), round(adj, 2), grand

    def _refresh_today_pill(self):
        today = datetime.now().strftime("%Y-%m-%d")
        day_total = 0.0
        for tname, cdate in self.tab_dates.items():
            if cdate == today:
                _, _, _, grand = self._compute_tab_totals(tname)
                day_total += grand
        self.today_pill.text = f"Today: ₹{day_total:,.0f}"

    def _rebuild_favorite_chips(self):
        self.fav_grid.clear_widgets()
        favs = [m for m in self.settings.get("favorites", []) if m in self.materials]
        # Fill up to 6 using most-used or default materials
        ranked = sorted(self.materials.keys(), key=lambda m: -self.material_usage.get(m, 0))
        for m in ranked:
            if len(favs) >= 6:
                break
            if m not in favs:
                favs.append(m)
        for mat in favs[:6]:
            rt = self.materials[mat]
            btn = ChipButton(text=f"{mat} (₹{rt:g})")
            btn.bind(on_press=lambda inst, name=mat: self._select_material(name))
            self.fav_grid.add_widget(btn)

    def _select_material(self, mat_name):
        if mat_name in self.materials:
            self.custom_rate = None
            self.mat_spinner.text = mat_name
            self.on_material_select(self.mat_spinner, mat_name)

    def _update_weight_display(self):
        gross = 0.0
        if self.weight_str:
            try:
                gross = float(self.weight_str)
            except ValueError:
                gross = 0.0
        net = max(0.0, round(gross - self.tare_weight, 3))
        if self.tare_weight > 0:
            self.weight_lbl.text = f"Net: {net:g} kg"
            self.tare_sub_lbl.text = f"Gross: {gross:g} kg  -  Tare: {self.tare_weight:g} kg"
            self.tare_btn.bg_color = (0.85, 0.45, 0.10, 1)
        else:
            w_text = self.weight_str if self.weight_str else "0"
            self.weight_lbl.text = f"Weight: {w_text} kg"
            self.tare_sub_lbl.text = "Tare: 0 kg  |  Tap Tare to deduct sack"
            self.tare_btn.bg_color = (0.35, 0.40, 0.48, 1)

        mat = self.mat_spinner.text
        if mat in self.materials and net > 0:
            est = round(net * self._get_active_rate(), 2)
            self.preview_lbl.text = f"₹{est:.2f}"
        else:
            self.preview_lbl.text = "₹0.00"

    def _format_entry(self, item):
        if isinstance(item, dict):
            return f"{item['material']}: {item['weight']:.2f}kg × ₹{item['rate']:g} = ₹{item['price']:.2f}"
        return str(item)

    def _refresh_bill_view(self):
        self.bill_list.clear_widgets()
        entries = self.bills.get(self.current_tab, [])
        subtotal, total_wt, adj, grand = self._compute_tab_totals(self.current_tab)

        self.bill_head_lbl.text = f"BILL ITEMS ({len(entries)})"
        self.bill_wt_lbl.text = f"Total Weight: {total_wt:.2f} kg"
        if adj != 0:
            sign = "+" if adj > 0 else "-"
            self.total_lbl.text = f"Total: ₹{grand:.2f} ({sign}₹{abs(adj):g})"
        else:
            self.total_lbl.text = f"Total: ₹{grand:.2f}"

        self._refresh_today_pill()

        if not entries:
            self.bill_list.add_widget(Label(
                text="No items in this bill yet.",
                color=(0.58, 0.64, 0.72, 1),
                font_size=sp(13),
                size_hint_y=None,
                height=dp(44)
            ))
            return

        for idx, item in enumerate(entries):
            row = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6))
            lbl = Label(
                text=f"{idx + 1}. {self._format_entry(item)}",
                color=(0.92, 0.94, 0.96, 1),
                font_size=sp(13),
                halign='left',
                valign='middle'
            )
            lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
            del_btn = NiceButton(
                text="×",
                size_hint_x=None,
                width=dp(32),
                bg_color=(0.75, 0.22, 0.22, 1),
                font_size=sp(16)
            )
            del_btn.bind(on_press=lambda inst, i=idx: self.delete_item(i))
            row.add_widget(lbl)
            row.add_widget(del_btn)
            self.bill_list.add_widget(row)

    # ================= CALCULATOR CALLBACKS =================
    def on_material_select(self, spinner, text):
        self.custom_rate = None
        if text in self.materials:
            rate = self.materials[text]
            self.rate_btn.text = f"₹{rate:g}/kg"
            self.rate_btn.bg_color = (0.16, 0.28, 0.45, 1)
        else:
            self.rate_btn.text = "₹0/kg"
        self._update_weight_display()

    def numpad_input(self, instance):
        ch = instance.text
        if ch == "." and "." in self.weight_str:
            return
        if ch == "." and not self.weight_str:
            self.weight_str = "0."
        elif ch == "00" and not self.weight_str:
            return
        else:
            self.weight_str += ch
        self._update_weight_display()

    def quick_add_weight(self, amount):
        try:
            current = float(self.weight_str) if self.weight_str else 0.0
        except ValueError:
            current = 0.0
        updated = round(current + amount, 3)
        self.weight_str = f"{updated:g}"
        self._update_weight_display()

    def clear_input(self, instance):
        self.weight_str = ""
        self._update_weight_display()

    def backspace(self, instance):
        self.weight_str = self.weight_str[:-1]
        self._update_weight_display()

    def popup_tare(self, instance):
        content = PopupContent(padding=dp(16), spacing=dp(10))
        content.add_widget(Label(
            text="Deduct sack / container weight (kg):",
            size_hint_y=None,
            height=dp(26),
            color=(0.9, 0.93, 0.98, 1)
        ))
        tare_in = NiceInput(
            text=f"{self.tare_weight:g}" if self.tare_weight > 0 else "",
            hint_text="e.g. 0.5 or 1.2",
            input_filter='float',
            size_hint_y=None,
            height=dp(42)
        )
        # Quick tare presets
        preset_row = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6))
        for val in [0.0, 0.2, 0.5, 1.0, 2.0]:
            pb = ChipButton(text=f"{val:g}kg")
            pb.bind(on_press=lambda inst, v=val: setattr(tare_in, 'text', f"{v:g}"))
            preset_row.add_widget(pb)

        btn_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        apply_btn = NiceButton(text="Apply Tare", bg_color=(0.13, 0.65, 0.42, 1))
        reset_btn = NiceButton(text="Reset (0)", bg_color=(0.75, 0.22, 0.22, 1))
        btn_row.add_widget(apply_btn)
        btn_row.add_widget(reset_btn)

        content.add_widget(tare_in)
        content.add_widget(preset_row)
        content.add_widget(btn_row)

        popup = make_popup("Tare Weight Deduction", content, size_hint=(0.88, 0.40))

        def do_apply(_):
            try:
                val = float(tare_in.text) if tare_in.text.strip() else 0.0
                self.tare_weight = max(0.0, round(val, 3))
                self._update_weight_display()
                self.set_status(f"Tare weight set to {self.tare_weight:g} kg")
                popup.dismiss()
            except ValueError:
                self.set_status("Invalid tare value", error=True)

        def do_reset(_):
            self.tare_weight = 0.0
            self._update_weight_display()
            self.set_status("Tare weight cleared")
            popup.dismiss()

        apply_btn.bind(on_press=do_apply)
        reset_btn.bind(on_press=do_reset)
        popup.open()

    def popup_custom_rate(self, instance):
        mat = self.mat_spinner.text
        if mat not in self.materials:
            self.set_status("Select a material first to override rate", error=True)
            return
        content = PopupContent(padding=dp(16), spacing=dp(10))
        default_rt = self.materials[mat]
        content.add_widget(Label(
            text=f"One-time rate override for {mat}\n(Standard rate: ₹{default_rt:g}/kg)",
            size_hint_y=None,
            height=dp(44),
            halign='center',
            color=(0.9, 0.93, 0.98, 1)
        ))
        rt_in = NiceInput(
            text=f"{self._get_active_rate():g}",
            hint_text="Custom ₹/kg for this entry",
            input_filter='float',
            size_hint_y=None,
            height=dp(42)
        )
        btn_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        set_btn = NiceButton(text="Use Rate", bg_color=(0.23, 0.51, 0.96, 1))
        std_btn = NiceButton(text="Standard", bg_color=(0.35, 0.40, 0.48, 1))
        btn_row.add_widget(set_btn)
        btn_row.add_widget(std_btn)
        content.add_widget(rt_in)
        content.add_widget(btn_row)

        popup = make_popup("Quick Rate Override", content, size_hint=(0.86, 0.36))

        def apply_custom(_):
            try:
                val = float(rt_in.text)
                if val < 0:
                    raise ValueError
                self.custom_rate = val
                self.rate_btn.text = f"₹{val:g}* "
                self.rate_btn.bg_color = (0.78, 0.45, 0.12, 1)
                self._update_weight_display()
                self.set_status(f"One-time rate ₹{val:g}/kg active for {mat}")
                popup.dismiss()
            except ValueError:
                self.set_status("Invalid custom rate", error=True)

        def restore_std(_):
            self.custom_rate = None
            self.on_material_select(self.mat_spinner, mat)
            self.set_status(f"Restored standard rate for {mat}")
            popup.dismiss()

        set_btn.bind(on_press=apply_custom)
        std_btn.bind(on_press=restore_std)
        popup.open()

    def popup_search_material(self, instance):
        content = PopupContent(padding=dp(14), spacing=dp(8))
        search_in = NiceInput(hint_text="Type to filter materials (e.g. Copper, Paper...)", size_hint_y=None, height=dp(42))
        content.add_widget(search_in)

        scroll = ScrollView()
        grid = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        grid.bind(minimum_height=grid.setter('height'))
        scroll.add_widget(grid)
        content.add_widget(scroll)

        close_btn = NiceButton(text="Close", size_hint_y=None, height=dp(40), bg_color=(0.35, 0.40, 0.48, 1))
        content.add_widget(close_btn)

        popup = make_popup("Search & Pick Material", content, size_hint=(0.92, 0.78))
        close_btn.bind(on_press=popup.dismiss)

        def populate(query=""):
            grid.clear_widgets()
            q = query.strip().lower()
            matches = [
                (m, r) for m, r in self.materials.items()
                if q in m.lower()
            ]
            if not matches:
                grid.add_widget(Label(text="No matching material", size_hint_y=None, height=dp(38), color=(0.6, 0.65, 0.72, 1)))
                return
            for mat_name, mat_rate in matches:
                btn = NiceButton(
                    text=f"{mat_name}    —    ₹{mat_rate:g} / kg",
                    size_hint_y=None,
                    height=dp(42),
                    bg_color=(0.18, 0.24, 0.34, 1)
                )
                btn.bind(on_press=lambda inst, nm=mat_name: (self._select_material(nm), popup.dismiss()))
                grid.add_widget(btn)

        search_in.bind(text=lambda inst, val: populate(val))
        populate("")
        popup.open()

    def add_item(self, instance):
        current_date = datetime.now().strftime("%Y-%m-%d")
        if current_date != self.day_date:
            new_today_tab = f"Day-{current_date}"
            if new_today_tab not in self.bills:
                self.bills[new_today_tab] = []
                self.tab_dates[new_today_tab] = current_date
                self._get_tab_meta(new_today_tab)
            self.day_date = current_date
            self.tab_spinner.values = list(self.bills.keys())

        material = self.mat_spinner.text
        if material not in self.materials:
            self.set_status("Please select a material first", error=True)
            return

        if not self.weight_str:
            self.set_status("Enter weight first", error=True)
            return

        try:
            gross = float(self.weight_str)
            weight = round(gross - self.tare_weight, 3)
            if weight <= 0:
                self.set_status("Net weight must be greater than 0", error=True)
                return
            rate = self._get_active_rate()
            price = round(rate * weight, 2)
            entry = {
                "material": material,
                "weight": weight,
                "gross": gross,
                "tare": self.tare_weight,
                "rate": rate,
                "price": price,
                "time": datetime.now().strftime("%H:%M")
            }
            self.bills[self.current_tab].append(entry)
            self.material_usage[material] = self.material_usage.get(material, 0) + 1
            self._save_data()
            self._refresh_bill_view()
            self.clear_input(None)
            # Reset one-time custom rate after use
            if self.custom_rate is not None:
                self.custom_rate = None
                self.on_material_select(self.mat_spinner, material)
            self.set_status(f"Added {material} ({weight:g}kg × ₹{rate:g}) = ₹{price:.2f}")
        except ValueError:
            self.set_status("Invalid weight input", error=True)

    def delete_item(self, index):
        entries = self.bills.get(self.current_tab, [])
        if 0 <= index < len(entries):
            removed = entries.pop(index)
            self.last_removed = (self.current_tab, index, removed)
            self._save_data()
            self._refresh_bill_view()
            name = removed["material"] if isinstance(removed, dict) else "Item"
            self.set_status(f"Removed {name} (Tap Undo to restore)")

    def undo_last_delete(self, instance):
        if not self.last_removed:
            self.set_status("Nothing to undo", error=True)
            return
        tab, idx, item = self.last_removed
        if tab in self.bills:
            insert_at = min(idx, len(self.bills[tab]))
            self.bills[tab].insert(insert_at, item)
            self.last_removed = None
            self._save_data()
            if tab == self.current_tab:
                self._refresh_bill_view()
            self.set_status(f"Restored {item.get('material', 'item')}")

    def confirm_clear_bill(self, instance):
        entries = self.bills.get(self.current_tab, [])
        if not entries:
            self.set_status("Bill is already empty", error=True)
            return
        content = PopupContent(padding=dp(16), spacing=dp(12))
        content.add_widget(Label(
            text=f"Clear all {len(entries)} items from '{self.current_tab}'?",
            color=(1, 1, 1, 1),
            halign='center'
        ))
        row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        yes_btn = NiceButton(text="Yes, Clear", bg_color=(0.82, 0.22, 0.22, 1))
        no_btn = NiceButton(text="Cancel", bg_color=(0.35, 0.40, 0.48, 1))
        row.add_widget(yes_btn)
        row.add_widget(no_btn)
        content.add_widget(row)

        popup = make_popup("Confirm Clear Bill", content, size_hint=(0.85, 0.30))
        no_btn.bind(on_press=popup.dismiss)

        def do_clear(_):
            self.bills[self.current_tab] = []
            self._get_tab_meta(self.current_tab)["adjustment"] = 0.0
            self._save_data()
            self._refresh_bill_view()
            self.set_status(f"Cleared bill: {self.current_tab}")
            popup.dismiss()

        yes_btn.bind(on_press=do_clear)
        popup.open()

    # ================= TAB & CUSTOMER MANAGEMENT =================
    def _on_customer_change(self, instance, value):
        self._get_tab_meta(self.current_tab)["customer"] = value.strip()
        self._save_data()

    def popup_adjustment(self, instance):
        subtotal, _, adj, grand = self._compute_tab_totals(self.current_tab)
        content = PopupContent(padding=dp(16), spacing=dp(10))
        content.add_widget(Label(
            text=f"Subtotal: ₹{subtotal:.2f}  |  Current Adj: ₹{adj:+.2f}",
            size_hint_y=None,
            height=dp(26),
            color=(0.9, 0.94, 0.98, 1)
        ))
        adj_in = NiceInput(
            text=f"{adj:g}" if adj != 0 else "",
            hint_text="Adjustment (+ bonus or - discount)",
            size_hint_y=None,
            height=dp(42)
        )
        # Quick round-down buttons (nearest ₹5, nearest ₹10, clear)
        qrow = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6))
        r5 = ChipButton(text="Round to ₹5")
        r10 = ChipButton(text="Round to ₹10")
        r0 = ChipButton(text="Reset 0")

        def round_down(step):
            target = (int(subtotal) // step) * step
            diff = round(target - subtotal, 2)
            adj_in.text = f"{diff:g}"

        r5.bind(on_press=lambda *_: round_down(5))
        r10.bind(on_press=lambda *_: round_down(10))
        r0.bind(on_press=lambda *_: setattr(adj_in, 'text', "0"))
        qrow.add_widget(r5)
        qrow.add_widget(r10)
        qrow.add_widget(r0)

        save_btn = NiceButton(text="Apply Adjustment", size_hint_y=None, height=dp(42), bg_color=(0.13, 0.65, 0.42, 1))
        content.add_widget(adj_in)
        content.add_widget(qrow)
        content.add_widget(save_btn)

        popup = make_popup("Bill Rounding / Adjustment", content, size_hint=(0.88, 0.40))

        def do_save(_):
            try:
                val = float(adj_in.text) if adj_in.text.strip() else 0.0
                self._get_tab_meta(self.current_tab)["adjustment"] = round(val, 2)
                self._save_data()
                self._refresh_bill_view()
                self.set_status(f"Applied adjustment: ₹{val:+.2f}")
                popup.dismiss()
            except ValueError:
                self.set_status("Invalid adjustment amount", error=True)

        save_btn.bind(on_press=do_save)
        popup.open()

    def switch_tab(self, spinner, tab_name):
        if tab_name in self.bills:
            self.current_tab = tab_name
            self.customer_in.text = self._get_tab_meta(tab_name)["customer"]
            self._refresh_bill_view()
            self.set_status(f"Switched to {tab_name}")

    def new_tab(self, instance):
        idx = len(self.bills)
        candidate = f"Bill {idx}"
        while candidate in self.bills:
            idx += 1
            candidate = f"Bill {idx}"
        today = datetime.now().strftime("%Y-%m-%d")
        self.bills[candidate] = []
        self.tab_dates[candidate] = today
        self._get_tab_meta(candidate)
        self._save_data()
        self.tab_spinner.values = list(self.bills.keys())
        self.tab_spinner.text = candidate
        self.current_tab = candidate
        self.customer_in.text = ""
        self._refresh_bill_view()
        self.set_status(f"Created {candidate}")

    def popup_manage_tabs(self, instance):
        content = PopupContent()
        add_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        name_in = NiceInput(hint_text="New Custom Bill / Customer Tab")
        add_btn = NiceButton(text="+", size_hint_x=0.22)
        add_row.add_widget(name_in)
        add_row.add_widget(add_btn)
        content.add_widget(add_row)

        scroll = ScrollView()
        grid = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        grid.bind(minimum_height=grid.setter('height'))
        scroll.add_widget(grid)
        content.add_widget(scroll)

        close_btn = NiceButton(text="Close", size_hint_y=None, height=dp(40), bg_color=(0.35, 0.40, 0.48, 1))
        content.add_widget(close_btn)

        popup = make_popup("Manage Bills / Tabs", content, size_hint=(0.92, 0.70))
        close_btn.bind(on_press=popup.dismiss)

        def refresh_list():
            grid.clear_widgets()
            for tname in list(self.bills.keys()):
                row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
                _, wt, _, grand = self._compute_tab_totals(tname)
                cnt = len(self.bills[tname])
                is_active = (tname == self.current_tab)
                sel_btn = NiceButton(
                    text=f"{tname}  ({cnt} items | {wt:g}kg | ₹{grand:.2f})",
                    bg_color=(0.20, 0.45, 0.85, 1) if is_active else (0.18, 0.24, 0.34, 1),
                    font_size=sp(12)
                )
                sel_btn.bind(on_press=lambda inst, nm=tname: (setattr(self.tab_spinner, 'text', nm), popup.dismiss()))
                del_btn = NiceButton(text="X", size_hint_x=None, width=dp(40), bg_color=(0.8, 0.22, 0.22, 1))
                del_btn.bind(on_press=lambda inst, nm=tname: delete_tab(nm))
                row.add_widget(sel_btn)
                row.add_widget(del_btn)
                grid.add_widget(row)

        def add_custom_tab(_):
            nm = name_in.text.strip()
            if nm and nm not in self.bills:
                self.bills[nm] = []
                self.tab_dates[nm] = datetime.now().strftime("%Y-%m-%d")
                self._get_tab_meta(nm)
                self._save_data()
                self.tab_spinner.values = list(self.bills.keys())
                self.tab_spinner.text = nm
                name_in.text = ""
                refresh_list()
                self.set_status(f"Added tab: {nm}")

        def delete_tab(nm):
            if len(self.bills) <= 1:
                self.set_status("Cannot delete the last tab", error=True)
                return
            if nm in self.bills:
                del self.bills[nm]
                self.tab_dates.pop(nm, None)
                self.tab_meta.pop(nm, None)
                self._save_data()
                keys = list(self.bills.keys())
                self.tab_spinner.values = keys
                if self.current_tab == nm:
                    self.current_tab = keys[0]
                    self.tab_spinner.text = keys[0]
                    self._refresh_bill_view()
                refresh_list()
                self.set_status(f"Deleted tab: {nm}")

        add_btn.bind(on_press=add_custom_tab)
        refresh_list()
        popup.open()

    # ================= ADMIN SECURITY (smssend10.py STYLE) =================
    def _on_title_tap(self, instance):
        self.title_tap_count += 1
        if self.title_tap_count >= 3:
            self.title_tap_count = 0
            self.request_admin_access(self.popup_admin_hub)
            return
        Clock.schedule_once(lambda dt: setattr(self, 'title_tap_count', 0), 1.0)

    def request_rate_access(self, callback):
        if self.settings.get("pin_lock_rates", True):
            self.request_admin_access(callback)
        else:
            callback()

    def request_admin_access(self, on_success):
        content = PopupContent(padding=dp(18), spacing=dp(10))
        content.add_widget(Label(
            text="Enter Admin PIN",
            size_hint_y=None,
            height=dp(26),
            color=(0.92, 0.95, 1, 1),
            bold=True
        ))
        pin_in = NiceInput(password=True, input_filter='int', hint_text="4-digit PIN", size_hint_y=None, height=dp(42))
        err_lbl = Label(text="", size_hint_y=None, height=dp(20), color=(0.94, 0.35, 0.35, 1), font_size=sp(12))
        btn_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        unlock_btn = NiceButton(text="Unlock", bg_color=(0.23, 0.51, 0.96, 1))
        cancel_btn = NiceButton(text="Cancel", bg_color=(0.35, 0.40, 0.48, 1))
        btn_row.add_widget(unlock_btn)
        btn_row.add_widget(cancel_btn)

        content.add_widget(pin_in)
        content.add_widget(err_lbl)
        content.add_widget(btn_row)

        popup = make_popup("Admin Security", content, size_hint=(0.82, 0.36))
        cancel_btn.bind(on_press=popup.dismiss)

        def verify(_):
            if pin_in.text == str(self.settings.get("admin_pin", DEFAULT_PIN)):
                popup.dismiss()
                on_success()
            else:
                err_lbl.text = "Incorrect PIN. Try again."
                pin_in.text = ""

        unlock_btn.bind(on_press=verify)
        popup.open()

    def popup_admin_hub(self):
        outer = PopupContent(padding=dp(14), spacing=dp(8))
        scroll = ScrollView()
        content = BoxLayout(orientation='vertical', size_hint_y=None, spacing=dp(8), padding=[0, dp(2)])
        content.bind(minimum_height=content.setter('height'))
        scroll.add_widget(content)
        outer.add_widget(scroll)

        content.add_widget(SectionLabel(text="SHOP BRANDING (SHOWN ON RECEIPTS)"))
        shop_in = NiceInput(text=self.settings.get("shop_name", "ScrapCalc Pro"), hint_text="Shop Name", size_hint_y=None, height=dp(40))
        sub_in = NiceInput(text=self.settings.get("shop_subtitle", ""), hint_text="Tagline / Address", size_hint_y=None, height=dp(40))
        phone_in = NiceInput(text=self.settings.get("shop_phone", ""), hint_text="Shop Phone Number", size_hint_y=None, height=dp(40))
        content.add_widget(shop_in)
        content.add_widget(sub_in)
        content.add_widget(phone_in)

        content.add_widget(SectionLabel(text="SECURITY SETTINGS"))
        pin_in = NiceInput(text=str(self.settings.get("admin_pin", DEFAULT_PIN)), hint_text="Admin PIN", input_filter='int', size_hint_y=None, height=dp(40))
        lock_state = [bool(self.settings.get("pin_lock_rates", True))]
        lock_btn = NiceButton(
            text=f"Rate Editor PIN Lock: {'ON' if lock_state[0] else 'OFF'}",
            size_hint_y=None,
            height=dp(40),
            bg_color=(0.13, 0.65, 0.42, 1) if lock_state[0] else (0.55, 0.35, 0.15, 1)
        )

        def toggle_lock(_):
            lock_state[0] = not lock_state[0]
            lock_btn.text = f"Rate Editor PIN Lock: {'ON' if lock_state[0] else 'OFF'}"
            lock_btn.bg_color = (0.13, 0.65, 0.42, 1) if lock_state[0] else (0.55, 0.35, 0.15, 1)

        lock_btn.bind(on_press=toggle_lock)
        content.add_widget(pin_in)
        content.add_widget(lock_btn)

        # Quick Admin Actions
        row_tools = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        rates_btn = NiceButton(text="Manage Rates", bg_color=(0.82, 0.52, 0.16, 1))
        reset_btn = NiceButton(text="Reset Default Rates", bg_color=(0.75, 0.22, 0.22, 1))
        row_tools.add_widget(rates_btn)
        row_tools.add_widget(reset_btn)
        content.add_widget(row_tools)

        row_save = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        save_btn = NiceButton(text="Save Settings", bg_color=(0.23, 0.51, 0.96, 1))
        close_btn = NiceButton(text="Close", bg_color=(0.35, 0.40, 0.48, 1))
        row_save.add_widget(save_btn)
        row_save.add_widget(close_btn)
        outer.add_widget(row_save)

        popup = make_popup("Admin Control Center", outer, size_hint=(0.92, 0.84))
        close_btn.bind(on_press=popup.dismiss)
        rates_btn.bind(on_press=lambda *_: (popup.dismiss(), self.popup_edit_rates()))

        def reset_defaults(_):
            self.materials = DEFAULT_MATERIALS.copy()
            self._save_data()
            self.mat_spinner.values = list(self.materials.keys())
            self._rebuild_favorite_chips()
            self.set_status("Restored all 39 default material rates")

        def save_settings(_):
            sname = shop_in.text.strip() or "ScrapCalc Pro"
            new_pin = pin_in.text.strip() or DEFAULT_PIN
            self.settings["shop_name"] = sname
            self.settings["shop_subtitle"] = sub_in.text.strip()
            self.settings["shop_phone"] = phone_in.text.strip()
            self.settings["admin_pin"] = new_pin
            self.settings["pin_lock_rates"] = lock_state[0]
            self.title_btn.text = sname
            self._save_data()
            self.set_status("Admin settings saved")
            popup.dismiss()

        reset_btn.bind(on_press=reset_defaults)
        save_btn.bind(on_press=save_settings)
        popup.open()

    # ================= RATE EDITOR POPUP =================
    def popup_edit_rates(self):
        outer = PopupContent(padding=dp(14), spacing=dp(8))
        scroll = ScrollView()
        content = BoxLayout(orientation='vertical', size_hint_y=None, spacing=dp(8), padding=[0, dp(2)])
        content.bind(minimum_height=content.setter('height'))
        scroll.add_widget(content)
        outer.add_widget(scroll)

        # Section A: Update or Delete Existing Rate
        content.add_widget(SectionLabel(text="UPDATE / DELETE EXISTING MATERIAL"))
        mat_keys = list(self.materials.keys())
        default_sel = self.mat_spinner.text if self.mat_spinner.text in self.materials else mat_keys[0]
        mat_spinner = NiceSpinner(text=default_sel, values=mat_keys, size_hint_y=None, height=dp(42))
        rate_input = NiceInput(
            text=f"{self.materials.get(default_sel, 0):g}",
            hint_text="New Rate (₹/kg)",
            input_filter='float',
            size_hint_y=None,
            height=dp(42)
        )
        mat_spinner.bind(text=lambda spn, val: setattr(rate_input, 'text', f"{self.materials.get(val, 0):g}"))

        row_upd = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(8))
        update_btn = NiceButton(text="Save Rate", bg_color=(0.13, 0.65, 0.42, 1), size_hint_x=0.65)
        del_mat_btn = NiceButton(text="Delete", bg_color=(0.78, 0.22, 0.22, 1), size_hint_x=0.35)
        row_upd.add_widget(update_btn)
        row_upd.add_widget(del_mat_btn)

        content.add_widget(mat_spinner)
        content.add_widget(rate_input)
        content.add_widget(row_upd)

        # Section B: Add New Material
        content.add_widget(SectionLabel(text="ADD NEW MATERIAL"))
        add_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        new_name_in = NiceInput(hint_text="Material Name", size_hint_x=0.60)
        new_rate_in = NiceInput(hint_text="Rate", input_filter='float', size_hint_x=0.40)
        add_row.add_widget(new_name_in)
        add_row.add_widget(new_rate_in)
        add_mat_btn = NiceButton(text="Add Material", size_hint_y=None, height=dp(42), bg_color=(0.23, 0.51, 0.96, 1))

        content.add_widget(add_row)
        content.add_widget(add_mat_btn)

        close_btn = NiceButton(text="Close", size_hint_y=None, height=dp(40), bg_color=(0.35, 0.40, 0.48, 1))
        outer.add_widget(close_btn)

        popup = make_popup("Manage Material Rates", outer, size_hint=(0.92, 0.82))
        close_btn.bind(on_press=popup.dismiss)

        def save_rate(_):
            try:
                new_rate = float(rate_input.text)
                mat = mat_spinner.text
                self.materials[mat] = new_rate
                self._save_data()
                self._rebuild_favorite_chips()
                if self.mat_spinner.text == mat:
                    self.on_material_select(self.mat_spinner, mat)
                self.set_status(f"Updated {mat} to ₹{new_rate:g}/kg")
                popup.dismiss()
            except ValueError:
                self.set_status("Invalid rate value", error=True)

        def delete_material(_):
            if len(self.materials) <= 1:
                self.set_status("Cannot delete the last material", error=True)
                return
            mat = mat_spinner.text
            if mat in self.materials:
                del self.materials[mat]
                self._save_data()
                keys = list(self.materials.keys())
                self.mat_spinner.values = keys
                mat_spinner.values = keys
                mat_spinner.text = keys[0]
                if self.mat_spinner.text == mat:
                    self.mat_spinner.text = "Select Material"
                    self.rate_btn.text = "₹0/kg"
                self._rebuild_favorite_chips()
                self.set_status(f"Deleted material: {mat}")

        def add_material(_):
            nm = new_name_in.text.strip()
            try:
                rt = float(new_rate_in.text)
                if not nm:
                    self.set_status("Enter a material name", error=True)
                    return
                self.materials[nm] = rt
                self._save_data()
                keys = list(self.materials.keys())
                self.mat_spinner.values = keys
                mat_spinner.values = keys
                self._select_material(nm)
                self._rebuild_favorite_chips()
                self.set_status(f"Added {nm} at ₹{rt:g}/kg")
                popup.dismiss()
            except ValueError:
                self.set_status("Invalid rate for new material", error=True)

        update_btn.bind(on_press=save_rate)
        del_mat_btn.bind(on_press=delete_material)
        add_mat_btn.bind(on_press=add_material)
        popup.open()

    # ================= ANALYTICS & EXPORTS =================
    def _build_bill_receipt_lines(self, tab_name):
        entries = self.bills.get(tab_name, [])
        meta = self._get_tab_meta(tab_name)
        subtotal, total_wt, adj, grand = self._compute_tab_totals(tab_name)

        shop = self.settings.get("shop_name", "ScrapCalc Pro")
        sub = self.settings.get("shop_subtitle", "")
        phone = self.settings.get("shop_phone", "")

        lines = [f"##{shop}"]
        if sub:
            lines.append(sub)
        if phone:
            lines.append(f"Phone: {phone}")
        lines.append("=" * 64)
        lines.append(f"Bill Tab : {tab_name}")
        if meta.get("customer"):
            lines.append(f"Customer : {meta['customer']}")
        lines.append(f"Date/Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        lines.append("-" * 64)
        lines.append(f"**{'#':<3} {'Material':<20} {'Weight':>9} {'Rate':>10} {'Amount':>14}")
        lines.append("-" * 64)

        for idx, e in enumerate(entries, start=1):
            mat = str(e.get("material", ""))[:20]
            wt = f"{e.get('weight', 0):.2f}kg"
            rt = f"Rs.{e.get('rate', 0):g}"
            amt = f"Rs.{e.get('price', 0):.2f}"
            lines.append(f"{idx:<3} {mat:<20} {wt:>9} {rt:>10} {amt:>14}")

        lines.append("-" * 64)
        lines.append(f"Total Items  : {len(entries)}")
        lines.append(f"Total Weight : {total_wt:.2f} kg")
        lines.append(f"Subtotal     : Rs.{subtotal:.2f}")
        if adj != 0:
            lines.append(f"Adjustment   : Rs.{adj:+.2f}")
        lines.append(f"**GRAND TOTAL  : Rs.{grand:.2f}")
        lines.append("=" * 64)
        lines.append("Thank you for recycling with us!")
        return lines

    def export_bill_pdf(self, instance):
        entries = self.bills.get(self.current_tab, [])
        if not entries:
            self.set_status("No items to export in this bill", error=True)
            return
        fname = f"ScrapReceipt_{safe_filename(self.current_tab)}.pdf"
        try:
            lines = self._build_bill_receipt_lines(self.current_tab)
            SimplePDFWriter.write_lines(fname, f"Receipt - {self.current_tab}", lines)
            self.set_status(f"PDF Receipt saved: {fname}")
        except Exception as e:
            self.set_status(f"PDF export failed: {e}", error=True)

    def save_bill_txt(self, instance):
        entries = self.bills.get(self.current_tab, [])
        if not entries:
            self.set_status("No items to save in this bill", error=True)
            return
        fname = f"ScrapBill_{safe_filename(self.current_tab)}.txt"
        try:
            lines = [ln.lstrip("#*") for ln in self._build_bill_receipt_lines(self.current_tab)]
            with open(fname, "w", encoding="utf-8") as f:
                f.write("\n".join(lines).replace("Rs.", "₹") + "\n")
            self.set_status(f"Saved TXT bill: {fname}")
        except Exception as e:
            self.set_status(f"TXT save failed: {e}", error=True)

    def _gather_today_stats(self):
        today = datetime.now().strftime("%Y-%m-%d")
        active_tabs = []
        total_items = 0
        total_weight = 0.0
        total_cost = 0.0
        by_material = {}

        for tname, cdate in self.tab_dates.items():
            if cdate == today:
                entries = self.bills.get(tname, [])
                if entries:
                    sub, wt, adj, grand = self._compute_tab_totals(tname)
                    active_tabs.append((tname, entries, sub, wt, adj, grand))
                    total_items += len(entries)
                    total_weight += wt
                    total_cost += grand
                    for e in entries:
                        m = e.get("material", "Unknown")
                        stat = by_material.setdefault(m, {"weight": 0.0, "price": 0.0, "count": 0})
                        stat["weight"] += float(e.get("weight", 0.0))
                        stat["price"] += float(e.get("price", 0.0))
                        stat["count"] += 1

        ranked_mats = sorted(by_material.items(), key=lambda kv: -kv[1]["price"])
        return {
            "today": today,
            "tabs": active_tabs,
            "total_items": total_items,
            "total_weight": round(total_weight, 2),
            "total_cost": round(total_cost, 2),
            "ranked_materials": ranked_mats
        }

    def popup_day_analytics(self, instance):
        stats = self._gather_today_stats()
        content = PopupContent(padding=dp(16), spacing=dp(10))

        summary_card = DisplayBox(size_hint_y=None, height=dp(76))
        summary_card.add_widget(Label(
            text=(
                f"Date: {stats['today']}   |   Active Bills: {len(stats['tabs'])}\n"
                f"Items: {stats['total_items']}   |   Weight: {stats['total_weight']:.2f} kg\n"
                f"Total Payout: ₹{stats['total_cost']:.2f}"
            ),
            font_size=sp(13),
            bold=True,
            color=(0.25, 0.85, 0.50, 1),
            halign='center',
            valign='middle'
        ))
        content.add_widget(summary_card)
        content.add_widget(SectionLabel(text="TOP MATERIALS TODAY (BY VALUE)"))

        scroll = ScrollView()
        grid = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        grid.bind(minimum_height=grid.setter('height'))
        scroll.add_widget(grid)
        content.add_widget(scroll)

        if not stats["ranked_materials"]:
            grid.add_widget(Label(text="No sales recorded today yet.", size_hint_y=None, height=dp(40), color=(0.6, 0.65, 0.72, 1)))
        else:
            for mat, info in stats["ranked_materials"]:
                lbl = Label(
                    text=f"{mat}   —   {info['weight']:.2f} kg ({info['count']}x)   |   ₹{info['price']:.2f}",
                    size_hint_y=None,
                    height=dp(32),
                    halign='left',
                    valign='middle',
                    color=(0.92, 0.95, 0.98, 1),
                    font_size=sp(13)
                )
                lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
                grid.add_widget(lbl)

        close_btn = NiceButton(text="Close", size_hint_y=None, height=dp(40), bg_color=(0.35, 0.40, 0.48, 1))
        content.add_widget(close_btn)
        popup = make_popup("Today's Analytics", content, size_hint=(0.92, 0.72))
        close_btn.bind(on_press=popup.dismiss)
        popup.open()

    def show_summary_and_export(self, instance):
        stats = self._gather_today_stats()
        today = stats["today"]

        if stats["total_items"] > 0:
            txt_file = f"ScrapDay_{today}.txt"
            csv_file = f"ScrapDay_{today}.csv"
            pdf_file = f"ScrapDay_{today}.pdf"

            # 1. Build Report Lines for TXT & PDF
            shop = self.settings.get("shop_name", "ScrapCalc Pro")
            report_lines = [
                f"##{shop} - Daily Closing Report",
                f"Date     : {today}",
                f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                "=" * 64,
                f"**Bills: {len(stats['tabs'])}  |  Items: {stats['total_items']}  |  Weight: {stats['total_weight']:.2f}kg  |  Total: Rs.{stats['total_cost']:.2f}",
                "=" * 64,
                ""
            ]

            for tname, entries, sub, wt, adj, grand in stats["tabs"]:
                cust = self._get_tab_meta(tname).get("customer", "")
                cust_tag = f" ({cust})" if cust else ""
                report_lines.append(f"**--- {tname}{cust_tag} ---")
                for e in entries:
                    report_lines.append(
                        f"  {e['material']:<20} {e['weight']:>7.2f}kg x Rs.{e['rate']:<6g} = Rs.{e['price']:.2f}"
                    )
                if adj != 0:
                    report_lines.append(f"  Adjustment: Rs.{adj:+.2f}")
                report_lines.append(f"  Tab Total: {wt:.2f}kg  |  Rs.{grand:.2f}")
                report_lines.append("")

                # Also auto-save each individual tab TXT
                indiv_file = f"ScrapBill_{safe_filename(tname)}.txt"
                indiv_lines = [ln.lstrip("#*") for ln in self._build_bill_receipt_lines(tname)]
                with open(indiv_file, "w", encoding="utf-8") as f:
                    f.write("\n".join(indiv_lines).replace("Rs.", "₹") + "\n")

            report_lines.append("**--- MATERIAL BREAKDOWN ---")
            for mat, info in stats["ranked_materials"]:
                report_lines.append(
                    f"  {mat:<20} {info['weight']:>8.2f}kg  ({info['count']} entries)  Rs.{info['price']:.2f}"
                )

            # Write TXT
            with open(txt_file, "w", encoding="utf-8") as f:
                f.write("\n".join(ln.lstrip("#*") for ln in report_lines).replace("Rs.", "₹") + "\n")

            # Write PDF
            SimplePDFWriter.write_lines(pdf_file, f"Daily Report {today}", report_lines)

            # Write CSV (Excel-ready)
            with open(csv_file, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["Date", "Bill Tab", "Customer", "Time", "Material", "Gross (kg)", "Tare (kg)", "Net (kg)", "Rate (INR)", "Amount (INR)"])
                for tname, entries, _, _, _, _ in stats["tabs"]:
                    cust = self._get_tab_meta(tname).get("customer", "")
                    for e in entries:
                        writer.writerow([
                            today, tname, cust, e.get("time", ""),
                            e.get("material", ""), e.get("gross", e.get("weight", 0)),
                            e.get("tare", 0), e.get("weight", 0),
                            e.get("rate", 0), e.get("price", 0)
                        ])

            saved_msg = f"Exported:\n• {pdf_file}\n• {csv_file}\n• {txt_file}"
            self.set_status(f"Day Closed! Saved {pdf_file}, {csv_file}, {txt_file}")
        else:
            saved_msg = "No items recorded today to export."
            self.set_status(saved_msg, error=True)

        content = PopupContent(padding=dp(18), spacing=dp(12))
        summary_lbl = Label(
            text=(
                f"Date: {today}\n"
                f"Total Bills: {len(stats['tabs'])}   |   Items: {stats['total_items']}\n"
                f"Total Weight: {stats['total_weight']:.2f} kg\n"
                f"Total Value: ₹{stats['total_cost']:.2f}\n\n"
                f"{saved_msg}"
            ),
            font_size=sp(14),
            color=(1, 1, 1, 1),
            halign='center',
            valign='middle'
        )
        summary_lbl.bind(size=lambda x, y: x.setter('text_size')(x, (x.width, None)))
        ok_btn = NiceButton(text="Done", size_hint_y=None, height=dp(44))
        content.add_widget(summary_lbl)
        content.add_widget(ok_btn)

        popup = make_popup("Day Closed & Exported", content, size_hint=(0.90, 0.56))
        ok_btn.bind(on_press=popup.dismiss)
        popup.open()


class ScrapCalcProApp(App):
    def build(self):
        Builder.load_string(KV)
        sm = ScreenManager(transition=FadeTransition(duration=0.45))
        sm.add_widget(SplashScreen(name='splash'))

        main_screen = Screen(name='dashboard')
        main_screen.add_widget(ScrapCalcRoot())
        sm.add_widget(main_screen)
        return sm


if __name__ == "__main__":
    ScrapCalcProApp().run()
