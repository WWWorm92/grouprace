import sys
import json
import asyncio
import threading
from typing import Dict, List, Tuple, Optional, Callable, Any

import socket
import time

import os
from pathlib import Path

from aiohttp import web, WSMsgType

from PySide6.QtCore import Qt, QSize, Signal, QTimer
from PySide6.QtGui import QIntValidator, QAction, QShortcut, QKeySequence
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QLineEdit, QFileDialog, QTabWidget, QGroupBox, QMessageBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QAbstractItemView, QSpacerItem,
    QSizePolicy, QFrame, QScrollArea, QCheckBox, QComboBox, QSpinBox
)

from openpyxl import load_workbook

DEFAULT_HOST = "0.0.0.0"
DEFAULT_PORT = 8765
DEFAULT_Q_HOST = "0.0.0.0"  # слушать на всех интерфейсах
DEFAULT_Q_PORT = 9876  # под дефолт клиента (можно поменять)


def resource_path(rel_path: str) -> str:
    # при запуске из PyInstaller
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return str(Path(base) / rel_path)
    # обычный запуск из исходников
    return str(Path(__file__).resolve().parent / rel_path)


def load_overlay_html() -> str:
    p = resource_path("overlay.html")
    with open(p, "r", encoding="utf-8") as f:
        return f.read()


APP_QSS = """
QMainWindow{background:#0b0f18}
QWidget{color:#e5e7eb;font-family:Segoe UI, Inter, Arial}

QTabWidget::pane{
  border:1px solid #22314a;
  background:#0b0f18;
  border-radius:12px;
  padding:6px;
}
QTabBar::tab{
  background:#0e1624;
  color:#cbd5e1;
  padding:10px 14px;
  border:1px solid #22314a;
  border-bottom:none;
  border-top-left-radius:10px;
  border-top-right-radius:10px;
  margin-right:6px;
}
QTabBar::tab:selected{
  background:#14223a;
  color:#ffffff;
}

QGroupBox{
  border:1px solid #22314a;
  border-radius:14px;
  margin-top:14px;
  padding:14px;
  background:#0b0f18;
}
QGroupBox::title{
  subcontrol-origin: margin;
  left:12px;
  top:-9px;
  padding:0 8px;
  background:#0b0f18;
  color:#93c5fd;
}

QLineEdit{
  background:#0e1624;
  border:1px solid #22314a;
  border-radius:12px;
  padding:10px 12px;
  color:#e5e7eb;
  font-size:16px;
}
QLineEdit:focus{border:1px solid #3b82f6}

QSpinBox{
  background:#0e1624;
  border:1px solid #22314a;
  border-radius:12px;
  padding:8px 10px;
  color:#e5e7eb;
  font-size:14px;
}
QSpinBox:focus{border:1px solid #3b82f6}
QSpinBox:disabled{color:#94a3b8}
QSpinBox::up-button,QSpinBox::down-button{
  width:18px;
  border-left:1px solid #22314a;
}

QComboBox{
  background:#0e1624;
  border:1px solid #22314a;
  border-radius:12px;
  padding:8px 12px;
  color:#e5e7eb;
  font-size:16px;
}
QComboBox:hover{border:1px solid #3b82f6}
QComboBox:focus{border:1px solid #60a5fa}
QComboBox::drop-down{
  subcontrol-origin: padding;
  subcontrol-position: top right;
  width:28px;
  border-left:1px solid #22314a;
  border-top-right-radius:12px;
  border-bottom-right-radius:12px;
}
QComboBox QAbstractItemView{
  background:#0e1624;
  color:#e5e7eb;
  border:1px solid #22314a;
  selection-background-color:#1e3a8a;
  selection-color:#ffffff;
  outline:0;
}

QPushButton{
  background:#1d4ed8;
  border:none;
  border-radius:12px;
  padding:8px 10px;
  color:white;
  font-size:13px;
}
QPushButton:hover{background:#2563eb}
QPushButton#Ghost{
  background:#0e1624;
  border:1px solid #22314a;
  color:#e5e7eb;
}
QPushButton#Ghost:hover{border:1px solid #3b82f6}
QPushButton:checked#Ghost{border:1px solid #60a5fa;}

QCheckBox{color:#e5e7eb}
QCheckBox::indicator{width:18px;height:18px}
QCheckBox::indicator:unchecked{border:1px solid #22314a;background:#0e1624;border-radius:4px}
QCheckBox::indicator:checked{border:1px solid #60a5fa;background:#14223a;border-radius:4px}

QTableWidget{
  background:#0e1624;
  border:1px solid #22314a;
  gridline-color:#22314a;
  color:#e5e7eb;
  border-radius:14px;
}
QHeaderView::section{
  background:#14223a;
  color:#e5e7eb;
  padding:8px;
  border:1px solid #22314a;
}
QTableWidget::item{padding:6px}

QScrollArea{
  border:none;
  background:transparent;
}
QScrollArea > QWidget > QWidget{background:transparent}

QFrame#HeaderBar{
  background:#14223a;
  border:1px solid #22314a;
  border-radius:14px;
  padding:10px;
}
QLabel#HeaderTitle{
  color:#ffffff;
  font-size:22px;
  font-weight:700;
  letter-spacing:0.4px;
}
QLabel#CategoryBadge{
  color:#dbeafe;
  background:#1e3a8a;
  border:1px solid #3b82f6;
  border-radius:12px;
  padding:5px 8px;
  font-size:12px;
  font-weight:700;
}
QLabel#LiveBadge[draft="true"]{
  color:#fde68a;
  background:#78350f;
  border:1px solid #f59e0b;
  border-radius:12px;
  padding:5px 8px;
  font-size:12px;
  font-weight:700;
}
QLabel#LiveBadge[draft="false"]{
  color:#bbf7d0;
  background:#14532d;
  border:1px solid #22c55e;
  border-radius:12px;
  padding:5px 8px;
  font-size:12px;
  font-weight:700;
}

QFrame#RowCard{
  background:#0e1624;
  border:1px solid #22314a;
  border-radius:14px;
}

QLabel#PosBadge{
  background:#14223a;
  border:1px solid #22314a;
  border-radius:12px;
  padding:8px 10px;
  color:#cbd5e1;
  font-size:16px;
  min-width:48px;
  qproperty-alignment: AlignCenter;
}

QLabel#NameBig{
  font-size:22px;
  font-weight:700;
  color:#ffffff;
}
QLabel#NameBig[state="missing"]{color:#fca5a5}
QLabel#NameBig[state="ok"]{color:#ffffff}

QLabel#NameMid{
  font-size:18px;
  font-weight:650;
  color:#ffffff;
}
QLabel#NameMid[state="missing"]{color:#fca5a5}
QLabel#NameMid[state="ok"]{color:#ffffff}

QLabel#Hint{
  color:#94a3b8;
  font-size:12px;
}
"""


def load_roster_xlsx(path: str) -> Tuple[Dict[str, str], Dict[str, str], Dict[str, str], List[dict]]:
    wb = load_workbook(filename=path, read_only=True, data_only=True)
    ws = wb.active
    roster: Dict[str, str] = {}
    regions: Dict[str, str] = {}
    categories: Dict[str, str] = {}
    rows_out: List[dict] = []

    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        num = row[0] if len(row) > 0 else None
        name = row[1] if len(row) > 1 else None
        region = row[2] if len(row) > 2 else None
        category = row[3] if len(row) > 3 else None

        if num is None or name is None:
            continue

        num_s = str(num).strip()
        name_s = str(name).strip()
        reg_s = str(region).strip() if region is not None else ""
        cat_s = str(category).strip() if category is not None else ""

        if not num_s or not name_s:
            continue

        num_norm = num_s

        try:
            num_norm = str(int(float(num_s)))
        except Exception:
            pass

        rows_out.append({"num": num_norm, "name": name_s, "region": reg_s, "category": cat_s})

        roster[num_norm] = name_s
        regions[num_norm] = reg_s
        categories[num_norm] = cat_s

        roster[num_s] = name_s
        regions[num_s] = reg_s
        categories[num_s] = cat_s

    wb.close()
    return roster, regions, categories, rows_out


class OverlayServer:
    def __init__(self, host: str = DEFAULT_HOST, port: int = DEFAULT_PORT):
        self.host = host
        self.port = port
        self._loop: Optional[asyncio.AbstractEventLoop] = None
        self._thread: Optional[threading.Thread] = None
        self._ready = threading.Event()
        self._runner: Optional[web.AppRunner] = None
        self._site: Optional[web.TCPSite] = None
        self._clients = set()
        self._last_msg = None
        self._neutral_on = False

    @property
    def url(self) -> str:
        return f"http://{self.host}:{self.port}/overlay"

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        self._ready.wait(timeout=4)

    def stop(self):
        if not self._loop:
            return
        fut = asyncio.run_coroutine_threadsafe(self._shutdown(), self._loop)
        try:
            fut.result(timeout=2)
        except Exception:
            pass

    def broadcast(self, msg: dict):
        if not self._loop:
            return
        if msg.get("type") == "neutral":
            self._neutral_on = bool(msg.get("visible", False))
        else:
            self._last_msg = msg
        asyncio.run_coroutine_threadsafe(self._broadcast_async(msg), self._loop)

    async def _broadcast_async(self, msg: dict):
        dead = []
        payload = json.dumps(msg, ensure_ascii=False)
        for ws in list(self._clients):
            try:
                await ws.send_str(payload)
            except Exception:
                dead.append(ws)
        for ws in dead:
            self._clients.discard(ws)

    async def _shutdown(self):
        try:
            if self._site:
                await self._site.stop()
        finally:
            if self._runner:
                await self._runner.cleanup()

    def _run(self):
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        self._loop = loop

        async def overlay(_request):
            return web.Response(text=load_overlay_html(), content_type="text/html", charset="utf-8")

        async def health(_request):
            return web.Response(text="ok", content_type="text/plain", charset="utf-8")

        async def ws_handler(request):
            ws = web.WebSocketResponse(autoping=True, heartbeat=20)
            await ws.prepare(request)
            try:
                async for msg in ws:
                    if msg.type != WSMsgType.TEXT:
                        continue
                    try:
                        data = json.loads(msg.data)
                    except Exception:
                        continue
                    if data.get("type") == "hello" and data.get("role") == "overlay":
                        self._clients.add(ws)
                        if self._neutral_on:
                            await ws.send_str(
                                json.dumps({"app": "races", "type": "neutral", "visible": True}, ensure_ascii=False))
                        if self._last_msg is not None:
                            await ws.send_str(json.dumps(self._last_msg, ensure_ascii=False))
            finally:
                self._clients.discard(ws)
            return ws

        async def main():
            def resource_dir(rel_path: str) -> str:
                base = getattr(sys, "_MEIPASS", None)
                if base:
                    return str(Path(base) / rel_path)
                return str(Path(__file__).resolve().parent / rel_path)

            app = web.Application()
            app.router.add_static("/flags/", resource_dir("flags"), show_index=False)
            app.router.add_get("/", overlay)
            app.router.add_get("/overlay", overlay)
            app.router.add_get("/ws", ws_handler)
            app.router.add_get("/health", health)
            self._runner = web.AppRunner(app)
            await self._runner.setup()
            self._site = web.TCPSite(self._runner, self.host, self.port)
            await self._site.start()
            self._ready.set()

        loop.run_until_complete(main())
        loop.run_forever()


class QuantumStateServer:
    def __init__(self, host: str = DEFAULT_Q_HOST, port: int = DEFAULT_Q_PORT):
        self.host = host
        self.port = port

        self._thread: Optional[threading.Thread] = None
        self._stop_evt = threading.Event()
        self._srv_sock: Optional[socket.socket] = None

        self._lock = threading.Lock()
        self._clients: List[socket.socket] = []
        self._last_line: Optional[bytes] = None

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop_evt.clear()
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def stop(self):
        self._stop_evt.set()
        try:
            if self._srv_sock:
                self._srv_sock.close()
        except Exception:
            pass

        with self._lock:
            for c in list(self._clients):
                try:
                    c.close()
                except Exception:
                    pass
            self._clients.clear()

    def broadcast_state(self, state: dict):
        line = json.dumps({"type": "state", "state": state}, ensure_ascii=False).encode("utf-8") + b"\n"
        self._last_line = line

        dead = []
        with self._lock:
            for c in self._clients:
                try:
                    c.sendall(line)
                except Exception:
                    dead.append(c)
            for c in dead:
                try:
                    c.close()
                except Exception:
                    pass
                if c in self._clients:
                    self._clients.remove(c)

    def _run(self):
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            s.bind((self.host, self.port))
            s.listen(10)
            s.settimeout(0.5)
            self._srv_sock = s

            while not self._stop_evt.is_set():
                try:
                    c, _addr = s.accept()
                    c.settimeout(1.0)
                    with self._lock:
                        self._clients.append(c)

                    # отправим последнее состояние сразу после подключения
                    if self._last_line:
                        try:
                            c.sendall(self._last_line)
                        except Exception:
                            try:
                                c.close()
                            except Exception:
                                pass
                            with self._lock:
                                if c in self._clients:
                                    self._clients.remove(c)

                except socket.timeout:
                    continue
                except Exception:
                    break

        finally:
            try:
                if self._srv_sock:
                    self._srv_sock.close()
            except Exception:
                pass
            self._srv_sock = None


class HeaderBar(QFrame):
    def __init__(self, title: str, on_show=None, on_hide=None, extra_right_widgets: Optional[List[QWidget]] = None):
        super().__init__()
        self.setObjectName("HeaderBar")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 14, 10)
        lay.setSpacing(8)

        top = QHBoxLayout()
        top.setContentsMargins(0, 0, 0, 0)
        t = QLabel(title)
        t.setObjectName("HeaderTitle")
        top.addWidget(t)
        top.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        lay.addLayout(top)

        controls = QHBoxLayout()
        controls.setContentsMargins(0, 0, 0, 0)
        controls.setSpacing(8)

        if extra_right_widgets:
            for w in extra_right_widgets:
                controls.addWidget(w)
        if on_show is not None:
            b = QPushButton("Показать")
            b.clicked.connect(on_show)
            controls.addWidget(b)
        if on_hide is not None:
            b2 = QPushButton("Скрыть")
            b2.setObjectName("Ghost")
            b2.clicked.connect(on_hide)
            controls.addWidget(b2)

        if extra_right_widgets or on_show is not None or on_hide is not None:
            controls.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
            lay.addLayout(controls)


def make_neutral_button(cb):
    b = QPushButton("Нейтральные круги")
    b.setObjectName("Ghost")
    b.setCheckable(True)
    b.toggled.connect(cb)
    return b


def make_delay_controls(default_sec: int = 10) -> Tuple[QCheckBox, QSpinBox]:
    cb = QCheckBox("Отсрочка")
    sb = QSpinBox()
    sb.setRange(1, 600)
    sb.setValue(default_sec)
    sb.setSuffix(" c")
    sb.setFixedWidth(92)
    sb.setEnabled(False)
    cb.toggled.connect(sb.setEnabled)
    return cb, sb


def category_caption(category: str) -> str:
    c = (category or "").strip()
    if c:
        return f"Категория: {c}"
    return "Категория: Все (просмотр)"


def make_category_badge(get_category: Callable[[], str]) -> QLabel:
    lbl = QLabel(category_caption(get_category()))
    lbl.setObjectName("CategoryBadge")
    return lbl


def make_live_badge() -> QLabel:
    lbl = QLabel("Черновик")
    lbl.setObjectName("LiveBadge")
    lbl.setProperty("draft", True)
    return lbl


def set_live_badge(lbl: QLabel, text: str, is_draft: bool):
    lbl.setText(text)
    lbl.setProperty("draft", bool(is_draft))
    lbl.style().unpolish(lbl)
    lbl.style().polish(lbl)


class RiderInput(QFrame):
    changed = Signal()

    def __init__(self, get_roster, get_region=None, show_pos: bool = True, pos_text: str = ""):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.setObjectName("RowCard")

        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(12)

        self.pos = QLabel(pos_text if pos_text else "")
        self.pos.setObjectName("PosBadge")
        self.pos.setVisible(show_pos)
        lay.addWidget(self.pos)

        self.num = QLineEdit()
        self.num.setPlaceholderText("№")
        self.num.setValidator(QIntValidator(0, 10 ** 9, self))
        self.num.setFixedWidth(140)
        self.num.textChanged.connect(self._on_change)
        lay.addWidget(self.num)

        self.name = QLabel("Н/Д")
        self.name.setObjectName("NameMid")
        self.name.setProperty("state", "missing")
        self.name.setMinimumHeight(28)
        lay.addWidget(self.name, 1)

        self.region = QLabel("")
        self.region.setObjectName("Hint")
        self.region.setMinimumWidth(140)
        self.region.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.region.setVisible(False)
        lay.addWidget(self.region)

    def _lookup(self, raw: str) -> Tuple[bool, str]:
        roster = self.get_roster() or {}
        key = (raw or "").strip()
        if not key:
            return False, "Н/Д"
        if key in roster:
            return True, roster[key]
        try:
            k2 = str(int(key))
            if k2 in roster:
                return True, roster[k2]
        except Exception:
            pass
        return False, "Н/Д"

    def _on_change(self):
        ok, nm = self._lookup(self.num.text())
        self.name.setText(nm)
        self.name.setProperty("state", "ok" if ok else "missing")
        self.name.style().unpolish(self.name)
        self.name.style().polish(self.name)

        reg = ""
        if self.get_region:
            reg = (self.get_region(self.num.text().strip()) or "").strip()
        self.region.setText(reg)
        self.region.setVisible(bool(reg))

        self.changed.emit()

    def refresh(self):
        self._on_change()

    def number_text(self) -> str:
        return self.num.text().strip()

    def name_text(self) -> str:
        return self.name.text().strip()


class RoundWinnerRow(QFrame):
    changed = Signal()

    def __init__(self, round_idx: int):
        super().__init__()
        self.setObjectName("RowCard")
        self.round_idx = round_idx
        self.winner: Optional[str] = None
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(12)

        lab = QLabel(f"Тур {round_idx}")
        lab.setObjectName("PosBadge")
        lab.setFixedWidth(120)
        lay.addWidget(lab)

        self.btn_a = QPushButton("Участник 1")
        self.btn_a.setCheckable(True)
        self.btn_a.setObjectName("Ghost")
        self.btn_a.clicked.connect(lambda: self._toggle("a"))
        lay.addWidget(self.btn_a)

        self.btn_b = QPushButton("Участник 2")
        self.btn_b.setCheckable(True)
        self.btn_b.setObjectName("Ghost")
        self.btn_b.clicked.connect(lambda: self._toggle("b"))
        lay.addWidget(self.btn_b)

        lay.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))

    def _toggle(self, who: str):
        if self.winner == who:
            self.set_value(None, emit=False)
        else:
            self.set_value(who, emit=False)
        self.changed.emit()

    def set_value(self, who: Optional[str], emit: bool = True):
        if who not in ("a", "b"):
            self.winner = None
            self.btn_a.setChecked(False)
            self.btn_b.setChecked(False)
        else:
            self.winner = who
            self.btn_a.setChecked(who == "a")
            self.btn_b.setChecked(who == "b")
        if emit:
            self.changed.emit()

    def value(self) -> Optional[str]:
        return self.winner


class TeamInput(QFrame):
    changed = Signal()

    def __init__(self, get_roster, team_id: str, default_label: str):
        super().__init__()
        self.setObjectName("RowCard")
        self.get_roster = get_roster
        self.team_id = team_id
        self.default_label = default_label

        outer = QVBoxLayout(self)
        outer.setContentsMargins(12, 12, 12, 12)
        outer.setSpacing(10)

        top = QHBoxLayout()
        self.badge = QLabel(default_label)
        self.badge.setObjectName("PosBadge")
        self.badge.setFixedWidth(220)
        top.addWidget(self.badge)

        hint = QLabel("2 гонщика (№ → ФИО)")
        hint.setObjectName("Hint")
        top.addWidget(hint)
        top.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        outer.addLayout(top)

        self.r1 = RiderInput(get_roster, show_pos=False)
        self.r2 = RiderInput(get_roster, show_pos=False)
        self.r1.changed.connect(self._emit)
        self.r2.changed.connect(self._emit)

        outer.addWidget(self.r1)
        outer.addWidget(self.r2)

    def _emit(self):
        self.badge.setText(self.display_label())
        self.changed.emit()

    def refresh(self):
        self.r1.refresh()
        self.r2.refresh()
        self.badge.setText(self.display_label())

    @staticmethod
    def _surname(fullname: str) -> str:
        t = (fullname or "").strip()
        if not t or t == "Н/Д":
            return ""
        return t.split()[0]

    def display_label(self) -> str:
        s1 = self._surname(self.r1.name_text())
        s2 = self._surname(self.r2.name_text())
        if s1 and s2:
            return f"{s1}-{s2}"
        if s1:
            return s1
        if s2:
            return s2
        return self.default_label


class RosterTab(QWidget):
    def __init__(self, on_load_excel, get_roster, get_roster_rows, get_overlay_url, get_categories,
                 get_selected_category, on_category_changed, get_roster_risks):
        super().__init__()
        self.on_load_excel = on_load_excel
        self.get_roster = get_roster
        self.get_roster_rows = get_roster_rows
        self.get_overlay_url = get_overlay_url
        self.get_categories = get_categories
        self.get_selected_category = get_selected_category
        self.on_category_changed = on_category_changed
        self.get_roster_risks = get_roster_risks
        self.total_count = 0

        root = QVBoxLayout(self)
        root.setSpacing(12)

        self.category_badge = make_category_badge(self.get_selected_category)
        copy_btn = QPushButton("Копировать URL оверлея")
        copy_btn.setObjectName("Ghost")
        copy_btn.clicked.connect(self._copy_url)
        root.addWidget(HeaderBar("Список гонщиков", extra_right_widgets=[self.category_badge, copy_btn]))

        top = QGroupBox("Загрузка Excel")
        tl = QHBoxLayout(top)
        self.file_lbl = QLabel("Файл: не выбран")
        self.file_lbl.setObjectName("Hint")
        self.count_lbl = QLabel("Участников: 0")
        self.count_lbl.setObjectName("Hint")

        self.category_combo = QComboBox()
        self.category_combo.setMinimumWidth(260)
        self.category_combo.currentIndexChanged.connect(self._on_category_changed)

        self.load_btn = QPushButton("Загрузить Excel")
        self.load_btn.clicked.connect(self.on_load_excel)
        tl.addWidget(self.file_lbl, 3)
        tl.addWidget(self.count_lbl, 1)
        tl.addWidget(QLabel("Категория:"))
        tl.addWidget(self.category_combo)
        tl.addWidget(self.load_btn)
        root.addWidget(top)

        risks = QGroupBox("Проверка данных")
        rl = QHBoxLayout(risks)
        self.risk_lbl = QLabel("Ошибок не найдено")
        self.risk_lbl.setObjectName("Hint")
        rl.addWidget(self.risk_lbl)
        rl.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        root.addWidget(risks)

        ubox = QGroupBox("Оверлей для OBS (Browser Source)")
        ul = QHBoxLayout(ubox)
        self.url_line = QLineEdit()
        self.url_line.setReadOnly(True)
        self.url_line.setText(self.get_overlay_url())
        ul.addWidget(self.url_line, 1)
        b2 = QPushButton("Копировать")
        b2.setObjectName("Ghost")
        b2.clicked.connect(self._copy_url)
        ul.addWidget(b2)
        root.addWidget(ubox)

        search = QGroupBox("Поиск")
        sl = QHBoxLayout(search)
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("номер или часть ФИО")
        self.filter_edit.textChanged.connect(self._apply_filter)
        sl.addWidget(QLabel("Фильтр:"))
        sl.addWidget(self.filter_edit, 1)
        root.addWidget(search)

        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(["№", "ФИО"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        root.addWidget(self.table, 1)

        self.update_categories(self.get_categories(), self.get_selected_category())

    def _copy_url(self):
        QApplication.clipboard().setText(self.get_overlay_url())

    def set_file_info(self, path: str, count: int):
        self.total_count = int(count)
        self.file_lbl.setText(f"Файл: {path if path else 'не выбран'}")
        self.url_line.setText(self.get_overlay_url())
        self.refresh_table()

    def _on_category_changed(self):
        val = self.category_combo.currentData()
        self.on_category_changed(str(val or ""))
        self._update_category_badge()

    def update_categories(self, categories: List[str], current: str):
        self.category_combo.blockSignals(True)
        self.category_combo.clear()
        self.category_combo.addItem("Все (просмотр)", "")
        for c in categories:
            self.category_combo.addItem(c, c)

        idx = self.category_combo.findData(current)
        if idx < 0:
            idx = 0
        self.category_combo.setCurrentIndex(idx)
        self.category_combo.blockSignals(False)

    def refresh_table(self):
        self._update_category_badge()
        rows = self.get_roster_rows() or []
        items = [(str(r.get("num", "")), str(r.get("name", ""))) for r in rows]

        def sort_key(x):
            k = x[0]
            if k.isdigit():
                return (0, int(k), "")
            return (1, 10 ** 18, k)

        items.sort(key=sort_key)

        self.table.setRowCount(0)
        for num, name in items:
            r = self.table.rowCount()
            self.table.insertRow(r)
            self.table.setItem(r, 0, QTableWidgetItem(str(num)))
            self.table.setItem(r, 1, QTableWidgetItem(str(name)))

        shown = len(items)
        unique_nums = len({num for num, _ in items})
        if self.total_count and shown != self.total_count:
            self.count_lbl.setText(f"Участников: {shown} из {self.total_count} (номеров: {unique_nums})")
        else:
            self.count_lbl.setText(f"Участников: {shown} (номеров: {unique_nums})")

        self._apply_filter(self.filter_edit.text())
        self._refresh_risks()

    def _update_category_badge(self):
        self.category_badge.setText(category_caption(self.get_selected_category()))

    def _refresh_risks(self):
        r = self.get_roster_risks() or {}
        dup = int(r.get("dup_numbers", 0) or 0)
        no_cat = int(r.get("no_category", 0) or 0)
        no_reg = int(r.get("no_region", 0) or 0)
        if dup == 0 and no_cat == 0 and no_reg == 0:
            self.risk_lbl.setText("Проверка: ошибок не найдено")
            return
        self.risk_lbl.setText(
            f"Проверка: дублей № {dup}; пустая категория {no_cat}; пустой регион {no_reg}"
        )

    def _apply_filter(self, text: str):
        t = (text or "").strip().lower()
        for r in range(self.table.rowCount()):
            num = self.table.item(r, 0).text().lower()
            name = self.table.item(r, 1).text().lower()
            show = (t == "") or (t in num) or (t in name)
            self.table.setRowHidden(r, not show)


class OverlaySettingsTab(QWidget):
    def __init__(self, get_ui_settings: Callable[[], dict], set_ui_settings: Callable[[dict], None],
                 request_snapshot: Callable[[], None]):
        super().__init__()
        self.get_ui_settings = get_ui_settings
        self.set_ui_settings = set_ui_settings
        self.request_snapshot = request_snapshot

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Оформление оверлея"))

        box = QGroupBox("Параметры эфира")
        bl = QVBoxLayout(box)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("Тема:"))
        self.theme = QComboBox()
        self.theme.addItem("Glass", "glass")
        self.theme.addItem("Контраст", "contrast")
        self.theme.addItem("Минимал", "minimal")
        row1.addWidget(self.theme)

        row1.addWidget(QLabel("Профиль:"))
        self.profile = QComboBox()
        self.profile.addItem("Arena", "arena")
        self.profile.addItem("TV", "tv")
        self.profile.addItem("Clean", "clean")
        row1.addWidget(self.profile)

        row1.addWidget(QLabel("Плотность:"))
        self.density = QComboBox()
        self.density.addItem("Компакт", "compact")
        self.density.addItem("Нормальная", "normal")
        self.density.addItem("Крупная", "large")
        row1.addWidget(self.density)
        row1.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        bl.addLayout(row1)

        row2 = QHBoxLayout()
        self.show_ws = QCheckBox("Показывать статус WS")
        self.show_ws.setChecked(True)
        row2.addWidget(self.show_ws)

        self.focus_top3 = QCheckBox("Фокус на топ-3")
        self.focus_top3.setChecked(False)
        row2.addWidget(self.focus_top3)

        self.show_ticker = QCheckBox("Ticker событий")
        self.show_ticker.setChecked(True)
        row2.addWidget(self.show_ticker)

        self.safe_typo = QCheckBox("Safe typography")
        self.safe_typo.setChecked(True)
        row2.addWidget(self.safe_typo)
        row2.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        bl.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(QLabel("Дебаунс рендера:"))
        self.render_debounce = QSpinBox()
        self.render_debounce.setRange(0, 300)
        self.render_debounce.setSingleStep(10)
        self.render_debounce.setSuffix(" мс")
        self.render_debounce.setValue(100)
        self.render_debounce.setFixedWidth(110)
        row3.addWidget(self.render_debounce)

        self.snapshot_btn = QPushButton("Снимок PNG")
        self.snapshot_btn.setObjectName("Ghost")
        self.snapshot_btn.clicked.connect(self.request_snapshot)
        row3.addWidget(self.snapshot_btn)
        row3.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        bl.addLayout(row3)

        hint = QLabel("Изменения применяются сразу к подключенному overlay")
        hint.setObjectName("Hint")
        bl.addWidget(hint)

        root.addWidget(box)
        root.addItem(QSpacerItem(10, 10, QSizePolicy.Minimum, QSizePolicy.Expanding))

        self.theme.currentIndexChanged.connect(self._emit)
        self.profile.currentIndexChanged.connect(self._emit)
        self.density.currentIndexChanged.connect(self._emit)
        self.show_ws.toggled.connect(lambda *_: self._emit())
        self.focus_top3.toggled.connect(lambda *_: self._emit())
        self.show_ticker.toggled.connect(lambda *_: self._emit())
        self.safe_typo.toggled.connect(lambda *_: self._emit())
        self.render_debounce.valueChanged.connect(lambda *_: self._emit())

        self.refresh_from_state()

    def refresh_from_state(self):
        s = self.get_ui_settings() or {}
        theme = str(s.get("theme", "glass"))
        profile = str(s.get("profile", "arena"))
        density = str(s.get("density", "normal"))
        show_ws = bool(s.get("show_ws", True))
        focus_top3 = bool(s.get("focus_top3", False))
        show_ticker = bool(s.get("show_ticker", True))
        safe_typo = bool(s.get("safe_typography", True))
        render_debounce = int(s.get("render_debounce", 100) or 100)

        self.theme.blockSignals(True)
        self.profile.blockSignals(True)
        self.density.blockSignals(True)
        self.show_ws.blockSignals(True)
        self.focus_top3.blockSignals(True)
        self.show_ticker.blockSignals(True)
        self.safe_typo.blockSignals(True)
        self.render_debounce.blockSignals(True)

        i1 = self.theme.findData(theme)
        self.theme.setCurrentIndex(i1 if i1 >= 0 else 0)
        ip = self.profile.findData(profile)
        self.profile.setCurrentIndex(ip if ip >= 0 else 0)
        i2 = self.density.findData(density)
        self.density.setCurrentIndex(i2 if i2 >= 0 else 1)
        self.show_ws.setChecked(show_ws)
        self.focus_top3.setChecked(focus_top3)
        self.show_ticker.setChecked(show_ticker)
        self.safe_typo.setChecked(safe_typo)
        self.render_debounce.setValue(max(0, min(300, render_debounce)))

        self.theme.blockSignals(False)
        self.profile.blockSignals(False)
        self.density.blockSignals(False)
        self.show_ws.blockSignals(False)
        self.focus_top3.blockSignals(False)
        self.show_ticker.blockSignals(False)
        self.safe_typo.blockSignals(False)
        self.render_debounce.blockSignals(False)

    def _emit(self):
        self.set_ui_settings({
            "theme": str(self.theme.currentData() or "glass"),
            "profile": str(self.profile.currentData() or "arena"),
            "density": str(self.density.currentData() or "normal"),
            "show_ws": bool(self.show_ws.isChecked()),
            "focus_top3": bool(self.focus_top3.isChecked()),
            "show_ticker": bool(self.show_ticker.isChecked()),
            "safe_typography": bool(self.safe_typo.isChecked()),
            "render_debounce": int(self.render_debounce.value()),
        })


class HistoryTab(QWidget):
    def __init__(self, get_history: Callable[[], List[dict]], repeat_action: Callable[[int], None]):
        super().__init__()
        self.get_history = get_history
        self.repeat_action = repeat_action
        self.row_map: List[int] = []

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("История показов"))

        box = QGroupBox("Последние действия")
        bl = QVBoxLayout(box)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["Время", "Гонка", "Режим", "Категория", "Отсрочка"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.doubleClicked.connect(self.repeat_selected)
        bl.addWidget(self.table, 1)

        controls = QHBoxLayout()
        self.btn_repeat = QPushButton("Повторить выбранный")
        self.btn_repeat.clicked.connect(self.repeat_selected)
        controls.addWidget(self.btn_repeat)

        self.btn_repeat_last = QPushButton("Повторить последний")
        self.btn_repeat_last.setObjectName("Ghost")
        self.btn_repeat_last.clicked.connect(self.repeat_last)
        controls.addWidget(self.btn_repeat_last)
        controls.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        bl.addLayout(controls)

        root.addWidget(box, 1)

    def refresh_table(self):
        data = self.get_history() or []
        self.table.setRowCount(0)
        self.row_map = []

        for idx in range(len(data) - 1, -1, -1):
            item = data[idx]
            rr = self.table.rowCount()
            self.table.insertRow(rr)
            self.row_map.append(idx)

            self.table.setItem(rr, 0, QTableWidgetItem(str(item.get("time", ""))))
            self.table.setItem(rr, 1, QTableWidgetItem(str(item.get("race", ""))))
            self.table.setItem(rr, 2, QTableWidgetItem(str(item.get("mode", ""))))
            self.table.setItem(rr, 3, QTableWidgetItem(str(item.get("category", ""))))
            self.table.setItem(rr, 4, QTableWidgetItem(str(item.get("delay", ""))))

    def repeat_selected(self, *_):
        row = self.table.currentRow()
        if row < 0 or row >= len(self.row_map):
            return
        self.repeat_action(self.row_map[row])

    def repeat_last(self):
        data = self.get_history() or []
        if not data:
            return
        self.repeat_action(len(data) - 1)


class SprintTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, get_live_state):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.get_live_state = get_live_state
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.live_badge = make_live_badge()
        self._winner_hist: List[Tuple[Optional[str], Optional[str], Optional[str]]] = []
        self._winner_hist_idx = -1
        self._winner_restoring = False
        self.undo_btn = QPushButton("Undo")
        self.undo_btn.setObjectName("Ghost")
        self.undo_btn.clicked.connect(self._undo_winners)
        self.redo_btn = QPushButton("Redo")
        self.redo_btn.setObjectName("Ghost")
        self.redo_btn.clicked.connect(self._redo_winners)

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Спринт", self._show, self._hide,
                                 extra_right_widgets=[self.category_badge, self.live_badge, self.undo_btn,
                                                      self.redo_btn, self.neutral_btn, self.delay_cb,
                                                      self.delay_sec]))

        box = QGroupBox("Пара (№ → ФИО)")
        bl = QVBoxLayout(box)
        bl.setSpacing(12)

        self.r1 = RiderInput(get_roster, get_region, show_pos=False)
        self.r2 = RiderInput(get_roster, get_region, show_pos=False)
        bl.addWidget(self.r1)
        bl.addWidget(self.r2)

        tours = QGroupBox("Туры (кто выиграл)")
        tl = QVBoxLayout(tours)
        tl.setSpacing(10)
        self.t1 = RoundWinnerRow(1)
        self.t2 = RoundWinnerRow(2)
        self.t3 = RoundWinnerRow(3)
        self.t1.changed.connect(self._on_winners_changed)
        self.t2.changed.connect(self._on_winners_changed)
        self.t3.changed.connect(self._on_winners_changed)
        self.r1.changed.connect(self._update_live_status)
        self.r2.changed.connect(self._update_live_status)
        tl.addWidget(self.t1)
        tl.addWidget(self.t2)
        tl.addWidget(self.t3)

        bl.addWidget(tours)
        root.addWidget(box, 1)

        self._push_winner_snapshot()
        self._update_live_status()

    def overlay_payload(self) -> dict:
        winners = [self.t1.value(), self.t2.value(), self.t3.value()]
        a_num = self.r1.number_text()
        b_num = self.r2.number_text()
        return {
            "a": {"num": a_num, "name": self.r1.name_text(), "region": self.get_region(a_num)},
            "b": {"num": b_num, "name": self.r2.name_text(), "region": self.get_region(b_num)},
            "winners": winners,
        }


    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        self.r1.refresh()
        self.r2.refresh()
        self._update_live_status()

    def _show(self):
        self.on_show("sprint", self.overlay_payload(), self.auto_hide_seconds())
        self._update_live_status()

    def _hide(self):
        self.on_hide("sprint")
        self._update_live_status()

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None

    def _winner_state(self) -> Tuple[Optional[str], Optional[str], Optional[str]]:
        return self.t1.value(), self.t2.value(), self.t3.value()

    def _apply_winner_state(self, st: Tuple[Optional[str], Optional[str], Optional[str]]):
        self._winner_restoring = True
        try:
            self.t1.set_value(st[0], emit=False)
            self.t2.set_value(st[1], emit=False)
            self.t3.set_value(st[2], emit=False)
        finally:
            self._winner_restoring = False

    def _push_winner_snapshot(self):
        st = self._winner_state()
        if self._winner_hist_idx >= 0 and self._winner_hist[self._winner_hist_idx] == st:
            return
        self._winner_hist = self._winner_hist[: self._winner_hist_idx + 1]
        self._winner_hist.append(st)
        self._winner_hist_idx = len(self._winner_hist) - 1
        self.undo_btn.setEnabled(self._winner_hist_idx > 0)
        self.redo_btn.setEnabled(False)

    def _on_winners_changed(self):
        if not self._winner_restoring:
            self._push_winner_snapshot()
        self._update_live_status()

    def _undo_winners(self):
        if self._winner_hist_idx <= 0:
            return
        self._winner_hist_idx -= 1
        self._apply_winner_state(self._winner_hist[self._winner_hist_idx])
        self.undo_btn.setEnabled(self._winner_hist_idx > 0)
        self.redo_btn.setEnabled(True)
        self._update_live_status()

    def _redo_winners(self):
        if self._winner_hist_idx >= len(self._winner_hist) - 1:
            return
        self._winner_hist_idx += 1
        self._apply_winner_state(self._winner_hist[self._winner_hist_idx])
        self.undo_btn.setEnabled(self._winner_hist_idx > 0)
        self.redo_btn.setEnabled(self._winner_hist_idx < len(self._winner_hist) - 1)
        self._update_live_status()

    def _update_live_status(self):
        text, is_draft = self.get_live_state("sprint", self.overlay_payload())
        set_live_badge(self.live_badge, text, is_draft)


class KeirinTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, slots: int = 8):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.rows = []

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Кейрин", self._show, self._hide,
                                 extra_right_widgets=[self.category_badge, self.neutral_btn, self.delay_cb,
                                                      self.delay_sec]))

        box = QGroupBox("Состав заезда")
        bl = QVBoxLayout(box)
        bl.setSpacing(10)

        for i in range(1, slots + 1):
            row = RiderInput(get_roster, get_region, show_pos=True, pos_text=str(i))
            self.rows.append(row)
            bl.addWidget(row)

        root.addWidget(box, 1)


    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        for r in self.rows:
            r.refresh()

    def overlay_payload(self) -> dict:
        rows = []
        for i, r in enumerate(self.rows, start=1):
            num = r.number_text()
            if not num:
                continue
            rows.append({
                "pos": i,
                "num": num,
                "name": r.name_text(),
                "region": self.get_region(num),
            })
        return {"rows": rows}

    def _show(self):
        self.on_show("keirin", self.overlay_payload(), self.auto_hide_seconds())

    def _hide(self):
        self.on_hide("keirin")

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None


class ScratchTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, slots: int = 16):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.rows = []

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Скретч", self._show, self._hide,
                                 extra_right_widgets=[self.category_badge, self.neutral_btn, self.delay_cb,
                                                      self.delay_sec]))

        box = QGroupBox("Стартовый список")
        bl = QVBoxLayout(box)
        bl.setSpacing(10)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        il = QVBoxLayout(inner)
        il.setContentsMargins(0, 0, 0, 0)
        il.setSpacing(10)

        for i in range(1, slots + 1):
            row = RiderInput(get_roster, get_region, show_pos=True, pos_text=str(i))
            self.rows.append(row)
            il.addWidget(row)

        il.addItem(QSpacerItem(10, 10, QSizePolicy.Minimum, QSizePolicy.Expanding))
        scroll.setWidget(inner)
        bl.addWidget(scroll)

        root.addWidget(box, 1)


    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        for r in self.rows:
            r.refresh()

    def overlay_payload(self) -> dict:
        rows = []
        for i, r in enumerate(self.rows, start=1):
            num = r.number_text()
            if not num:
                continue
            rows.append({
                "pos": i,
                "num": num,
                "name": r.name_text(),
                "region": self.get_region(num),
            })
        return {"rows": rows}

    def _show(self):
        self.on_show("scratch", self.overlay_payload(), self.auto_hide_seconds())

    def _hide(self):
        self.on_hide("scratch")

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None


class TempoTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Темпо", self._show, self._hide,
                                 extra_right_widgets=[self.category_badge, self.neutral_btn, self.delay_cb,
                                                      self.delay_sec]))

        box = QGroupBox("Текущий номер")
        bl = QVBoxLayout(box)
        bl.setSpacing(12)

        row = QHBoxLayout()
        self.num = QLineEdit()
        self.num.setPlaceholderText("Введите номер")
        self.num.setValidator(QIntValidator(0, 10 ** 9, self))
        self.num.textChanged.connect(self._sync)
        row.addWidget(QLabel("№:"))
        row.addWidget(self.num, 1)
        bl.addLayout(row)

        card = QFrame()
        card.setObjectName("RowCard")
        cl = QVBoxLayout(card)
        cl.setContentsMargins(16, 18, 16, 18)
        cl.setSpacing(10)

        self.big_num = QLabel("—")
        self.big_num.setAlignment(Qt.AlignCenter)
        self.big_num.setStyleSheet("font-size:72px;font-weight:900;color:#ffffff;")

        self.big_name = QLabel("Н/Д")
        self.big_name.setObjectName("NameBig")
        self.big_name.setProperty("state", "missing")
        self.big_name.setAlignment(Qt.AlignCenter)

        cl.addWidget(self.big_num)
        cl.addWidget(self.big_name)
        bl.addWidget(card)

        root.addWidget(box, 1)

    def _lookup(self, raw: str) -> Tuple[bool, str]:
        roster = self.get_roster() or {}
        key = (raw or "").strip()
        if not key:
            return False, "Н/Д"
        if key in roster:
            return True, roster[key]
        try:
            k2 = str(int(key))
            if k2 in roster:
                return True, roster[k2]
        except Exception:
            pass
        return False, "Н/Д"

    def _sync(self):
        t = self.num.text().strip()
        self.big_num.setText(t if t else "—")
        ok, nm = self._lookup(t)
        self.big_name.setText(nm)
        self.big_name.setProperty("state", "ok" if ok else "missing")
        self.big_name.style().unpolish(self.big_name)
        self.big_name.style().polish(self.big_name)

    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        self._sync()

    def overlay_payload(self) -> dict:
        t = self.num.text().strip()
        ok, nm = self._lookup(t)
        return {
            "num": t if t else "—",
            "name": nm if ok else "Н/Д",
            "region": self.get_region(t),
        }

    def _show(self):
        self.on_show("tempo", self.overlay_payload(), self.auto_hide_seconds())

    def _hide(self):
        self.on_hide("tempo")

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None


class EliminationTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, get_live_state):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.get_live_state = get_live_state
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.live_badge = make_live_badge()
        self.status = ""
        self._hist: List[Tuple[str, str]] = []
        self._hist_idx = -1
        self._restoring = False
        self.undo_btn = QPushButton("Undo")
        self.undo_btn.setObjectName("Ghost")
        self.undo_btn.clicked.connect(self._undo_state)
        self.redo_btn = QPushButton("Redo")
        self.redo_btn.setObjectName("Ghost")
        self.redo_btn.clicked.connect(self._redo_state)

        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.addWidget(HeaderBar("Выбывание", self._show, self._hide,
                                 extra_right_widgets=[self.category_badge, self.live_badge, self.undo_btn,
                                                      self.redo_btn, self.neutral_btn, self.delay_cb,
                                                      self.delay_sec]))

        box = QGroupBox("Участник")
        bl = QVBoxLayout(box)
        bl.setSpacing(12)

        row = QHBoxLayout()
        self.num = QLineEdit()
        self.num.setPlaceholderText("Введите номер")
        self.num.setValidator(QIntValidator(0, 10 ** 9, self))
        self.num.textChanged.connect(self._on_num_changed)
        row.addWidget(QLabel("№:"))
        row.addWidget(self.num, 1)
        bl.addLayout(row)

        st = QGroupBox("Статус")
        sl = QHBoxLayout(st)
        self.b_out = QPushButton("Выбывает");
        self.b_out.setCheckable(True);
        self.b_out.setObjectName("Ghost")
        self.b_1 = QPushButton("1");
        self.b_1.setCheckable(True);
        self.b_1.setObjectName("Ghost")
        self.b_2 = QPushButton("2");
        self.b_2.setCheckable(True);
        self.b_2.setObjectName("Ghost")
        self.b_3 = QPushButton("3");
        self.b_3.setCheckable(True);
        self.b_3.setObjectName("Ghost")

        self.b_out.clicked.connect(lambda: self._set_status("out"))
        self.b_1.clicked.connect(lambda: self._set_status("p1"))
        self.b_2.clicked.connect(lambda: self._set_status("p2"))
        self.b_3.clicked.connect(lambda: self._set_status("p3"))

        sl.addWidget(self.b_out);
        sl.addWidget(self.b_1);
        sl.addWidget(self.b_2);
        sl.addWidget(self.b_3)
        sl.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        bl.addWidget(st)

        card = QFrame()
        card.setObjectName("RowCard")
        cl = QVBoxLayout(card)
        cl.setContentsMargins(16, 18, 16, 18)
        cl.setSpacing(10)

        self.big_num = QLabel("—")
        self.big_num.setAlignment(Qt.AlignCenter)
        self.big_num.setStyleSheet("font-size:72px;font-weight:900;color:#ffffff;")

        self.big_name = QLabel("Н/Д")
        self.big_name.setObjectName("NameBig")
        self.big_name.setProperty("state", "missing")
        self.big_name.setAlignment(Qt.AlignCenter)

        cl.addWidget(self.big_num)
        cl.addWidget(self.big_name)
        bl.addWidget(card)

        root.addWidget(box, 1)
        self._push_snapshot()
        self._update_live_status()

    def _lookup(self, raw: str) -> Tuple[bool, str]:
        roster = self.get_roster() or {}
        key = (raw or "").strip()
        if not key:
            return False, "Н/Д"
        if key in roster:
            return True, roster[key]
        try:
            k2 = str(int(key))
            if k2 in roster:
                return True, roster[k2]
        except Exception:
            pass
        return False, "Н/Д"

    def _set_status(self, s: str):
        if self.status == s:
            self.status = ""
        else:
            self.status = s
        self.b_out.setChecked(self.status == "out")
        self.b_1.setChecked(self.status == "p1")
        self.b_2.setChecked(self.status == "p2")
        self.b_3.setChecked(self.status == "p3")
        if not self._restoring:
            self._push_snapshot()
        self._update_live_status()

    def _on_num_changed(self):
        self._sync()
        if not self._restoring:
            self._push_snapshot()
        self._update_live_status()

    def _sync(self):
        t = self.num.text().strip()
        self.big_num.setText(t if t else "—")
        ok, nm = self._lookup(t)
        self.big_name.setText(nm)
        self.big_name.setProperty("state", "ok" if ok else "missing")
        self.big_name.style().unpolish(self.big_name)
        self.big_name.style().polish(self.big_name)

    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        self._sync()
        self._update_live_status()

    def overlay_payload(self) -> dict:
        t = self.num.text().strip()
        ok, nm = self._lookup(t)
        return {
            "num": t if t else "—",
            "name": nm if ok else "Н/Д",
            "status": self.status,
            "region": self.get_region(t),
        }

    def _show(self):
        self.on_show("elimination", self.overlay_payload(), self.auto_hide_seconds())
        self._update_live_status()

    def _hide(self):
        self.on_hide("elimination")
        self._update_live_status()

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None

    def _snapshot(self) -> Tuple[str, str]:
        return self.num.text().strip(), self.status

    def _apply_snapshot(self, snap: Tuple[str, str]):
        self._restoring = True
        try:
            self.num.setText(snap[0])
            self.status = snap[1]
            self.b_out.setChecked(self.status == "out")
            self.b_1.setChecked(self.status == "p1")
            self.b_2.setChecked(self.status == "p2")
            self.b_3.setChecked(self.status == "p3")
            self._sync()
        finally:
            self._restoring = False

    def _push_snapshot(self):
        snap = self._snapshot()
        if self._hist_idx >= 0 and self._hist[self._hist_idx] == snap:
            return
        self._hist = self._hist[: self._hist_idx + 1]
        self._hist.append(snap)
        self._hist_idx = len(self._hist) - 1
        self.undo_btn.setEnabled(self._hist_idx > 0)
        self.redo_btn.setEnabled(False)

    def _undo_state(self):
        if self._hist_idx <= 0:
            return
        self._hist_idx -= 1
        self._apply_snapshot(self._hist[self._hist_idx])
        self.undo_btn.setEnabled(self._hist_idx > 0)
        self.redo_btn.setEnabled(True)
        self._update_live_status()

    def _redo_state(self):
        if self._hist_idx >= len(self._hist) - 1:
            return
        self._hist_idx += 1
        self._apply_snapshot(self._hist[self._hist_idx])
        self.undo_btn.setEnabled(self._hist_idx > 0)
        self.redo_btn.setEnabled(self._hist_idx < len(self._hist) - 1)
        self._update_live_status()

    def _update_live_status(self):
        text, is_draft = self.get_live_state("elimination", self.overlay_payload())
        set_live_badge(self.live_badge, text, is_draft)


class PointsTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, get_live_state,
                 leaders_limit: int = 12):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.get_live_state = get_live_state
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.live_badge = make_live_badge()
        self.undo_btn = QPushButton("Undo")
        self.undo_btn.setObjectName("Ghost")
        self.redo_btn = QPushButton("Redo")
        self.redo_btn.setObjectName("Ghost")

        self.leaders_limit = leaders_limit
        self.points_total: Dict[str, int] = {}
        self.sprint_no = 1
        self.finish_counted = 0
        self._state_hist: List[dict] = []
        self._state_idx = -1
        self._restoring = False
        self._updating_table = False
        self._local_hide_timer = QTimer(self)
        self._local_hide_timer.setSingleShot(True)
        self._local_hide_timer.timeout.connect(lambda: self.on_hide("points"))

        root = QVBoxLayout(self)
        root.setSpacing(12)

        header = QFrame()
        header.setObjectName("HeaderBar")
        hroot = QVBoxLayout(header)
        hroot.setContentsMargins(14, 10, 14, 10)
        hroot.setSpacing(8)

        htop = QHBoxLayout()
        htop.setContentsMargins(0, 0, 0, 0)

        title = QLabel("Гонка по очкам")
        title.setObjectName("HeaderTitle")
        htop.addWidget(title)
        htop.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        hroot.addLayout(htop)

        hl = QHBoxLayout()
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)

        hl.addWidget(self.category_badge)
        hl.addWidget(self.live_badge)
        hl.addWidget(self.undo_btn)
        hl.addWidget(self.redo_btn)
        hl.addWidget(self.neutral_btn)
        hl.addWidget(self.delay_cb)
        hl.addWidget(self.delay_sec)

        self.btn_show_sprint = QPushButton("Промежуточный")
        self.btn_show_sprint.clicked.connect(self._show_sprint_overlay)
        hl.addWidget(self.btn_show_sprint)

        self.btn_show_leaders = QPushButton("Лидеры")
        self.btn_show_leaders.clicked.connect(self._show_leaders_overlay)
        hl.addWidget(self.btn_show_leaders)

        self.btn_show_sprint_8 = QPushButton("Финиш 8с")
        self.btn_show_sprint_8.setObjectName("Ghost")
        self.btn_show_sprint_8.clicked.connect(lambda: self._show_sprint_overlay(force_seconds=8))
        hl.addWidget(self.btn_show_sprint_8)

        self.btn_show_leaders_8 = QPushButton("Лидеры 8с")
        self.btn_show_leaders_8.setObjectName("Ghost")
        self.btn_show_leaders_8.clicked.connect(lambda: self._show_leaders_overlay(force_seconds=8))
        hl.addWidget(self.btn_show_leaders_8)

        self.btn_reset = QPushButton("Сброс")
        self.btn_reset.setObjectName("Ghost")
        self.btn_reset.clicked.connect(self._reset_all)
        hl.addWidget(self.btn_reset)

        self.btn_hide = QPushButton("Скрыть")
        self.btn_hide.setObjectName("Ghost")
        self.btn_hide.clicked.connect(self._hide_overlay)
        hl.addWidget(self.btn_hide)

        hl.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        hroot.addLayout(hl)

        root.addWidget(header)

        grid = QHBoxLayout()
        grid.setSpacing(12)

        left = QGroupBox("Промежуточный финиш")
        ll = QVBoxLayout(left)
        ll.setSpacing(10)

        top = QHBoxLayout()
        self.lbl_finish = QLabel("")
        self.lbl_finish.setObjectName("Hint")
        top.addWidget(self.lbl_finish)
        top.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        self.cb_final = QCheckBox("Заключительный финиш")
        self.cb_final.stateChanged.connect(self._update_finish_label)
        top.addWidget(self.cb_final)
        ll.addLayout(top)

        self.finish_rows: List[RiderInput] = []
        for i in range(1, 5):
            r = RiderInput(get_roster, show_pos=True, pos_text=str(i))
            self.finish_rows.append(r)
            ll.addWidget(r)

        bottom = QHBoxLayout()
        self.btn_count = QPushButton("Засчитать финиш")
        self.btn_count.setObjectName("Ghost")
        self.btn_count.clicked.connect(self._count_finish)
        bottom.addWidget(self.btn_count)

        self.lbl_counted = QLabel("Засчитано финишей: 0")
        self.lbl_counted.setObjectName("Hint")
        bottom.addWidget(self.lbl_counted)
        bottom.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        ll.addLayout(bottom)

        right = QGroupBox("Лидеры")
        rl = QVBoxLayout(right)
        rl.setSpacing(10)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["#", "№", "ФИО", "Очки"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.SelectedClicked | QAbstractItemView.EditKeyPressed
        )
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        rl.addWidget(self.table, 1)

        adj = QGroupBox("Коррекция очков")
        al = QHBoxLayout(adj)
        self.adj_num = QLineEdit()
        self.adj_num.setPlaceholderText("№")
        self.adj_num.setValidator(QIntValidator(0, 10 ** 9, self))
        self.adj_num.setFixedWidth(140)
        self.adj_num.textChanged.connect(self._sync_adj_name)

        self.adj_name = QLabel("Н/Д")
        self.adj_name.setObjectName("NameMid")
        self.adj_name.setProperty("state", "missing")

        b_plus = QPushButton("+20")
        b_plus.clicked.connect(lambda: self._adjust_points(+20))
        b_minus = QPushButton("-20")
        b_minus.setObjectName("Ghost")
        b_minus.clicked.connect(lambda: self._adjust_points(-20))

        al.addWidget(QLabel("№:"))
        al.addWidget(self.adj_num)
        al.addWidget(self.adj_name, 1)
        al.addWidget(b_plus)
        al.addWidget(b_minus)

        rl.addWidget(adj)

        self.table.selectionModel().selectionChanged.connect(self._on_table_select)
        self.table.itemChanged.connect(self._on_points_cell_changed)

        self.undo_btn.clicked.connect(self._undo_state)
        self.redo_btn.clicked.connect(self._redo_state)

        grid.addWidget(left, 1)
        grid.addWidget(right, 1)
        root.addLayout(grid, 1)

        self._update_finish_label()
        self._rebuild_leaders_table()
        for r in self.finish_rows:
            r.changed.connect(self._on_data_changed)
        self.cb_final.stateChanged.connect(lambda *_: self._on_data_changed())
        self._push_snapshot()
        self._update_live_status()

    def _lookup_name(self, num: str) -> str:
        if not num:
            return "Н/Д"
        roster = self.get_roster() or {}
        if num in roster:
            return roster[num]
        try:
            k2 = str(int(num))
            return roster.get(k2, "Н/Д")
        except Exception:
            return roster.get(num, "Н/Д")

    def _sync_adj_name(self):
        num = self.adj_num.text().strip()
        nm = self._lookup_name(num) if num else "Н/Д"
        ok = (nm != "Н/Д")
        self.adj_name.setText(nm)
        self.adj_name.setProperty("state", "ok" if ok else "missing")
        self.adj_name.style().unpolish(self.adj_name)
        self.adj_name.style().polish(self.adj_name)

    def _on_table_select(self, *_):
        row = self.table.currentRow()
        if row < 0:
            return
        num_item = self.table.item(row, 1)
        if not num_item:
            return
        self.adj_num.setText(num_item.text())

    def _adjust_points(self, delta: int):
        num = self.adj_num.text().strip()
        if not num:
            return
        self.points_total[num] = int(self.points_total.get(num, 0)) + int(delta)
        self._rebuild_leaders_table()
        self._push_snapshot()
        self._update_live_status()

    def _on_points_cell_changed(self, item: QTableWidgetItem):
        if self._updating_table or self._restoring:
            return
        if item is None or item.column() != 3:
            return
        row = item.row()
        num_item = self.table.item(row, 1)
        if not num_item:
            return
        num = num_item.text().strip()
        try:
            pts = int((item.text() or "0").strip())
        except Exception:
            pts = int(self.points_total.get(num, 0))
        self.points_total[num] = pts
        self._rebuild_leaders_table()
        self._push_snapshot()
        self._update_live_status()

    def _scheme(self) -> List[int]:
        if self.cb_final.isChecked():
            return [10, 6, 4, 2]
        return [5, 3, 2, 1]

    def _finish_meta(self):
        if self.cb_final.isChecked():
            return ("Финиш", "Ф", "final")
        return ("Промежуточный финиш", str(self.sprint_no), "inter")

    def _finish_title(self) -> str:
        label, no, _ = self._finish_meta()
        return f"{label} {no}" if label == "Промежуточный финиш" else label

    def _update_finish_label(self):
        self.lbl_finish.setText(f"Текущий: {self._finish_title()}")

    def _count_finish(self):
        scheme = self._scheme()
        used = set()
        any_num = False

        for i, r in enumerate(self.finish_rows):
            num = r.number_text()
            if not num:
                continue
            any_num = True
            if num in used:
                continue
            used.add(num)
            self.points_total[num] = int(self.points_total.get(num, 0)) + int(scheme[i])

        if not any_num:
            return

        self.finish_counted += 1
        self.lbl_counted.setText(f"Засчитано финишей: {self.finish_counted}")

        if not self.cb_final.isChecked():
            self.sprint_no += 1

        self._update_finish_label()
        self._rebuild_leaders_table()

        for r in self.finish_rows:
            r.num.setText("")
        self._push_snapshot()
        self._update_live_status()

    def _leaders_sorted(self) -> List[Tuple[str, str, int]]:
        items = []
        for num, pts in self.points_total.items():
            name = self._lookup_name(num)
            items.append((num, name, int(pts)))
        items.sort(key=lambda x: (-x[2], int(x[0]) if x[0].isdigit() else 10 ** 18))
        return items

    def _rebuild_leaders_table(self):
        data = self._leaders_sorted()
        self._updating_table = True
        self.table.setRowCount(0)
        for idx, (num, name, pts) in enumerate(data, start=1):
            rr = self.table.rowCount()
            self.table.insertRow(rr)
            i0 = QTableWidgetItem(str(idx))
            i1 = QTableWidgetItem(str(num))
            i2 = QTableWidgetItem(str(name))
            i3 = QTableWidgetItem(str(pts))
            i0.setFlags(i0.flags() & ~Qt.ItemIsEditable)
            i1.setFlags(i1.flags() & ~Qt.ItemIsEditable)
            i2.setFlags(i2.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(rr, 0, i0)
            self.table.setItem(rr, 1, i1)
            self.table.setItem(rr, 2, i2)
            self.table.setItem(rr, 3, i3)
        self._updating_table = False

    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        for r in self.finish_rows:
            r.refresh()
        self._rebuild_leaders_table()
        self._update_finish_label()
        self._sync_adj_name()
        self._update_live_status()

    def _payload_sprint(self) -> dict:
        scheme = self._scheme()
        label, no, ftype = self._finish_meta()

        rows = []
        for i, r in enumerate(self.finish_rows, start=1):
            num = r.number_text()
            if not num:
                continue
            name = self._lookup_name(num)
            pts = scheme[i - 1]
            rows.append({
                "place": i,
                "num": num,
                "name": name,
                "pts": pts,
                "region": self.get_region(num),
            })

        return {
            "mode": "sprint",
            "finish_label": label,
            "finish_no": no,
            "finish_type": ftype,
            "finish_rows": rows
        }

    def _payload_leaders(self) -> dict:
        leaders = []
        data = self._leaders_sorted()[: self.leaders_limit]
        for idx, (num, name, pts) in enumerate(data, start=1):
            leaders.append({
                "rank": idx,
                "num": num,
                "name": name,
                "pts_total": pts,
                "region": self.get_region(num),
            })
        return {"mode": "leaders", "leaders": leaders}

    def _show_sprint_overlay(self, force_seconds: Optional[int] = None):
        if isinstance(force_seconds, bool):
            force_seconds = None
        sec = int(force_seconds) if force_seconds is not None else self.auto_hide_seconds()
        self.on_show("points", self._payload_sprint(), sec)
        self._arm_local_hide(sec)
        self._update_live_status()

    def _show_leaders_overlay(self, force_seconds: Optional[int] = None):
        if isinstance(force_seconds, bool):
            force_seconds = None
        sec = int(force_seconds) if force_seconds is not None else self.auto_hide_seconds()
        self.on_show("points", self._payload_leaders(), sec)
        self._arm_local_hide(sec)
        self._update_live_status()

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None

    def _arm_local_hide(self, sec: Optional[int]):
        self._local_hide_timer.stop()
        if sec is None:
            return
        s = max(1, int(sec))
        self._local_hide_timer.start(s * 1000)

    def _hide_overlay(self):
        self._local_hide_timer.stop()
        self.on_hide("points")

    def _reset_all(self):
        self._local_hide_timer.stop()
        self.points_total.clear()
        self.sprint_no = 1
        self.finish_counted = 0
        self.cb_final.setChecked(False)
        for r in self.finish_rows:
            r.num.setText("")
        self.adj_num.setText("")
        self.lbl_counted.setText("Засчитано финишей: 0")
        self._update_finish_label()
        self._rebuild_leaders_table()
        self._sync_adj_name()
        self._push_snapshot()
        self._update_live_status()

    def _snapshot(self) -> dict:
        return {
            "points_total": dict(self.points_total),
            "sprint_no": int(self.sprint_no),
            "finish_counted": int(self.finish_counted),
            "final": bool(self.cb_final.isChecked()),
            "finish_nums": [r.number_text() for r in self.finish_rows],
            "adj_num": self.adj_num.text().strip(),
        }

    def _apply_snapshot(self, s: dict):
        self._restoring = True
        try:
            self.points_total = {str(k): int(v) for k, v in (s.get("points_total") or {}).items()}
            self.sprint_no = int(s.get("sprint_no", 1) or 1)
            self.finish_counted = int(s.get("finish_counted", 0) or 0)
            self.cb_final.setChecked(bool(s.get("final", False)))
            nums = list(s.get("finish_nums") or [])
            for i, r in enumerate(self.finish_rows):
                r.num.setText(str(nums[i]) if i < len(nums) else "")
            self.adj_num.setText(str(s.get("adj_num", "")))
            self.lbl_counted.setText(f"Засчитано финишей: {self.finish_counted}")
            self._update_finish_label()
            self._rebuild_leaders_table()
            self._sync_adj_name()
        finally:
            self._restoring = False

    def _push_snapshot(self):
        s = self._snapshot()
        if self._state_idx >= 0 and self._state_hist[self._state_idx] == s:
            return
        self._state_hist = self._state_hist[: self._state_idx + 1]
        self._state_hist.append(s)
        self._state_idx = len(self._state_hist) - 1
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(False)

    def _undo_state(self):
        if self._state_idx <= 0:
            return
        self._state_idx -= 1
        self._apply_snapshot(self._state_hist[self._state_idx])
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(True)
        self._update_live_status()

    def _redo_state(self):
        if self._state_idx >= len(self._state_hist) - 1:
            return
        self._state_idx += 1
        self._apply_snapshot(self._state_hist[self._state_idx])
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(self._state_idx < len(self._state_hist) - 1)
        self._update_live_status()

    def _on_data_changed(self):
        if self._restoring:
            return
        self._push_snapshot()
        self._update_live_status()

    def _update_live_status(self):
        p = self._payload_leaders()
        text, is_draft = self.get_live_state("points", p)
        set_live_badge(self.live_badge, text, is_draft)


class MadisonTab(QWidget):
    def __init__(self, get_roster, get_region, on_show, on_hide, neutral_cb, get_category, get_live_state,
                 *, leaders_limit: int = 12):
        super().__init__()
        self.get_roster = get_roster
        self.get_region = get_region
        self.on_show = on_show
        self.on_hide = on_hide
        self.get_category = get_category
        self.get_live_state = get_live_state
        self.neutral_btn = make_neutral_button(neutral_cb)
        self.delay_cb, self.delay_sec = make_delay_controls()
        self.category_badge = make_category_badge(self.get_category)
        self.live_badge = make_live_badge()
        self.undo_btn = QPushButton("Undo")
        self.undo_btn.setObjectName("Ghost")
        self.redo_btn = QPushButton("Redo")
        self.redo_btn.setObjectName("Ghost")
        self.leaders_limit = leaders_limit

        self.points_total: Dict[str, int] = {}
        self.sprint_no = 1
        self.finish_counted = 0
        self._state_hist: List[dict] = []
        self._state_idx = -1
        self._restoring = False
        self._updating_table = False
        self._local_hide_timer = QTimer(self)
        self._local_hide_timer.setSingleShot(True)
        self._local_hide_timer.timeout.connect(lambda: self.on_hide("madison"))

        root = QVBoxLayout(self)
        root.setSpacing(12)

        header = QFrame()
        header.setObjectName("HeaderBar")
        hroot = QVBoxLayout(header)
        hroot.setContentsMargins(14, 10, 14, 10)
        hroot.setSpacing(8)

        htop = QHBoxLayout()
        htop.setContentsMargins(0, 0, 0, 0)

        title = QLabel("Мэдисон")
        title.setObjectName("HeaderTitle")
        htop.addWidget(title)
        htop.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        hroot.addLayout(htop)

        hl = QHBoxLayout()
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)

        hl.addWidget(self.category_badge)
        hl.addWidget(self.live_badge)
        hl.addWidget(self.undo_btn)
        hl.addWidget(self.redo_btn)
        hl.addWidget(self.neutral_btn)
        hl.addWidget(self.delay_cb)
        hl.addWidget(self.delay_sec)

        self.btn_show_sprint = QPushButton("Промежуточный")
        self.btn_show_sprint.clicked.connect(self._show_sprint_overlay)
        hl.addWidget(self.btn_show_sprint)

        self.btn_show_leaders = QPushButton("Лидеры")
        self.btn_show_leaders.clicked.connect(self._show_leaders_overlay)
        hl.addWidget(self.btn_show_leaders)

        self.btn_show_sprint_8 = QPushButton("Финиш 8с")
        self.btn_show_sprint_8.setObjectName("Ghost")
        self.btn_show_sprint_8.clicked.connect(lambda: self._show_sprint_overlay(force_seconds=8))
        hl.addWidget(self.btn_show_sprint_8)

        self.btn_show_leaders_8 = QPushButton("Лидеры 8с")
        self.btn_show_leaders_8.setObjectName("Ghost")
        self.btn_show_leaders_8.clicked.connect(lambda: self._show_leaders_overlay(force_seconds=8))
        hl.addWidget(self.btn_show_leaders_8)

        self.btn_reset = QPushButton("Сброс")
        self.btn_reset.setObjectName("Ghost")
        self.btn_reset.clicked.connect(self._reset_all)
        hl.addWidget(self.btn_reset)

        self.btn_hide = QPushButton("Скрыть")
        self.btn_hide.setObjectName("Ghost")
        self.btn_hide.clicked.connect(self._hide_overlay)
        hl.addWidget(self.btn_hide)

        hl.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        hroot.addLayout(hl)

        root.addWidget(header)

        grid = QHBoxLayout()
        grid.setSpacing(12)

        left = QGroupBox("Промежуточный финиш")
        ll = QVBoxLayout(left)
        ll.setSpacing(10)

        top = QHBoxLayout()
        self.lbl_finish = QLabel("")
        self.lbl_finish.setObjectName("Hint")
        top.addWidget(self.lbl_finish)
        top.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        self.cb_final = QCheckBox("Заключительный финиш")
        self.cb_final.stateChanged.connect(self._update_finish_label)
        top.addWidget(self.cb_final)
        ll.addLayout(top)

        self.finish_rows: List[RiderInput] = []
        for i in range(1, 5):
            r = RiderInput(get_roster, show_pos=True, pos_text=str(i))
            self.finish_rows.append(r)
            ll.addWidget(r)

        bottom = QHBoxLayout()
        self.btn_count = QPushButton("Засчитать финиш")
        self.btn_count.setObjectName("Ghost")
        self.btn_count.clicked.connect(self._count_finish)
        bottom.addWidget(self.btn_count)

        self.lbl_counted = QLabel("Засчитано финишей: 0")
        self.lbl_counted.setObjectName("Hint")
        bottom.addWidget(self.lbl_counted)
        bottom.addItem(QSpacerItem(10, 10, QSizePolicy.Expanding, QSizePolicy.Minimum))
        ll.addLayout(bottom)

        right = QGroupBox("Лидеры")
        rl = QVBoxLayout(right)
        rl.setSpacing(10)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["#", "№", "Пара", "Очки"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.SelectedClicked | QAbstractItemView.EditKeyPressed
        )
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        rl.addWidget(self.table, 1)

        adj = QGroupBox("Коррекция очков")
        al = QHBoxLayout(adj)
        self.adj_num = QLineEdit()
        self.adj_num.setPlaceholderText("№ пары")
        self.adj_num.setValidator(QIntValidator(0, 10 ** 9, self))
        self.adj_num.setFixedWidth(160)
        self.adj_num.textChanged.connect(self._sync_adj_name)

        self.adj_name = QLabel("Н/Д")
        self.adj_name.setObjectName("NameMid")
        self.adj_name.setProperty("state", "missing")

        b_plus = QPushButton("+20")
        b_plus.clicked.connect(lambda: self._adjust_points(+20))
        b_minus = QPushButton("-20")
        b_minus.setObjectName("Ghost")
        b_minus.clicked.connect(lambda: self._adjust_points(-20))

        al.addWidget(QLabel("№:"))
        al.addWidget(self.adj_num)
        al.addWidget(self.adj_name, 1)
        al.addWidget(b_plus)
        al.addWidget(b_minus)

        rl.addWidget(adj)

        self.table.selectionModel().selectionChanged.connect(self._on_table_select)
        self.table.itemChanged.connect(self._on_points_cell_changed)
        self.undo_btn.clicked.connect(self._undo_state)
        self.redo_btn.clicked.connect(self._redo_state)

        grid.addWidget(left, 1)
        grid.addWidget(right, 1)
        root.addLayout(grid, 1)

        self._update_finish_label()
        self._rebuild_leaders_table()
        self._sync_adj_name()
        for r in self.finish_rows:
            r.changed.connect(self._on_data_changed)
        self.cb_final.stateChanged.connect(lambda *_: self._on_data_changed())
        self._push_snapshot()
        self._update_live_status()

    def _lookup_name(self, num: str) -> str:
        if not num:
            return "Н/Д"
        roster = self.get_roster() or {}
        if num in roster:
            return roster[num]
        try:
            k2 = str(int(num))
            return roster.get(k2, "Н/Д")
        except Exception:
            return roster.get(num, "Н/Д")

    def _scheme(self) -> List[int]:
        if self.cb_final.isChecked():
            return [10, 6, 4, 2]
        return [5, 3, 2, 1]

    def _finish_meta(self):
        if self.cb_final.isChecked():
            return ("Финиш", "Ф", "final")
        return ("Промежуточный финиш", str(self.sprint_no), "inter")

    def _finish_title(self) -> str:
        label, no, _ = self._finish_meta()
        return f"{label} {no}" if label == "Промежуточный финиш" else label

    def _update_finish_label(self):
        self.lbl_finish.setText(f"Текущий: {self._finish_title()}")

    def _count_finish(self):
        scheme = self._scheme()
        used = set()
        any_num = False

        for i, r in enumerate(self.finish_rows):
            num = r.number_text()
            if not num:
                continue
            any_num = True
            if num in used:
                continue
            used.add(num)
            self.points_total[num] = int(self.points_total.get(num, 0)) + int(scheme[i])

        if not any_num:
            return

        self.finish_counted += 1
        self.lbl_counted.setText(f"Засчитано финишей: {self.finish_counted}")

        if not self.cb_final.isChecked():
            self.sprint_no += 1

        self._update_finish_label()
        self._rebuild_leaders_table()

        for r in self.finish_rows:
            r.num.setText("")
        self._push_snapshot()
        self._update_live_status()

    def _leaders_sorted(self) -> List[Tuple[str, str, int]]:
        items = []
        for num, pts in self.points_total.items():
            items.append((num, self._lookup_name(num), int(pts)))
        items.sort(key=lambda x: (-x[2], int(x[0]) if x[0].isdigit() else 10 ** 18))
        return items

    def _rebuild_leaders_table(self):
        data = self._leaders_sorted()
        self._updating_table = True
        self.table.setRowCount(0)
        for idx, (num, name, pts) in enumerate(data, start=1):
            rr = self.table.rowCount()
            self.table.insertRow(rr)
            i0 = QTableWidgetItem(str(idx))
            i1 = QTableWidgetItem(str(num))
            i2 = QTableWidgetItem(str(name))
            i3 = QTableWidgetItem(str(pts))
            i0.setFlags(i0.flags() & ~Qt.ItemIsEditable)
            i1.setFlags(i1.flags() & ~Qt.ItemIsEditable)
            i2.setFlags(i2.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(rr, 0, i0)
            self.table.setItem(rr, 1, i1)
            self.table.setItem(rr, 2, i2)
            self.table.setItem(rr, 3, i3)
        self._updating_table = False

    def _sync_adj_name(self):
        num = self.adj_num.text().strip()
        nm = self._lookup_name(num) if num else "Н/Д"
        ok = (nm != "Н/Д")
        self.adj_name.setText(nm)
        self.adj_name.setProperty("state", "ok" if ok else "missing")
        self.adj_name.style().unpolish(self.adj_name)
        self.adj_name.style().polish(self.adj_name)

    def _on_table_select(self, *_):
        row = self.table.currentRow()
        if row < 0:
            return
        num_item = self.table.item(row, 1)
        if not num_item:
            return
        self.adj_num.setText(num_item.text())

    def _adjust_points(self, delta: int):
        num = self.adj_num.text().strip()
        if not num:
            return
        self.points_total[num] = int(self.points_total.get(num, 0)) + int(delta)
        self._rebuild_leaders_table()
        self._push_snapshot()
        self._update_live_status()

    def _on_points_cell_changed(self, item: QTableWidgetItem):
        if self._updating_table or self._restoring:
            return
        if item is None or item.column() != 3:
            return
        row = item.row()
        num_item = self.table.item(row, 1)
        if not num_item:
            return
        num = num_item.text().strip()
        try:
            pts = int((item.text() or "0").strip())
        except Exception:
            pts = int(self.points_total.get(num, 0))
        self.points_total[num] = pts
        self._rebuild_leaders_table()
        self._push_snapshot()
        self._update_live_status()

    def refresh(self):
        self.category_badge.setText(category_caption(self.get_category()))
        for r in self.finish_rows:
            r.refresh()
        self._rebuild_leaders_table()
        self._update_finish_label()
        self._sync_adj_name()
        self._update_live_status()

    def _payload_sprint(self) -> dict:
        scheme = self._scheme()
        label, no, ftype = self._finish_meta()

        rows = []
        for i, r in enumerate(self.finish_rows, start=1):
            num = r.number_text()
            if not num:
                continue
            name = self._lookup_name(num)
            pts = scheme[i - 1]
            rows.append({
                "place": i,
                "num": num,
                "name": name,
                "pts": pts,
                "region": self.get_region(num),
            })

        return {
            "mode": "sprint",
            "finish_label": label,
            "finish_no": no,
            "finish_type": ftype,
            "finish_rows": rows
        }

    def _payload_leaders(self) -> dict:
        leaders = []
        data = self._leaders_sorted()[: self.leaders_limit]
        for idx, (num, name, pts) in enumerate(data, start=1):
            leaders.append({
                "rank": idx,
                "num": num,
                "name": name,
                "pts_total": pts,
                "region": self.get_region(num),
            })
        return {"mode": "leaders", "leaders": leaders}

    def _show_sprint_overlay(self, force_seconds: Optional[int] = None):
        if isinstance(force_seconds, bool):
            force_seconds = None
        sec = int(force_seconds) if force_seconds is not None else self.auto_hide_seconds()
        self.on_show("madison", self._payload_sprint(), sec)
        self._arm_local_hide(sec)
        self._update_live_status()

    def _show_leaders_overlay(self, force_seconds: Optional[int] = None):
        if isinstance(force_seconds, bool):
            force_seconds = None
        sec = int(force_seconds) if force_seconds is not None else self.auto_hide_seconds()
        self.on_show("madison", self._payload_leaders(), sec)
        self._arm_local_hide(sec)
        self._update_live_status()

    def auto_hide_seconds(self) -> Optional[int]:
        if self.delay_cb.isChecked():
            return int(self.delay_sec.value())
        return None

    def _arm_local_hide(self, sec: Optional[int]):
        self._local_hide_timer.stop()
        if sec is None:
            return
        s = max(1, int(sec))
        self._local_hide_timer.start(s * 1000)

    def _hide_overlay(self):
        self._local_hide_timer.stop()
        self.on_hide("madison")

    def _reset_all(self):
        self._local_hide_timer.stop()
        self.points_total.clear()
        self.sprint_no = 1
        self.finish_counted = 0
        self.cb_final.setChecked(False)
        for r in self.finish_rows:
            r.num.setText("")
        self.adj_num.setText("")
        self.lbl_counted.setText("Засчитано финишей: 0")
        self._update_finish_label()
        self._rebuild_leaders_table()
        self._sync_adj_name()
        self._push_snapshot()
        self._update_live_status()

    def _snapshot(self) -> dict:
        return {
            "points_total": dict(self.points_total),
            "sprint_no": int(self.sprint_no),
            "finish_counted": int(self.finish_counted),
            "final": bool(self.cb_final.isChecked()),
            "finish_nums": [r.number_text() for r in self.finish_rows],
            "adj_num": self.adj_num.text().strip(),
        }

    def _apply_snapshot(self, s: dict):
        self._restoring = True
        try:
            self.points_total = {str(k): int(v) for k, v in (s.get("points_total") or {}).items()}
            self.sprint_no = int(s.get("sprint_no", 1) or 1)
            self.finish_counted = int(s.get("finish_counted", 0) or 0)
            self.cb_final.setChecked(bool(s.get("final", False)))
            nums = list(s.get("finish_nums") or [])
            for i, r in enumerate(self.finish_rows):
                r.num.setText(str(nums[i]) if i < len(nums) else "")
            self.adj_num.setText(str(s.get("adj_num", "")))
            self.lbl_counted.setText(f"Засчитано финишей: {self.finish_counted}")
            self._update_finish_label()
            self._rebuild_leaders_table()
            self._sync_adj_name()
        finally:
            self._restoring = False

    def _push_snapshot(self):
        s = self._snapshot()
        if self._state_idx >= 0 and self._state_hist[self._state_idx] == s:
            return
        self._state_hist = self._state_hist[: self._state_idx + 1]
        self._state_hist.append(s)
        self._state_idx = len(self._state_hist) - 1
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(False)

    def _undo_state(self):
        if self._state_idx <= 0:
            return
        self._state_idx -= 1
        self._apply_snapshot(self._state_hist[self._state_idx])
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(True)
        self._update_live_status()

    def _redo_state(self):
        if self._state_idx >= len(self._state_hist) - 1:
            return
        self._state_idx += 1
        self._apply_snapshot(self._state_hist[self._state_idx])
        self.undo_btn.setEnabled(self._state_idx > 0)
        self.redo_btn.setEnabled(self._state_idx < len(self._state_hist) - 1)
        self._update_live_status()

    def _on_data_changed(self):
        if self._restoring:
            return
        self._push_snapshot()
        self._update_live_status()

    def _update_live_status(self):
        p = self._payload_leaders()
        text, is_draft = self.get_live_state("madison", p)
        set_live_badge(self.live_badge, text, is_draft)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Групповые гонки")
        self.setMinimumSize(QSize(1300, 760))

        self.roster: Dict[str, str] = {}
        self.roster_all: Dict[str, str] = {}
        self.roster_rows_all: List[dict] = []
        self.roster_rows_filtered: List[dict] = []
        self.roster_path: str = ""
        self.regions: Dict[str, str] = {}
        self.regions_all: Dict[str, str] = {}
        self.selected_category: str = ""
        self.duplicate_numbers: Dict[str, int] = {}
        self.action_history: List[dict] = []
        self.live_overlay_state: Dict[str, dict] = {}
        self.overlay_ui_settings: Dict[str, object] = {
            "theme": "glass",
            "profile": "arena",
            "density": "normal",
            "show_ws": True,
            "focus_top3": False,
            "show_ticker": True,
            "safe_typography": True,
            "render_debounce": 100,
        }

        self.overlay_srv = OverlayServer(DEFAULT_HOST, DEFAULT_PORT)
        self.overlay_srv.start()
        self._last_q_fingerprint = ""

        self.qsrv = QuantumStateServer(DEFAULT_Q_HOST, DEFAULT_Q_PORT)
        self.qsrv.start()
        self.q_runs: Dict[str, dict] = {}
        # Quantum публикуем только по нажатию "Показать"
        self.q_state = {"runs": {}}
        self._q_slots = {}  # slot -> run_key (чтобы переименовывать run без накопления старых)
        self._q_state_fp = ""  # чтобы не слать одно и то же

        self.neutral_state = False
        self.neutral_buttons: List[QPushButton] = []
        self._auto_hide_timers: Dict[str, QTimer] = {}

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        self.roster_tab = RosterTab(
            self.load_excel,
            self.get_roster,
            self.get_roster_rows,
            self.get_overlay_url,
            self.get_categories,
            self.get_selected_category,
            self.on_category_changed,
            self.get_roster_risks,
        )
        self.history_tab = HistoryTab(self.get_history, self.repeat_history_action)
        self.sprint_tab = SprintTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                    self.on_neutral_toggled, self.get_selected_category, self.get_live_state)
        self.keirin_tab = KeirinTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                    self.on_neutral_toggled, self.get_selected_category, slots=8)
        self.scratch_tab = ScratchTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                      self.on_neutral_toggled, self.get_selected_category, slots=8)
        self.tempo_tab = TempoTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                  self.on_neutral_toggled, self.get_selected_category)
        self.elim_tab = EliminationTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                       self.on_neutral_toggled, self.get_selected_category, self.get_live_state)
        self.madison_tab = MadisonTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                      self.on_neutral_toggled, self.get_selected_category, self.get_live_state,
                                      leaders_limit=6)
        self.points_tab = PointsTab(self.get_roster, self.get_region, self.overlay_show, self.overlay_hide,
                                    self.on_neutral_toggled, self.get_selected_category, self.get_live_state,
                                    leaders_limit=6)

        self.tabs.addTab(self.roster_tab, "Список гонщиков")
        self.tabs.addTab(self.history_tab, "История")
        self.tabs.addTab(self.sprint_tab, "Спринт")
        self.tabs.addTab(self.keirin_tab, "Кейрин")
        self.tabs.addTab(self.scratch_tab, "Скретч")
        self.tabs.addTab(self.tempo_tab, "Темпо")
        self.tabs.addTab(self.madison_tab, "Мэдисон")
        self.tabs.addTab(self.elim_tab, "Выбывание")
        self.tabs.addTab(self.points_tab, "По очкам")

        for tab in [self.sprint_tab, self.keirin_tab, self.scratch_tab, self.tempo_tab, self.madison_tab, self.elim_tab,
                    self.points_tab]:
            if hasattr(tab, "neutral_btn"):
                self._register_neutral_button(getattr(tab, "neutral_btn"))

        act_open = QAction("Открыть Excel...", self)
        act_open.triggered.connect(self.load_excel)
        menu_file = self.menuBar().addMenu("Файл")
        menu_file.addAction(act_open)

        act_repeat = QAction("Повторить последний показ", self)
        act_repeat.setShortcut(QKeySequence("Ctrl+Shift+Return"))
        act_repeat.triggered.connect(self._hotkey_repeat_last)
        menu_file.addAction(act_repeat)

        self._install_shortcuts()
        self._broadcast_ui_settings()

    def get_region(self, bib: str) -> str:
        return self.regions.get((bib or "").strip(), "")

    def get_selected_category(self) -> str:
        return self.selected_category

    def get_categories(self) -> List[str]:
        vals = {str(r.get("category", "")).strip() for r in self.roster_rows_all}
        vals.discard("")
        return sorted(vals, key=lambda x: x.lower())

    def get_roster_rows(self) -> List[dict]:
        return self.roster_rows_filtered

    def get_roster_risks(self) -> dict:
        return {
            "dup_numbers": len([k for k, v in self.duplicate_numbers.items() if int(v) > 1]),
            "no_category": len([r for r in self.roster_rows_all if not str(r.get("category", "")).strip()]),
            "no_region": len([r for r in self.roster_rows_all if not str(r.get("region", "")).strip()]),
        }

    def get_ui_settings(self) -> dict:
        return dict(self.overlay_ui_settings)

    def set_ui_settings(self, patch: dict):
        if not isinstance(patch, dict):
            return
        self.overlay_ui_settings.update(patch)
        self._broadcast_ui_settings()

    def get_history(self) -> List[dict]:
        return self.action_history

    @staticmethod
    def _payload_fp(payload: dict) -> str:
        try:
            return json.dumps(payload or {}, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
        except Exception:
            return ""

    def get_live_state(self, race: str, payload: dict) -> Tuple[str, bool]:
        r = (race or "").strip()
        st = self.live_overlay_state.get(r) or {}
        if not st.get("visible", False):
            return "Черновик", True
        if st.get("payload_fp", "") == self._payload_fp(payload):
            return "В эфире", False
        return "Черновик (изменен)", True

    def _notify_live_badges(self):
        for tab in [self.sprint_tab, self.elim_tab, self.points_tab, self.madison_tab]:
            if hasattr(tab, "_update_live_status"):
                tab._update_live_status()

    def _install_shortcuts(self):
        sc_show = QShortcut(QKeySequence("Ctrl+Return"), self)
        sc_show.activated.connect(self._hotkey_show_current)

        sc_hide = QShortcut(QKeySequence("Esc"), self)
        sc_hide.activated.connect(self._hotkey_hide_current)

        sc_neutral = QShortcut(QKeySequence("Ctrl+N"), self)
        sc_neutral.activated.connect(self._toggle_neutral_hotkey)

        sc_repeat = QShortcut(QKeySequence("Ctrl+Shift+Return"), self)
        sc_repeat.activated.connect(self._hotkey_repeat_last)

        sc_undo = QShortcut(QKeySequence("Ctrl+Z"), self)
        sc_undo.activated.connect(self._hotkey_undo_current)

        sc_redo = QShortcut(QKeySequence("Ctrl+Y"), self)
        sc_redo.activated.connect(self._hotkey_redo_current)

    def _current_race_tab(self) -> Optional[QWidget]:
        tab = self.tabs.currentWidget()
        if tab is self.roster_tab or tab is self.history_tab:
            return None
        return tab

    def _hotkey_show_current(self):
        tab = self._current_race_tab()
        if tab is None:
            return
        if hasattr(tab, "_show"):
            tab._show()
            return
        if hasattr(tab, "_show_sprint_overlay"):
            tab._show_sprint_overlay()

    def _hotkey_hide_current(self):
        tab = self._current_race_tab()
        if tab is None:
            return
        if hasattr(tab, "_hide"):
            tab._hide()
            return
        if hasattr(tab, "on_hide") and isinstance(tab, (PointsTab, MadisonTab)):
            tab.on_hide("points" if isinstance(tab, PointsTab) else "madison")

    def _toggle_neutral_hotkey(self):
        self.on_neutral_toggled(not self.neutral_state)

    def _hotkey_repeat_last(self):
        if not self.action_history:
            return
        self.repeat_history_action(len(self.action_history) - 1)

    def _hotkey_undo_current(self):
        tab = self._current_race_tab()
        if tab is None:
            return
        if hasattr(tab, "_undo_state"):
            tab._undo_state()
            return
        if hasattr(tab, "_undo_winners"):
            tab._undo_winners()

    def _hotkey_redo_current(self):
        tab = self._current_race_tab()
        if tab is None:
            return
        if hasattr(tab, "_redo_state"):
            tab._redo_state()
            return
        if hasattr(tab, "_redo_winners"):
            tab._redo_winners()

    def _record_action(self, race: str, payload: dict, auto_hide_seconds: Optional[int]):
        mode = str(payload.get("mode", "")).strip() if isinstance(payload, dict) else ""
        delay = f"{int(auto_hide_seconds)} c" if auto_hide_seconds is not None else "-"
        entry = {
            "time": time.strftime("%H:%M:%S"),
            "race": race,
            "mode": mode,
            "category": category_caption(self.selected_category),
            "delay": delay,
            "auto_hide": int(auto_hide_seconds) if auto_hide_seconds is not None else None,
            "payload": json.loads(json.dumps(payload, ensure_ascii=False)),
        }
        self.action_history.append(entry)
        if len(self.action_history) > 10:
            self.action_history = self.action_history[-10:]
        self.history_tab.refresh_table()

    def repeat_history_action(self, index: int):
        if index < 0 or index >= len(self.action_history):
            return
        item = self.action_history[index]
        race = str(item.get("race", "")).strip()
        payload = item.get("payload") if isinstance(item.get("payload"), dict) else {}
        auto_hide = item.get("auto_hide")
        self.overlay_show(
            race,
            payload,
            auto_hide_seconds=auto_hide,
            record_history=False,
            validate_ambiguity=False,
        )

    def _payload_numbers(self, race: str, payload: dict) -> List[str]:
        nums: List[str] = []
        p = payload or {}
        r = (race or "").strip().lower()

        def add_num(v: Any):
            s = str(v or "").strip()
            if s and s not in ("—", "-"):
                nums.append(s)

        if r == "sprint":
            add_num((p.get("a") or {}).get("num", ""))
            add_num((p.get("b") or {}).get("num", ""))
        elif r in ("keirin", "scratch"):
            for row in (p.get("rows") or []):
                add_num((row or {}).get("num", ""))
        elif r in ("tempo", "elimination"):
            add_num(p.get("num", ""))
        elif r in ("points", "madison"):
            mode = str(p.get("mode", "")).strip().lower()
            if mode == "leaders":
                for row in (p.get("leaders") or []):
                    add_num((row or {}).get("num", ""))
            else:
                for row in (p.get("finish_rows") or []):
                    add_num((row or {}).get("num", ""))

        return nums

    def _warn_if_ambiguous_in_all(self, race: str, payload: dict) -> bool:
        if (self.selected_category or "").strip():
            return False
        nums = self._payload_numbers(race, payload)
        amb = sorted({n for n in nums if self.duplicate_numbers.get(n, 0) > 1}, key=lambda x: (int(x) if x.isdigit() else 10 ** 18, x))
        if not amb:
            return False

        preview = ", ".join(amb[:8])
        tail = "" if len(amb) <= 8 else " ..."
        QMessageBox.warning(
            self,
            "Неоднозначные номера",
            "Выбрана категория 'Все (просмотр)'. Для этих номеров есть дубли в разных категориях:\n"
            f"{preview}{tail}\n\n"
            "Выберите конкретную категорию и повторите показ."
        )
        return True

    def _apply_category_filter(self):
        cat = (self.selected_category or "").strip()
        if not cat:
            self.roster_rows_filtered = list(self.roster_rows_all)
        else:
            self.roster_rows_filtered = [r for r in self.roster_rows_all if str(r.get("category", "")).strip() == cat]

        self.roster = {}
        self.regions = {}
        for r in self.roster_rows_filtered:
            bib = str(r.get("num", "")).strip()
            if not bib:
                continue
            name = str(r.get("name", "")).strip()
            reg = str(r.get("region", "")).strip()
            self.roster[bib] = name
            self.regions[bib] = reg
            try:
                k = str(int(float(bib)))
                self.roster[k] = name
                self.regions[k] = reg
            except Exception:
                pass

    def on_category_changed(self, category: str):
        self.selected_category = (category or "").strip()
        self._apply_category_filter()
        self.roster_tab.refresh_table()
        self.sprint_tab.refresh()
        self.keirin_tab.refresh()
        self.scratch_tab.refresh()
        self.tempo_tab.refresh()
        self.madison_tab.refresh()
        self.elim_tab.refresh()
        self.points_tab.refresh()
        self._notify_live_badges()

    def _register_neutral_button(self, b: QPushButton):
        self.neutral_buttons.append(b)
        b.blockSignals(True)
        b.setChecked(self.neutral_state)
        b.blockSignals(False)

    def on_neutral_toggled(self, on: bool):
        self.neutral_state = bool(on)
        for b in self.neutral_buttons:
            if b.isChecked() != self.neutral_state:
                b.blockSignals(True)
                b.setChecked(self.neutral_state)
                b.blockSignals(False)
        self.overlay_srv.broadcast({
            "app": "races",
            "type": "neutral",
            "visible": self.neutral_state,
            "ui_settings": self.get_ui_settings(),
        })

    def closeEvent(self, event):
        for race in list(self._auto_hide_timers.keys()):
            self._clear_auto_hide_timer(race)
        try:
            self.overlay_srv.stop()
        finally:
            event.accept()
        try:
            self.qsrv.stop()
        except Exception:
            pass

    def get_roster(self) -> Dict[str, str]:
        return self.roster

    def get_overlay_url(self) -> str:
        return self.overlay_srv.url

    def _broadcast_ui_settings(self):
        self.overlay_srv.broadcast({
            "app": "races",
            "type": "ui_settings",
            "ui_settings": self.get_ui_settings(),
        })

    def request_overlay_snapshot(self):
        self.overlay_srv.broadcast({
            "app": "races",
            "type": "ui_action",
            "action": "snapshot",
        })

    def _clear_auto_hide_timer(self, race: str):
        t = self._auto_hide_timers.pop(race, None)
        if t is not None:
            t.stop()
            t.deleteLater()

    def _start_auto_hide_timer(self, race: str, seconds: int):
        self._clear_auto_hide_timer(race)
        sec = max(0, int(seconds or 0))
        if sec <= 0:
            return

        t = QTimer(self)
        t.setSingleShot(True)
        t.timeout.connect(lambda r=race: self.overlay_hide(r))
        t.start(sec * 1000)
        self._auto_hide_timers[race] = t

    def overlay_show(self, race: str, payload: dict, auto_hide_seconds: Optional[int] = None,
                     record_history: bool = True, validate_ambiguity: bool = True):
        if validate_ambiguity and self._warn_if_ambiguous_in_all(race, payload):
            return

        msg = {"app": "races", "type": "race_update", "race": race, "visible": True, "payload": payload}
        msg["ui_settings"] = self.get_ui_settings()
        msg["category"] = self.selected_category
        msg["auto_hide_seconds"] = int(auto_hide_seconds) if auto_hide_seconds is not None else None
        self.overlay_srv.broadcast(msg)
        self.live_overlay_state[race] = {
            "visible": True,
            "payload_fp": self._payload_fp(payload),
        }

        if auto_hide_seconds is not None:
            self._start_auto_hide_timer(race, int(auto_hide_seconds))
        else:
            self._clear_auto_hide_timer(race)

        # В Quantum отправляем только по "Показать"
        self.quantum_on_show(race, payload)

        if record_history:
            self._record_action(race, payload, auto_hide_seconds)
        self._notify_live_badges()

    def overlay_hide(self, race: str):
        self._clear_auto_hide_timer(race)
        msg = {
            "app": "races",
            "type": "race_hide",
            "race": race,
            "visible": False,
            "payload": {},
            "ui_settings": self.get_ui_settings(),
        }
        self.overlay_srv.broadcast(msg)
        self.live_overlay_state[race] = {
            "visible": False,
            "payload_fp": "",
        }
        self._notify_live_badges()
        # В Quantum hide не влияет

    def _q_set_run(self, run_name: str, athletes: Dict[str, dict], order: List[str], append: bool = False):
        if not order:
            return

        if append and run_name in self.q_runs:
            cur = self.q_runs.get(run_name, {})
            cur_ath = cur.get("athletes", {}) if isinstance(cur.get("athletes"), dict) else {}
            cur_order = cur.get("bib_order", []) if isinstance(cur.get("bib_order"), list) else []

            for bib in order:
                if bib not in cur_order:
                    cur_order.append(bib)
                cur_ath[bib] = athletes[bib]

            self.q_runs[run_name] = {"athletes": cur_ath, "bib_order": cur_order}
        else:
            self.q_runs[run_name] = {"athletes": athletes, "bib_order": order}

    def _q_drop_prefix(self, prefix: str):
        for k in list(self.q_runs.keys()):
            if k.startswith(prefix):
                self.q_runs.pop(k, None)

    def quantum_on_show(self, race: str, payload: dict):
        r = (race or "").strip().lower()

        # СПРИНТ: туры -> splits (S1/S2/S3), итог побед -> finish
        if r == "sprint":
            winners = payload.get("winners", [])
            a = payload.get("a", {}) or {}
            b = payload.get("b", {}) or {}

            def build_side(side: str, data: dict):
                bib = str(data.get("num", "")).strip()
                name = str(data.get("name", "")).strip()
                if not bib:
                    return None

                splits = {}
                has_any = False
                wins = 0

                for i, w in enumerate(winners, start=1):
                    key = str(i)
                    if w in ("a", "b"):
                        has_any = True
                        v = 1 if w == side else 0
                        splits[key] = v
                        wins += v
                    else:
                        splits[key] = None

                finish = float(wins) if has_any else None
                return bib, self._q_athlete(name=name, splits=splits, finish=finish)

            athletes = {}
            order = []

            res_a = build_side("a", a)
            res_b = build_side("b", b)

            if res_a:
                bib, ath = res_a
                athletes[bib] = ath
                order.append(bib)
            if res_b:
                bib, ath = res_b
                athletes[bib] = ath
                order.append(bib)

            self._q_set_run("СПРИНТ", athletes, order, append=False)
            self.push_quantum_state()
            return

        # КЕЙРИН / СКРЕТЧ: список участников
        if r in ("keirin", "scratch"):
            rows = payload.get("rows", []) or []
            rows = sorted(rows, key=lambda x: int(x.get("pos", 0) or 0))

            athletes = {}
            order = []
            for row in rows:
                bib = str(row.get("num", "")).strip()
                if not bib:
                    continue
                name = str(row.get("name", "")).strip()
                athletes[bib] = self._q_athlete(name=name)
                order.append(bib)

            run_name = "КЕЙРИН" if r == "keirin" else "СКРЕТЧ"
            self._q_set_run(run_name, athletes, order, append=False)
            self.push_quantum_state()
            return

        # ТЕМПО: добавляем (не перезаписываем)
        if r == "tempo":
            bib = str(payload.get("num", "")).strip()
            if bib in ("", "—", "-"):
                return
            name = str(payload.get("name", "")).strip()
            athletes = {bib: self._q_athlete(name=name)}
            self._q_set_run("ТЕМПО", athletes, [bib], append=True)
            self.push_quantum_state()
            return

        # ВЫБЫВАНИЕ: добавляем (не перезаписываем), статус -> finish (0/1/2/3)
        if r == "elimination":
            bib = str(payload.get("num", "")).strip()
            if bib in ("", "—", "-"):
                return
            name = str(payload.get("name", "")).strip()
            st = str(payload.get("status", "")).strip()

            st_map = {"out": 0, "p1": 1, "p2": 2, "p3": 3}
            finish = float(st_map.get(st)) if st in st_map else None

            athletes = {bib: self._q_athlete(name=name, finish=finish)}
            self._q_set_run("ВЫБЫВАНИЕ", athletes, [bib], append=True)
            self.push_quantum_state()
            return

        # ПО ОЧКАМ: sprint/leaders
        if r == "points":
            mode = str(payload.get("mode", "")).strip().lower()

            if mode == "sprint":
                finish_label = str(payload.get("finish_label", "")).strip()
                finish_no = str(payload.get("finish_no", "")).strip()

                # удаляем предыдущий "промежуточный финиш/финиш", чтобы не копились
                self._q_drop_prefix("ПО ОЧКАМ — Промежуточный финиш")
                self._q_drop_prefix("ПО ОЧКАМ — Финиш")

                if finish_label == "Финиш":
                    run_name = "ПО ОЧКАМ — Финиш"
                else:
                    run_name = f"ПО ОЧКАМ — {finish_label} {finish_no}".strip()

                rows = payload.get("finish_rows", []) or []
                rows = sorted(rows, key=lambda x: int(x.get("place", 0) or 0))

                athletes = {}
                order = []
                for row in rows:
                    bib = str(row.get("num", "")).strip()
                    if not bib:
                        continue
                    name = str(row.get("name", "")).strip()
                    pts = row.get("pts", None)
                    finish = float(pts) if pts is not None else None
                    athletes[bib] = self._q_athlete(name=name, finish=finish)
                    order.append(bib)

                self._q_set_run(run_name, athletes, order, append=False)
                self.push_quantum_state()
                return

            if mode == "leaders":
                leaders = payload.get("leaders", []) or []
                athletes = {}
                order = []
                for item in leaders:
                    bib = str(item.get("num", "")).strip()
                    if not bib:
                        continue
                    name = str(item.get("name", "")).strip()
                    pts = item.get("pts_total", None)
                    finish = float(pts) if pts is not None else None
                    athletes[bib] = self._q_athlete(name=name, finish=finish)
                    order.append(bib)

                self._q_set_run("ПО ОЧКАМ — лидеры", athletes, order, append=False)
                self.push_quantum_state()
                return

        # МЭДИСОН: sprint/leaders
        if r == "madison":
            mode = str(payload.get("mode", "")).strip().lower()

            if mode == "sprint":
                finish_label = str(payload.get("finish_label", "")).strip()
                finish_no = str(payload.get("finish_no", "")).strip()

                self._q_drop_prefix("МЭДИСОН — Промежуточный финиш")
                self._q_drop_prefix("МЭДИСОН — Финиш")

                if finish_label == "Финиш":
                    run_name = "МЭДИСОН — Финиш"
                else:
                    run_name = f"МЭДИСОН — {finish_label} {finish_no}".strip()

                rows = payload.get("finish_rows", []) or []
                rows = sorted(rows, key=lambda x: int(x.get("place", 0) or 0))

                athletes = {}
                order = []
                for row in rows:
                    bib = str(row.get("num", "")).strip()
                    if not bib:
                        continue
                    name = str(row.get("name", "")).strip()
                    pts = row.get("pts", None)
                    finish = float(pts) if pts is not None else None
                    athletes[bib] = self._q_athlete(name=name, finish=finish)
                    order.append(bib)

                self._q_set_run(run_name, athletes, order, append=False)
                self.push_quantum_state()
                return

            if mode == "leaders":
                leaders = payload.get("leaders", []) or []
                athletes = {}
                order = []
                for item in leaders:
                    bib = str(item.get("num", "")).strip()
                    if not bib:
                        continue
                    name = str(item.get("name", "")).strip()
                    pts = item.get("pts_total", None)
                    finish = float(pts) if pts is not None else None
                    athletes[bib] = self._q_athlete(name=name, finish=finish)
                    order.append(bib)

                self._q_set_run("МЭДИСОН — лидеры", athletes, order, append=False)
                self.push_quantum_state()
                return

    def _q_send(self):
        state = {"runs": self._q_runs}
        fp = json.dumps(state, ensure_ascii=False, separators=(",", ":"))
        if fp == self._last_q_fingerprint:
            return
        self._last_q_fingerprint = fp
        self.qsrv.broadcast_state(state)

    @staticmethod
    def _win_val(w: Optional[str], who: str) -> Optional[int]:
        if w is None:
            return None
        if w == who:
            return 1
        if w in ("a", "b"):
            return 0
        return None

    def _quantum_on_show(self, race: str, payload: dict):
        # ничего не трогаем при пустых данных — чтобы строки в квантуме не исчезали
        def set_run(run_name: str, athletes: Dict[str, dict], order: List[str]):
            if not order:
                return
            self._q_runs[run_name] = {"athletes": athletes, "bib_order": order}
            self._q_send()

        if race == "sprint":
            a = (payload.get("a") or {}).get("num", "").strip()
            b = (payload.get("b") or {}).get("num", "").strip()
            winners = payload.get("winners") or []
            w1 = winners[0] if len(winners) > 0 else None
            w2 = winners[1] if len(winners) > 1 else None
            w3 = winners[2] if len(winners) > 2 else None

            athletes = {}
            order = []

            if a:
                wa = (1 if w1 == "a" else 0 if w1 in ("a", "b") else None)
                wb = (1 if w2 == "a" else 0 if w2 in ("a", "b") else None)
                wc = (1 if w3 == "a" else 0 if w3 in ("a", "b") else None)
                wins_total = sum(1 for w in (w1, w2, w3) if w == "a")
                athletes[a] = self._q_athlete(
                    name=(payload.get("a") or {}).get("name", ""),
                    splits={"T1": wa, "T2": wb, "T3": wc},
                    finish=float(wins_total),
                )
                order.append(a)

            if b:
                wa = (1 if w1 == "b" else 0 if w1 in ("a", "b") else None)
                wb = (1 if w2 == "b" else 0 if w2 in ("a", "b") else None)
                wc = (1 if w3 == "b" else 0 if w3 in ("a", "b") else None)
                wins_total = sum(1 for w in (w1, w2, w3) if w == "b")
                athletes[b] = self._q_athlete(
                    name=(payload.get("b") or {}).get("name", ""),
                    splits={"T1": wa, "T2": wb, "T3": wc},
                    finish=float(wins_total),
                )
                order.append(b)

            set_run("СПРИНТ", athletes, order)
            return

        if race == "keirin":
            rows = payload.get("rows") or []
            athletes, order = {}, []
            for r in rows:
                bib = str((r or {}).get("num", "")).strip()
                if not bib:
                    continue
                athletes[bib] = self._q_athlete(name=str((r or {}).get("name", "")).strip())
                order.append(bib)
            set_run("КЕЙРИН", athletes, order)
            return

        if race == "scratch":
            rows = payload.get("rows") or []
            athletes, order = {}, []
            for r in rows:
                bib = str((r or {}).get("num", "")).strip()
                if not bib:
                    continue
                athletes[bib] = self._q_athlete(name=str((r or {}).get("name", "")).strip())
                order.append(bib)
            set_run("СКРЕТЧ", athletes, order)
            return

        if race == "tempo":
            bib = str(payload.get("num", "")).strip()
            if not bib or bib == "—":
                return
            athletes = {bib: self._q_athlete(name=str(payload.get("name", "")).strip())}
            set_run("ТЕМПО", athletes, [bib])
            return

        if race == "elimination":
            bib = str(payload.get("num", "")).strip()
            if not bib or bib == "—":
                return
            athletes = {bib: self._q_athlete(name=str(payload.get("name", "")).strip())}
            set_run("ВЫБЫВАНИЕ", athletes, [bib])
            return

        if race == "points":
            mode = payload.get("mode")
            finish_title = str(payload.get("finish_title", "")).strip()

            if mode == "sprint":
                fl = str(payload.get("finish_label", "")).strip()
                fn = str(payload.get("finish_no", "")).strip()
                run_name = f"ПО ОЧКАМ: {fl} {fn}".strip()

                athletes, order = {}, []
                for row in (payload.get("finish_rows") or []):
                    bib = str((row or {}).get("num", "")).strip()
                    if not bib:
                        continue
                    pts = float((row or {}).get("pts", 0) or 0)
                    tot = float(self.points_tab.points_total.get(bib, 0) or 0)
                    athletes[bib] = self._q_athlete(
                        name=str((row or {}).get("name", "")).strip(),
                        splits={"TOT": tot},
                        finish=pts,
                    )
                    order.append(bib)

                set_run(run_name, athletes, order)
                return

            if mode == "leaders":
                run_name = f"ПО ОЧКАМ: ЛИДЕРЫ ({finish_title})".strip() if finish_title else "ПО ОЧКАМ: ЛИДЕРЫ"
                athletes, order = {}, []
                for it in (payload.get("leaders") or []):
                    bib = str((it or {}).get("num", "")).strip()
                    if not bib:
                        continue
                    pts_total = float((it or {}).get("pts_total", 0) or 0)
                    athletes[bib] = self._q_athlete(
                        name=str((it or {}).get("name", "")).strip(),
                        splits={},
                        finish=pts_total,
                    )
                    order.append(bib)

                set_run(run_name, athletes, order)
                return

        if race == "madison":
            mode = payload.get("mode")
            finish_title = str(payload.get("finish_title", "")).strip()

            if mode == "sprint":
                fl = str(payload.get("finish_label", "")).strip()
                fn = str(payload.get("finish_no", "")).strip()
                run_name = f"МЭДИСОН: {fl} {fn}".strip()

                athletes, order = {}, []
                for row in (payload.get("finish_rows") or []):
                    bib = str((row or {}).get("num", "")).strip()
                    if not bib:
                        continue
                    pts = float((row or {}).get("pts", 0) or 0)
                    tot = float(self.madison_tab.points_total.get(bib, 0) or 0)
                    athletes[bib] = self._q_athlete(
                        name=str((row or {}).get("name", "")).strip(),
                        splits={"TOT": tot},
                        finish=pts,
                    )
                    order.append(bib)

                set_run(run_name, athletes, order)
                return

            if mode == "leaders":
                run_name = f"МЭДИСОН: ЛИДЕРЫ ({finish_title})".strip() if finish_title else "МЭДИСОН: ЛИДЕРЫ"
                athletes, order = {}, []
                for it in (payload.get("leaders") or []):
                    bib = str((it or {}).get("num", "")).strip()
                    if not bib:
                        continue
                    pts_total = float((it or {}).get("pts_total", 0) or 0)
                    athletes[bib] = self._q_athlete(
                        name=str((it or {}).get("name", "")).strip(),
                        splits={},
                        finish=pts_total,
                    )
                    order.append(bib)

                set_run(run_name, athletes, order)
                return

    def load_excel(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите Excel (1-й столбец: номер, 2-й = ФИО)",
            "",
            "Excel (*.xlsx *.xlsm *.xltx);;Все файлы (*.*)"
        )
        if not path:
            return
        try:
            roster, regions, _categories, rows_out = load_roster_xlsx(path)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось прочитать файл:\n{e}")
            return

        self.roster_all = roster
        self.roster_rows_all = rows_out
        self.roster_path = path
        self.regions_all = regions

        self.duplicate_numbers = {}
        for r in self.roster_rows_all:
            bib = str(r.get("num", "")).strip()
            if not bib:
                continue
            self.duplicate_numbers[bib] = int(self.duplicate_numbers.get(bib, 0)) + 1

        cats = self.get_categories()
        if self.selected_category and self.selected_category not in cats:
            self.selected_category = ""
        if not self.selected_category and cats:
            self.selected_category = cats[0]

        self._apply_category_filter()
        self.roster_tab.update_categories(cats, self.selected_category)
        self.roster_tab.set_file_info(path, len(self.roster_rows_all))
        self.history_tab.refresh_table()
        self.sprint_tab.refresh()
        self.keirin_tab.refresh()
        self.scratch_tab.refresh()
        self.tempo_tab.refresh()
        self.madison_tab.refresh()
        self.elim_tab.refresh()
        self.points_tab.refresh()

        if not self.roster_rows_all:
            QMessageBox.warning(self, "Пусто", "Данные не найдены. Формат: 1-й столбец = номер, 2-й = ФИО.")

    def _q_athlete(
            self,
            bib: str = "",
            name: str = "",
            splits: Optional[dict] = None,
            finish: Optional[float] = None
    ) -> dict:
        return {"name": (name or ""), "splits": (splits or {}), "finish": finish}

    def _quantum_publish(self, slot: str, run_key: str, athletes: Dict[str, dict], order: List[str]):
        if not run_key or not order:
            return

        old_key = self._q_slots.get(slot)
        if old_key and old_key != run_key:
            self.q_state["runs"].pop(old_key, None)

        self._q_slots[slot] = run_key
        self.q_state["runs"][run_key] = {"athletes": athletes, "bib_order": order}

        fp = json.dumps(self.q_state, ensure_ascii=False, separators=(",", ":"))
        if fp == self._q_state_fp:
            return
        self._q_state_fp = fp
        self.qsrv.broadcast_state(self.q_state)

    def _quantum_from_show(self, race: str, payload: dict):
        race = (race or "").strip().lower()
        payload = payload or {}

        def add_one(ath: Dict[str, dict], ords: List[str], bib: str, name: str):
            bib = (bib or "").strip()
            if not bib:
                return
            if bib in ath:
                return
            ath[bib] = self._q_athlete(bib, (name or "").strip())
            ords.append(bib)

        # СПРИНТ
        if race == "sprint":
            athletes, order = {}, []
            a = payload.get("a") or {}
            b = payload.get("b") or {}
            add_one(athletes, order, a.get("num", ""), a.get("name", ""))
            add_one(athletes, order, b.get("num", ""), b.get("name", ""))
            self._quantum_publish("sprint", "СПРИНТ", athletes, order)
            return

        # КЕЙРИН / СКРЕТЧ
        if race in ("keirin", "scratch"):
            athletes, order = {}, []

            for row in (payload.get("rows") or []):
                add_one(athletes, order, row.get("num", ""), row.get("name", ""))
            key = "КЕЙРИН" if race == "keirin" else "СКРЕТЧ"
            self._quantum_publish(race, key, athletes, order)
            return

        # ТЕМПО
        if race == "tempo":
            athletes, order = {}, []
            bib = str(payload.get("num", "")).strip()
            if bib == "—":
                bib = ""
            add_one(athletes, order, bib, payload.get("name", ""))
            self._quantum_publish("tempo", "ТЕМПО", athletes, order)
            return

        # ВЫБЫВАНИЕ
        if race == "elimination":
            athletes, order = {}, []
            bib = str(payload.get("num", "")).strip()
            if bib == "—":
                bib = ""
            add_one(athletes, order, bib, payload.get("name", ""))
            self._quantum_publish("elimination", "ВЫБЫВАНИЕ", athletes, order)
            return

        # ПО ОЧКАМ
        if race == "points":
            mode = (payload.get("mode") or "").strip().lower()
            if mode == "leaders":
                athletes, order = {}, []
                for row in (payload.get("leaders") or []):
                    add_one(athletes, order, row.get("num", ""), row.get("name", ""))
                self._quantum_publish("points_leaders", "ПО ОЧКАМ — лидеры", athletes, order)
                return
            if mode == "sprint":
                finish_label = str(payload.get("finish_label", "")).strip()
                finish_no = str(payload.get("finish_no", "")).strip()
                run_key = "ПО ОЧКАМ"
                if finish_label or finish_no:
                    run_key = f"ПО ОЧКАМ — {finish_label} {finish_no}".strip()

                athletes, order = {}, []
                for row in (payload.get("finish_rows") or []):
                    add_one(athletes, order, row.get("num", ""), row.get("name", ""))
                self._quantum_publish("points_sprint", run_key, athletes, order)
                return
            return

        # МЭДИСОН
        if race == "madison":
            mode = (payload.get("mode") or "").strip().lower()
            if mode == "leaders":
                athletes, order = {}, []
                for row in (payload.get("leaders") or []):
                    add_one(athletes, order, row.get("num", ""), row.get("name", ""))
                self._quantum_publish("madison_leaders", "МЭДИСОН — лидеры", athletes, order)
                return
            if mode == "sprint":
                finish_label = str(payload.get("finish_label", "")).strip()
                finish_no = str(payload.get("finish_no", "")).strip()
                run_key = "МЭДИСОН"
                if finish_label or finish_no:
                    run_key = f"МЭДИСОН — {finish_label} {finish_no}".strip()
                athletes, order = {}, []
                for row in (payload.get("finish_rows") or []):
                    add_one(athletes, order, row.get("num", ""), row.get("name", ""))
                self._quantum_publish("madison_sprint", run_key, athletes, order)
                return
            return

    def build_quantum_state(self) -> dict:
        return {"runs": self.q_runs}

    def push_quantum_state(self, state: Optional[dict] = None):
        if state is None:
            state = self.build_quantum_state()

        fp = json.dumps(state, ensure_ascii=False, separators=(",", ":"))
        if fp == self._last_q_fingerprint:
            return
        self._last_q_fingerprint = fp

        self.qsrv.broadcast_state(state)


def main():
    app = QApplication(sys.argv)
    app.setStyleSheet(APP_QSS)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
