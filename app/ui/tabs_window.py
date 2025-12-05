from __future__ import annotations

import os
import ctypes
import subprocess
import pythoncom
import win32con
import win32gui
from win32com.shell import shell, shellcon
from dataclasses import dataclass, field
from typing import Optional

from PySide6.QtCore import Qt, QMimeData, QUrl, QSize, QRect, QFileInfo, Signal, QPoint, QEventLoop
from PySide6.QtGui import QFont, QDragEnterEvent, QDropEvent, QPainter, QIcon, QDrag, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListView,
    QListWidgetItem,
    QMenu,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
    QFileIconProvider,
    QDialog,
    QDialogButtonBox,
    QLineEdit,
    QColorDialog,
    QFormLayout,
    QSlider,
)


@dataclass
class TabDefinition:
    """Definisce una scheda visibile all'utente."""

    title: str
    description: str
    accent: str
    area: Optional[QRect] = None
    opacity: float = 0.25  # 0.0-1.0 trasparenza pannello aperto
    items: list[str] = field(default_factory=list)


class TransparentTabsWindow(QWidget):
    """Finestra principale: colonna di linguette e gestione finestre pannelli."""

    def __init__(self) -> None:
        super().__init__()
        self._tab_buttons: list[QPushButton] = []
        self._panels: list[TabPanel] = []
        self._area_windows: list[Optional[AreaPanelWindow]] = []
        self._tabs_container_layout: Optional[QVBoxLayout] = None
        self._tabs_container_widget: Optional[QWidget] = None
        self._splitter: Optional[QSplitter] = None
        self._add_button: Optional[QPushButton] = None
        self._tab_counter = 1
        self._collapsed_width = 56
        self._panel_width = 320
        self._panel_height = 240
        self._accent_palette = ["#7cc7ff", "#c0ffee", "#f6b26b", "#b6d7a8", "#d5a6bd", "#ffe599"]
        self._tabs: list[TabDefinition] = []

        self._setup_window()
        self._build_layout()
        self._create_initial_desktop_tab()

    def _setup_window(self) -> None:
        self.setWindowTitle("Finestra Tabs Prototype")
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Tool)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.resize(self._collapsed_width + 8, 520)
        self._align_to_right()
        self._force_to_bottom()
        self.setStyleSheet(
            """
            QWidget { color: #0f1113; font-family: 'Segoe UI', sans-serif; }
            QPushButton#tabButton {
                background-color: rgba(240, 240, 240, 0.9);
                border: 2px solid rgba(0, 0, 0, 0.75);
                border-radius: 12px;
                padding: 6px;
                text-align: center;
                color: #0f1113;
                font-weight: 700;
                margin: 0;
            }
            QPushButton#tabButton:hover { background-color: rgba(255, 255, 255, 0.95); }
            QPushButton#tabButton:checked { border: 2px solid rgba(0, 0, 0, 0.9); }
            """
        )

    def _build_layout(self) -> None:
        outer_layout = QHBoxLayout(self)
        outer_layout.setContentsMargins(0, 0, 0, 0)
        outer_layout.setSpacing(0)

        self._tabs_container_layout = QVBoxLayout()
        self._tabs_container_layout.setSpacing(4)
        self._tabs_container_layout.setContentsMargins(0, 0, 0, 0)

        self._font = QFont()
        self._font.setPointSize(10)

        self._tabs_container_widget = QWidget()
        self._tabs_container_widget.setLayout(self._tabs_container_layout)
        self._tabs_container_widget.setFixedWidth(self._collapsed_width)
        self._tabs_container_widget.setStyleSheet("background-color: transparent;")
        outer_layout.addWidget(self._tabs_container_widget, 0, Qt.AlignRight | Qt.AlignTop)

        # Splitter inutilizzato per pannelli con area: resta vuoto ma mantiene allineamento
        self._splitter = QSplitter(Qt.Horizontal)
        self._splitter.setChildrenCollapsible(False)
        self._splitter.setEnabled(False)
        self._splitter.setHandleWidth(1)
        outer_layout.addWidget(self._splitter, 1)

        self._add_plus_button()

    def _create_panel(self, tab: TabDefinition) -> QFrame:
        panel = TabPanel(accent_color=tab.accent, opacity=tab.opacity)
        if tab.items:
            panel.add_paths(tab.items)
        panel.setMinimumWidth(self._panel_width)
        return panel

    def _create_initial_desktop_tab(self) -> None:
        desktop_tab = TabDefinition("Desktop", "Visualizza le icone correnti del desktop.", "#7cc7ff", items=[])
        self._add_tab(desktop_tab)
        self._update_width()

    def _add_tab(self, tab: TabDefinition) -> None:
        assert self._tabs_container_layout is not None
        button = DroppableTabButton(self._vertical_text(tab.title))
        button.setObjectName("tabButton")
        button.setCheckable(True)
        button.setFont(self._font)
        button.setMinimumSize(48, 100)
        button.setMaximumWidth(self._collapsed_width)
        button.setStyleSheet(self._tab_style(tab.accent, tab.opacity))
        button.setContextMenuPolicy(Qt.CustomContextMenu)
        index = len(self._tabs)
        button.clicked.connect(lambda checked=False, i=index: self._handle_tab_clicked(i))
        button.customContextMenuRequested.connect(lambda pos, i=index: self._open_preferences(i))
        button.paths_dropped.connect(lambda paths, i=index: self._handle_tab_drop(i, paths))

        insert_position = self._tabs_container_layout.indexOf(self._add_button) if self._add_button else 0
        if insert_position < 0:
            insert_position = 0
        self._tabs_container_layout.insertWidget(insert_position, button, 0, Qt.AlignHCenter | Qt.AlignTop)

        self._tab_buttons.append(button)
        self._tabs.append(tab)
        panel = self._create_panel(tab)
        panel.items_reordered.connect(lambda paths, i=index: self._update_tab_items(i, paths))
        panel.hide()
        self._panels.append(panel)
        self._area_windows.append(None)

    def _add_plus_button(self) -> None:
        assert self._tabs_container_layout is not None
        self._add_button = QPushButton("+")
        self._add_button.setObjectName("tabButton")
        self._add_button.setFixedSize(42, 42)
        self._add_button.setStyleSheet(
            """
            QPushButton#tabButton {
                background-color: rgba(255, 255, 255, 0.92);
                border: 1px solid rgba(0,0,0,0.55);
                border-radius: 10px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton#tabButton:hover { background-color: rgba(255,255,255,0.98); }
            """
        )
        self._add_button.clicked.connect(self._handle_add_tab)
        self._tabs_container_layout.insertWidget(0, self._add_button, 0, Qt.AlignHCenter | Qt.AlignTop)

    def _handle_add_tab(self) -> None:
        self._tab_counter += 1
        accent = self._accent_palette[(self._tab_counter - 1) % len(self._accent_palette)]
        tab = TabDefinition(f"Scheda {self._tab_counter}", "Nuova scheda vuota.", accent, items=[])
        self._add_tab(tab)

    def _vertical_text(self, text: str) -> str:
        return "\n".join(list(text))

    def _handle_tab_clicked(self, index: int) -> None:
        if not (0 <= index < len(self._panels)):
            return
        panel = self._panels[index]
        button = self._tab_buttons[index]
        if panel.isVisible() or (self._area_windows[index] and self._area_windows[index].isVisible()):
            self._close_tab(index)
            return
        self._open_tab(index)

    def _handle_tab_drop(self, index: int, paths: list[str]) -> None:
        """Gestisce il drop su una linguetta chiusa: salva gli item per quella scheda."""
        if not (0 <= index < len(self._tabs)):
            return
        tab = self._tabs[index]
        new_paths = [p for p in paths if p not in tab.items]
        tab.items.extend(new_paths)
        panel = self._panels[index]
        panel.add_paths(new_paths)

    def _update_tab_items(self, index: int, ordered_paths: list[str]) -> None:
        """Sincronizza la lista di file della scheda con l'ordine mostrato nel pannello."""
        if 0 <= index < len(self._tabs):
            self._tabs[index].items = list(ordered_paths)

    def _open_tab(self, index: int) -> None:
        panel = self._panels[index]
        button = self._tab_buttons[index]
        button.setChecked(True)
        button.hide()  # la linguetta sparisce mentre la scheda è aperta
        area = self._tabs[index].area
        if self._tabs[index].items:
            panel.add_paths(self._tabs[index].items)
        if area is not None:
            self._apply_area_if_single(index)
            return
        # nessuna area: crea finestra accanto al bordo destro
        area_win = self._area_windows[index] or AreaPanelWindow()
        self._area_windows[index] = area_win
        default_rect = QRect(self.x() - self._panel_width, self.y(), self._panel_width, self._panel_height)
        area_win.configure(
            panel=panel,
            title=self._tabs[index].title,
            accent=self._tabs[index].accent,
            rect=default_rect,
            opacity=self._tabs[index].opacity,
            on_close=lambda idx=index: self._close_tab(idx, from_window=True),
        )
        panel.show()
        area_win.show()
        area_win.raise_()
        area_win.force_to_bottom()
        area_win.force_to_bottom()

    def _close_tab(self, index: int, from_window: bool = False) -> None:
        panel = self._panels[index]
        button = self._tab_buttons[index]
        button.setChecked(False)
        button.show()
        area_win = self._area_windows[index] if index < len(self._area_windows) else None
        if area_win and not from_window:
            area_win.hide_panel(notify=False)
        panel.hide()
        self._align_to_right()

    def _update_width(self) -> None:
        # Solo colonna linguette; i pannelli con area vivono in finestre separate
        self.setFixedWidth(self._collapsed_width + 8)
        self._align_to_right()

    def _apply_area_if_single(self, index: int) -> None:
        """Mostra il pannello in una finestra separata posizionata sull'area preferita."""
        tab = self._tabs[index]
        if tab.area is None:
            return
        area = tab.area
        panel = self._panels[index]
        area_win = self._area_windows[index] or AreaPanelWindow()
        self._area_windows[index] = area_win
        # Fissa le dimensioni del pannello all'area definita
        panel.setMinimumSize(area.width(), area.height())
        panel.setMaximumSize(area.width(), area.height())
        area_win.configure(
            panel=panel,
            title=tab.title,
            accent=tab.accent,
            rect=area,
            opacity=tab.opacity,
            on_close=lambda idx=index: self._close_tab(idx, from_window=True),
        )
        panel.show()
        area_win.show()
        area_win.raise_()
        area_win.force_to_bottom()
        # Mantieni la colonna tab ancorata a destra
        self.setFixedWidth(self._collapsed_width + 8)
        self._align_to_right()

    def _align_to_right(self) -> None:
        screen_geo = self.screen().availableGeometry()
        x = screen_geo.right() - self.width()
        y = self.y() or screen_geo.height() // 4
        self.move(x, y)
        self._force_to_bottom()

    def _force_to_bottom(self) -> None:
        try:
            hwnd = int(self.winId())
            HWND_BOTTOM = 1
            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOACTIVATE = 0x0010
            ctypes.windll.user32.SetWindowPos(hwnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)
        except Exception:
            pass

    def _open_preferences(self, index: int) -> None:
        if not (0 <= index < len(self._tabs)):
            return
        tab = self._tabs[index]
        dialog = TabPreferencesDialog(self, tab)
        if dialog.exec() == QDialog.Accepted:
            tab.title = dialog.name or tab.title
            tab.accent = dialog.color
            tab.area = dialog.area or tab.area
            tab.opacity = dialog.opacity
            button = self._tab_buttons[index]
            button.setText(self._vertical_text(tab.title))
            button.setStyleSheet(self._tab_style(tab.accent, tab.opacity))
            panel = self._panels[index]
            panel.update_accent(tab.accent, tab.opacity)
            self._align_to_right()

    def _tab_style(self, accent: str, opacity: float = 0.25) -> str:
        color = QColor(accent)
        alpha = max(0.05, min(opacity, 1.0))
        fill = f"rgba({color.red()},{color.green()},{color.blue()},{int(alpha*255)})"
        border_alpha = min(1.0, alpha + 0.25)
        border = f"rgba({color.red()},{color.green()},{color.blue()},{int(border_alpha*255)})"
        hover_alpha = min(1.0, alpha + 0.15)
        hover = f"rgba({color.red()},{color.green()},{color.blue()},{int(hover_alpha*255)})"
        checked_alpha = min(1.0, alpha + 0.2)
        checked = f"rgba({color.red()},{color.green()},{color.blue()},{int(checked_alpha*255)})"
        return f"""
        QPushButton#tabButton {{
            background-color: {fill};
            border: 2px solid {border};
            border-radius: 12px;
            padding: 8px 6px;
            text-align: center;
            color: #0f1113;
            font-weight: 700;
        }}
        QPushButton#tabButton:hover {{ background-color: {hover}; }}
        QPushButton#tabButton:checked {{
            background-color: {checked};
            border: 2px solid {border};
        }}
        """


class TabPreferencesDialog(QDialog):
    """Dialog per modificare nome, colore e area della scheda."""

    def __init__(self, parent: QWidget, tab: TabDefinition) -> None:
        super().__init__(parent)
        self.setWindowTitle("Preferenze scheda")
        self._tab = tab
        self._color = QColor(tab.accent)
        self._area: Optional[QRect] = tab.area

        layout = QFormLayout(self)

        self._name_edit = QLineEdit(tab.title)
        self._color_button = QPushButton("Scegli colore")
        self._color_button.clicked.connect(self._choose_color)
        self._area_button = QPushButton("Definisci area sul desktop")
        self._area_button.clicked.connect(self._choose_area)
        self._opacity_slider = QSlider(Qt.Horizontal)
        self._opacity_slider.setRange(5, 100)
        self._opacity_slider.setValue(int(tab.opacity * 100))
        self._opacity_slider.setTickInterval(5)
        self._opacity_slider.setTickPosition(QSlider.TicksBelow)

        layout.addRow("Nome", self._name_edit)
        layout.addRow("Colore", self._color_button)
        layout.addRow("Posizione/area", self._area_button)
        layout.addRow("Trasparenza (%)", self._opacity_slider)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _choose_color(self) -> None:
        color = QColorDialog.getColor(self._color, self, "Seleziona colore")
        if color.isValid():
            self._color = color

    @property
    def name(self) -> str:
        return self._name_edit.text().strip()

    @property
    def color(self) -> str:
        return self._color.name()

    @property
    def area(self) -> Optional[QRect]:
        return self._area
    @property
    def opacity(self) -> float:
        return self._opacity_slider.value() / 100.0

    def _choose_area(self) -> None:
        existing: list[QRect] = []
        if isinstance(self.parent(), TransparentTabsWindow):
            for t in self.parent()._tabs:
                if t is not self._tab and t.area is not None:
                    existing.append(t.area)
        overlay = AreaSelectionOverlay(existing_areas=existing, parent=self.parent())
        rect = overlay.select_area()
        if rect:
            self._area = rect


class TabPanel(QFrame):
    """Pannello che accetta drag&drop di file/icone e li elenca."""
    items_reordered = Signal(list)

    def __init__(self, accent_color: str, opacity: float = 0.25) -> None:
        super().__init__()
        self.setObjectName("tabPanel")
        # i drop sono gestiti dalla lista interna
        self.setAcceptDrops(False)
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(8, 8, 8, 8)
        self._layout.setSpacing(6)
        self._paths: set[str] = set()

        self._list = IconListWidget()
        self._list.setStyleSheet(
            """
            QListWidget {
                background: rgba(255, 255, 255, 0.05);
                border: 1px dashed rgba(0, 0, 0, 0.3);
                color: #0f0f0f;
            }
            QListWidget::item { padding: 4px; }
            QListWidget::item:selected { background: rgba(0, 0, 0, 0.12); }
            """
        )
        self._list.setMinimumHeight(200)
        self._list.setViewMode(QListView.IconMode)
        self._list.setResizeMode(QListView.Adjust)
        self._list.setMovement(QListView.Static)
        self._list.setGridSize(QSize(72, 88))
        self._list.order_changed.connect(self._on_order_changed)

        self._layout.addWidget(self._list)
        self.update_accent(accent_color, opacity)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # type: ignore[override]
        if event.mimeData().hasUrls() or event.mimeData().hasFormat(IconListWidget.MIME_TYPE):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragEnterEvent) -> None:  # type: ignore[override]
        if event.mimeData().hasUrls() or event.mimeData().hasFormat(IconListWidget.MIME_TYPE):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:  # type: ignore[override]
        # Se il drag arriva da noi stessi ed è una mossa interna, lascia gestire a Qt
        if event.source() is self and self.dragDropMode() == QAbstractItemView.InternalMove:
            super().dropEvent(event)
            return

        md = event.mimeData()
        copy_action = bool(event.keyboardModifiers() & Qt.ShiftModifier)
        if md.hasFormat(IconListWidget.MIME_TYPE):
            data = bytes(md.data(IconListWidget.MIME_TYPE)).decode("utf-8")
            paths = [p for p in data.split("|") if p]
            self.add_paths(paths)
            event.setDropAction(Qt.CopyAction if copy_action else Qt.MoveAction)
            event.accept()
            return
        if md.hasUrls():
            paths: list[str] = []
            for url in md.urls():
                path = self._to_local_path(url)
                if path:
                    paths.append(path)
            if paths:
                self.add_paths(paths)
                event.acceptProposedAction()
            else:
                event.ignore()
            return
        event.ignore()

    @staticmethod
    def _to_local_path(url: QUrl) -> Optional[str]:
        if url.isLocalFile():
            return url.toLocalFile()
        return None

    def add_paths(self, paths: list[str]) -> None:
        for p in paths:
            self._list.add_path(p)
        self._on_order_changed()

    def update_accent(self, accent_color: str, opacity: float = 0.25) -> None:
        color = QColor(accent_color)
        alpha = max(0.0, min(opacity, 1.0))
        fill = f"rgba({color.red()},{color.green()},{color.blue()},{int(alpha*255)})"
        border_alpha = int(min(1.0, alpha + 0.25) * 255)
        border = f"rgba({color.red()},{color.green()},{color.blue()},{border_alpha})"
        self.setStyleSheet(
            f"""
            QFrame#tabPanel {{
                background-color: {fill};
                border: 1px solid {border};
                border-radius: 12px;
            }}
            """
        )

    def set_editable(self, editable: bool) -> None:
        if editable:
            self._list.setDragEnabled(True)
            self._list.setMovement(QListView.Free)
            self._list.setDragDropMode(QAbstractItemView.InternalMove)
        else:
            self._list.setDragEnabled(True)
            self._list.setMovement(QListView.Static)
            self._list.setDragDropMode(QAbstractItemView.DragDrop)

    def _on_order_changed(self, ordered_paths: list[str] | None = None) -> None:
        if ordered_paths is None:
            ordered_paths = [self._list.item(i).toolTip() for i in range(self._list.count())]
        self._paths = set(ordered_paths)
        self.items_reordered.emit(ordered_paths)


class AreaPanelWindow(QWidget):
    """Finestra separata per mostrare un pannello in posizione definita, con etichetta/chiudi."""

    def __init__(self) -> None:
        super().__init__(None, Qt.FramelessWindowHint | Qt.Tool)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self._container = QFrame(self)
        self._container.setFrameShape(QFrame.NoFrame)
        self._layout = QVBoxLayout(self._container)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self._layout.setSpacing(2)
        self._header = QLabel()
        self._header.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self._header.setStyleSheet("font-weight:700;")
        self._close = QPushButton("X")
        self._close.setFixedSize(24, 24)
        self._close.setStyleSheet(
            "QPushButton { border: 1px solid #000; border-radius: 6px; background: rgba(255,255,255,0.8); font-weight:700; padding:2px; }"
        )
        self._close.clicked.connect(lambda: self.hide_panel(notify=True))
        self._edit = QPushButton("#")
        self._edit.setCheckable(True)
        self._edit.setFixedSize(24, 24)
        self._edit.setStyleSheet(
            "QPushButton { border: 1px solid #000; border-radius: 6px; background: rgba(255,255,255,0.6); font-weight:700; padding:2px; }"
            "QPushButton:checked { background: rgba(0,120,215,0.6); color: #fff; }"
        )
        header_row = QHBoxLayout()
        header_row.setContentsMargins(6, 6, 6, 0)
        header_row.setSpacing(6)
        header_row.addWidget(self._header, 1, Qt.AlignLeft | Qt.AlignVCenter)
        header_row.addWidget(self._edit, 0, Qt.AlignRight | Qt.AlignTop)
        header_row.addWidget(self._close, 0, Qt.AlignRight | Qt.AlignTop)
        self._layout.addLayout(header_row)
        self._panel: Optional[TabPanel] = None
        self._on_close: Optional[callable] = None
        self._edit.clicked.connect(self._toggle_editable)

    def configure(self, panel: TabPanel, title: str, accent: str, rect: QRect, opacity: float = 0.25, on_close: Optional[callable] = None) -> None:
        if self._panel is not panel:
            if self._panel:
                self._panel.setParent(None)
            self._panel = panel
            self._layout.addWidget(panel)
        else:
            # assicurati che il pannello sia di nuovo figlio del container e presente nel layout
            panel.setParent(self._container)
            if self._layout.indexOf(panel) == -1:
                self._layout.addWidget(panel)
        self._on_close = on_close
        self._header.setText(title)
        self._header.show()
        # Trasparente con leggera tinta del colore di accento sul pannello; container trasparente
        if self._panel:
            self._panel.update_accent(accent, opacity)
            self._panel.set_editable(False)
        self._edit.setChecked(False)
        self._container.setStyleSheet("QFrame { background: rgba(0,0,0,0); border: none; }")

        # Calcola altezza disponibile per il pannello considerando l'header
        header_h = self._header.sizeHint().height() + 12
        content_h = max(0, rect.height() - header_h)
        content_w = rect.width()
        self.setGeometry(rect)
        if self._panel:
            self._panel.setMinimumSize(content_w, content_h)
            self._panel.setMaximumSize(content_w, content_h)
        self.force_to_bottom()

    def hide_panel(self, notify: bool = True) -> None:
        if self._panel:
            self._panel.hide()
        self.hide()
        if notify and self._on_close:
            self._on_close()

    def _toggle_editable(self, checked: bool) -> None:
        if self._panel:
            self._panel.set_editable(checked)

    def force_to_bottom(self) -> None:
        try:
            hwnd = int(self.winId())
            HWND_BOTTOM = 1
            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOACTIVATE = 0x0010
            ctypes.windll.user32.SetWindowPos(hwnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)
        except Exception:
            pass


class IconListWidget(QListWidget):
    """Lista di icone che supporta drag interno tra pannelli e copia con SHIFT."""

    MIME_TYPE = "application/x-finestra-paths"
    order_changed = Signal(list)

    def __init__(self) -> None:
        super().__init__()
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDragDropMode(QAbstractItemView.DragDrop)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setIconSize(QSize(48, 48))
        self.setUniformItemSizes(True)
        self._icon_provider = QFileIconProvider()
        self._paths: set[str] = set()
        self.itemDoubleClicked.connect(self._launch_item)

    def contextMenuEvent(self, event) -> None:  # type: ignore[override]
        item = self.itemAt(event.pos())
        if not item:
            return
        path = item.toolTip()
        if path:
            shown = self._show_shell_context_menu(path, event.globalPos())
            if shown:
                return
        # Fallback menu se il menu shell non è disponibile
        menu = QMenu(self)
        open_act = menu.addAction("Apri")
        reveal_act = menu.addAction("Mostra in Esplora File")
        props_act = menu.addAction("Proprietà")
        delete_act = menu.addAction("Sposta nel Cestino")
        action = menu.exec(event.globalPos())
        if action == open_act and path:
            self._launch_item(item)
        elif action == reveal_act and path:
            try:
                subprocess.run(["explorer", "/select,", path], check=False)
            except Exception:
                pass
        elif action == props_act and path:
            self._show_properties(path)
        elif action == delete_act and path:
            self._send_to_recycle_bin(path)

    def add_path(self, path: str) -> None:
        if path in self._paths:
            return
        self._paths.add(path)
        name = os.path.basename(path)
        item = QListWidgetItem(name)
        item.setToolTip(path)
        item.setIcon(self._icon_for_path(path))
        item.setTextAlignment(Qt.AlignHCenter)
        self.addItem(item)

    def add_paths(self, paths: list[str]) -> None:
        for p in paths:
            self.add_path(p)
        self.order_changed.emit([self.item(i).toolTip() for i in range(self.count())])

    def dropEvent(self, event) -> None:  # type: ignore[override]
        md = event.mimeData()
        copy_action = bool(event.keyboardModifiers() & Qt.ShiftModifier)
        # Riordino interno quando la modalit�� lo permette
        if event.source() is self and self.dragDropMode() == QAbstractItemView.InternalMove:
            super().dropEvent(event)
            self.order_changed.emit([self.item(i).toolTip() for i in range(self.count())])
            return

        paths: list[str] = []
        if md.hasFormat(self.MIME_TYPE):
            data = bytes(md.data(self.MIME_TYPE)).decode("utf-8")
            paths = [p for p in data.split("|") if p]
        elif md.hasUrls():
            for url in md.urls():
                if url.isLocalFile():
                    paths.append(url.toLocalFile())

        if paths:
            for p in paths:
                self.add_path(p)
            event.setDropAction(Qt.CopyAction if copy_action else Qt.MoveAction)
            event.accept()
            self.order_changed.emit([self.item(i).toolTip() for i in range(self.count())])
            return
        event.ignore()

    def mimeData(self, items) -> QMimeData:  # type: ignore[override]
        md = QMimeData()
        paths = [i.toolTip() for i in items if i.toolTip()]
        payload = "|".join(paths)
        md.setData(self.MIME_TYPE, payload.encode("utf-8"))
        return md

    def startDrag(self, supportedActions: Qt.DropActions) -> None:  # type: ignore[override]
        items = self.selectedItems()
        if not items:
            return
        md = self.mimeData(items)
        drag = QDrag(self)
        drag.setMimeData(md)
        if items[0].icon() and not items[0].icon().isNull():
            drag.setPixmap(items[0].icon().pixmap(self.iconSize()))
        drag.exec(supportedActions, Qt.MoveAction)

    def _icon_for_path(self, path: str) -> QIcon:
        return self._icon_provider.icon(QFileInfo(path))

    def _launch_item(self, item: QListWidgetItem) -> None:
        path = item.toolTip()
        if path:
            try:
                os.startfile(path)
            except Exception:
                pass

    def _show_properties(self, path: str) -> None:
        try:
            ctypes.windll.shell32.ShellExecuteW(None, "properties", path, None, None, 1)
        except Exception:
            pass

    def _send_to_recycle_bin(self, path: str) -> None:
        try:
            # SHFileOperationW per inviare al cestino
            from ctypes import wintypes

            class SHFILEOPSTRUCT(ctypes.Structure):
                _fields_ = [
                    ("hwnd", wintypes.HWND),
                    ("wFunc", wintypes.UINT),
                    ("pFrom", wintypes.LPCWSTR),
                    ("pTo", wintypes.LPCWSTR),
                    ("fFlags", wintypes.USHORT),
                    ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", ctypes.c_void_p),
                    ("lpszProgressTitle", wintypes.LPCWSTR),
                ]

            FO_DELETE = 3
            FOF_ALLOWUNDO = 0x0040
            FOF_NOCONFIRMATION = 0x0010

            op = SHFILEOPSTRUCT()
            op.hwnd = int(self.winId())
            op.wFunc = FO_DELETE
            op.pFrom = path + "\0"
            op.pTo = None
            op.fFlags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION
            ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
            # rimuovi dall'elenco se successo
            if not op.fAnyOperationsAborted:
                for i in range(self.count() - 1, -1, -1):
                    if self.item(i).toolTip() == path:
                        self.takeItem(i)
                        break
        except Exception:
            pass

    def _show_shell_context_menu(self, path: str, global_pos) -> bool:
        """Mostra il menu contestuale di Explorer per il file. Ritorna True se mostrato."""
        try:
            pythoncom.CoInitialize()
            pidl, _ = shell.SHParseDisplayName(path, 0)
            parent, relpidl = shell.SHBindToParent(pidl, shell.IID_IShellFolder)
            cm = parent.GetUIObjectOf(0, [relpidl], shell.IID_IContextMenu, 0)[0]

            menu = win32gui.CreatePopupMenu()
            cm.QueryContextMenu(menu, 0, 1, 0x7FFF, shellcon.CMF_NORMAL)

            cmd = win32gui.TrackPopupMenu(
                menu,
                win32con.TPM_RETURNCMD | win32con.TPM_RIGHTBUTTON,
                int(global_pos.x()),
                int(global_pos.y()),
                0,
                int(self.winId()),
                None,
            )
            if cmd:
                invoke = shellcon.CMINVOKECOMMANDINFOEX()
                invoke.cbSize = ctypes.sizeof(invoke)
                invoke.fMask = shellcon.CMIC_MASK_UNICODE
                invoke.hwnd = int(self.winId())
                invoke.lpVerb = cmd - 1
                invoke.lpVerbW = cmd - 1
                invoke.lpDirectory = None
                invoke.lpDirectoryW = None
                invoke.lpParameters = None
                invoke.lpParametersW = None
                invoke.nShow = win32con.SW_SHOWNORMAL
                cm.InvokeCommand(invoke, 0)
            return True
        except Exception:
            return False
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


class AreaSelectionOverlay(QWidget):
    """Overlay a schermo intero per selezionare un rettangolo sul desktop, evitando sovrapposizioni."""

    selection_made = Signal(QRect)

    def __init__(self, existing_areas: Optional[list[QRect]] = None, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent, Qt.Window | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.setWindowModality(Qt.ApplicationModal)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self._origin: Optional[QPoint] = None
        self._current_rect: Optional[QRect] = None
        self._done_rect: Optional[QRect] = None
        self._existing_areas = existing_areas or []
        self.showFullScreen()

    def select_area(self) -> Optional[QRect]:
        self.exec()
        return self._done_rect

    def exec(self) -> None:
        super().show()
        loop = QEventLoop()
        self.selection_made.connect(lambda rect: loop.quit())
        loop.exec()

    def mousePressEvent(self, event) -> None:  # type: ignore[override]
        self._origin = event.position().toPoint()
        self._current_rect = QRect(self._origin, QSize())
        self.update()

    def mouseMoveEvent(self, event) -> None:  # type: ignore[override]
        if self._origin is None:
            return
        self._current_rect = QRect(self._origin, event.position().toPoint()).normalized()
        self.update()

    def mouseReleaseEvent(self, event) -> None:  # type: ignore[override]
        if self._origin is None:
            return
        rect = QRect(self._origin, event.position().toPoint()).normalized()
        if any(rect.intersects(other) for other in self._existing_areas):
            self._current_rect = None
            self.update()
            return
        self._done_rect = rect
        self.selection_made.emit(self._done_rect)
        self.close()

    def paintEvent(self, event) -> None:  # type: ignore[override]
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor(0, 0, 0, 80))
        painter.setPen(QColor(255, 0, 0, 200))
        painter.setBrush(QColor(255, 0, 0, 60))
        for area in self._existing_areas:
            painter.drawRect(area)
        if self._current_rect:
            painter.setPen(QColor(255, 255, 255, 200))
            painter.setBrush(QColor(0, 120, 215, 80))
            painter.drawRect(self._current_rect)
class DroppableTabButton(QPushButton):
    """Linguetta che accetta drop di file e li inoltra alla scheda."""

    paths_dropped = Signal(list)

    def __init__(self, text: str) -> None:
        super().__init__(text)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event) -> None:  # type: ignore[override]
        if event.mimeData().hasUrls() or event.mimeData().hasFormat(IconListWidget.MIME_TYPE):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:  # type: ignore[override]
        md = event.mimeData()
        paths: list[str] = []
        if md.hasUrls():
            for url in md.urls():
                if url.isLocalFile():
                    paths.append(url.toLocalFile())
        elif md.hasFormat(IconListWidget.MIME_TYPE):
            data = bytes(md.data(IconListWidget.MIME_TYPE)).decode("utf-8")
            paths.extend([p for p in data.split("|") if p])
        if paths:
            self.paths_dropped.emit(paths)
            event.acceptProposedAction()
        else:
            event.ignore()
