# -*- coding: utf-8 -*-
"""
Car damage estimator — ANDROID-SAFE VERSION (SAF picker + stable Excel read)

Ключевые фиксы:
1) На Android НЕ используем plyer.filechooser (он часто отдаёт пустой selection).
   Вместо этого — Intent ACTION_OPEN_DOCUMENT (SAF), всегда возвращает content:// URI.
2) Копирование content:// → локальный файл через ContentResolver (без "нет доступа").
3) Persistable permission: takePersistableUriPermission принимает ТОЛЬКО READ/WRITE флаги.
4) Исправлен autoclass в open_xlsx (иначе NameError/краш).
5) SAF fallback: иногда uri приходит через ClipData, добавлена поддержка.
6) MIME-фильтр: только .xlsx (если .xls не поддерживается вашим парсером).
"""

from __future__ import annotations

import base64
import json
import os
import shutil
import tempfile
import threading
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

# ---------- ANDROID SAFE KIVY HOME ----------
try:
    android_private = os.environ.get("ANDROID_PRIVATE", ".")
    kivy_home = os.path.join(android_private, ".kivy")
    Path(kivy_home).mkdir(parents=True, exist_ok=True)
    os.environ["KIVY_HOME"] = kivy_home
except Exception:
    pass

from kivy.app import App
from kivy.clock import Clock
from kivy.logger import Logger
from kivy.metrics import dp
from kivy.storage.jsonstore import JsonStore
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.checkbox import CheckBox
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.scrollview import ScrollView
from kivy.uix.spinner import Spinner
from kivy.uix.togglebutton import ToggleButton
from kivy.utils import platform

from openpyxl import load_workbook

# ВАЖНО: модуль копирования content:// -> file (ваш)
from android_saf import copy_from_uri_to_file

# Твой виджет зон автомобиля
try:
    from ui.car_parts_image import CarPartsImage
except Exception:
    CarPartsImage = None

# Desktop fallback chooser (не используется на Android)
try:
    from plyer import filechooser
except Exception:
    filechooser = None

# На Android plyer отключаем жёстко, используем SAF
if platform == "android":
    filechooser = None


# ----------------- CONSTANTS -----------------

ASSETS_DIR = Path("assets")
DEFAULT_IMAGE_PATH = ASSETS_DIR / "car.png"
REGIONS_PATH = Path("data/parts_regions.json")

STORE_KEY = "price"
EP_STORE_KEY = "ep_checklist"

DEFAULT_LIMIT = 19000

_DEFAULT_IMAGE_PLACEHOLDER = (
    b"iVBORw0KGgoAAAANSUhEUgAAAA4AAAAOCAYAAAAfSC3RAAAAHElEQVQ4T2NkYGBgvH/6nwEIyKggGoaGhgYGABc0AgNL1Y+TAAAAAElFTkSuQmCC"
)

DEFAULT_EP_CHECKLIST: Dict[str, bool] = {
    "two_vehicles_only": True,
    "no_injured": True,
    "only_cars_damaged": True,
    "osago_both_valid": True,
    "has_disagreements": False,
    "has_photo_fixation": True,
}

EP_LABELS = {
    "two_vehicles_only": "В ДТП участвуют только 2 ТС",
    "no_injured": "Нет пострадавших",
    "only_cars_damaged": "Повреждены только автомобили",
    "osago_both_valid": "ОСАГО есть у обоих и данные корректны",
    "has_disagreements": "Есть разногласия по обстоятельствам/повреждениям",
    "has_photo_fixation": "Есть фотофиксация или оформление через приложение",
}

EP_LIMITS = {
    "no_disagreements_with_photo": 400000,
    "no_disagreements_without_photo": 100000,
    "disagreements_with_photo": 200000,
    "disagreements_without_photo": 0,
}

EP_REQUIRED_KEYS = [
    "two_vehicles_only",
    "no_injured",
    "only_cars_damaged",
    "osago_both_valid",
]

PART_TITLES = {
    "bumper": "Бампер",
    "hood": "Капот",
    "windshield": "Лобовое стекло",
    "front_fender": "Переднее крыло",
    "door": "Дверь",
    "rear_fender": "Заднее крыло",
}
PART_KEYS: List[str] = list(PART_TITLES.keys())


# ----------------- HELPERS -----------------

def format_rubles(value: float) -> str:
    return f"{int(value)}" if float(value).is_integer() else f"{value:.2f}".rstrip("0").rstrip(".")


def _normalize_header(value) -> str:
    if value in (None, ""):
        return ""
    return str(value).strip().lower().replace(" ", "_")


def _coerce_number(value) -> Optional[float]:
    if value in (None, ""):
        return None
    try:
        if isinstance(value, str):
            cleaned = value.replace(" ", "").replace(",", ".")
            return float(cleaned)
        return float(value)
    except Exception:
        return None


def ensure_default_image():
    if DEFAULT_IMAGE_PATH.exists():
        return
    DEFAULT_IMAGE_PATH.parent.mkdir(parents=True, exist_ok=True)
    DEFAULT_IMAGE_PATH.write_bytes(base64.b64decode(_DEFAULT_IMAGE_PLACEHOLDER))
    # NOTE: замените assets/car.png на реальное изображение автомобиля.


def ensure_regions_file():
    """
    Чтобы приложение не падало, если data/parts_regions.json отсутствует.
    """
    try:
        REGIONS_PATH.parent.mkdir(parents=True, exist_ok=True)
        if REGIONS_PATH.exists():
            return
        fallback = {k: [0.0, 0.0, 0.0, 0.0] for k in PART_KEYS}
        REGIONS_PATH.write_text(json.dumps(fallback, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        Logger.exception("[INIT] ensure_regions_file failed (not fatal)")


def load_prices_xlsx(path: Path) -> Tuple[Dict[str, float], Dict[str, str], Dict[str, float]]:
    """
    Формат прайса (лист "prices" или первый):
    - part_key
    - price_rub
    optional:
    - part_name_ru
    - qty
    """
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Поддерживаются только .xlsx файлы")

    try:
        workbook = load_workbook(filename=str(path), data_only=True, read_only=True)
    except Exception as exc:
        raise ValueError("Не удалось открыть .xlsx") from exc

    max_rows = 50000
    try:
        if not workbook.sheetnames:
            raise ValueError("В файле нет листов")
        sheet_name = next((name for name in workbook.sheetnames if name.lower() == "prices"), workbook.sheetnames[0])
        sheet = workbook[sheet_name]

        rows_iter = sheet.iter_rows(values_only=True)
        try:
            header_row = next(rows_iter)
        except StopIteration:
            raise ValueError("Лист с прайсом пуст")

        headers = [_normalize_header(cell) for cell in header_row]

        def find_idx(key: str) -> Optional[int]:
            return next((idx for idx, header in enumerate(headers) if header == key), None)

        part_idx = find_idx("part_key")
        price_idx = find_idx("price_rub")
        name_idx = find_idx("part_name_ru")
        qty_idx = find_idx("qty")

        if part_idx is None or price_idx is None:
            raise ValueError("Неверный формат прайса: нужны колонки part_key и price_rub")

        prices: Dict[str, float] = {}
        names: Dict[str, str] = {}
        qty_map: Dict[str, float] = {}

        for row_num, row in enumerate(rows_iter, start=2):
            if row_num > max_rows:
                raise ValueError("Слишком большой прайс (>50000 строк)")
            if not row:
                continue

            part_raw = row[part_idx] if part_idx < len(row) else None
            price_raw = row[price_idx] if price_idx < len(row) else None
            if part_raw in (None, ""):
                continue

            part_key = str(part_raw).strip().lower()
            if not part_key:
                continue

            price_value = _coerce_number(price_raw)
            if price_value is None:
                continue

            prices[part_key] = price_value

            if name_idx is not None and name_idx < len(row):
                name_val = row[name_idx]
                if name_val not in (None, ""):
                    names[part_key] = str(name_val).strip()

            if qty_idx is not None and qty_idx < len(row):
                candidate = _coerce_number(row[qty_idx])
                if candidate and candidate > 0:
                    qty_map[part_key] = candidate

        return prices, names, qty_map
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError("Ошибка чтения прайса") from exc
    finally:
        try:
            workbook.close()
        except Exception:
            pass

class AndroidSAF:
    """
    SAF picker: возвращает content:// URI.
    Копирование делаем отдельно через copy_to_file().
    """

    REQUEST_CODE = 42421

    def __init__(self):
        if platform != "android":
            raise RuntimeError("AndroidSAF только для Android")

        from jnius import autoclass  # type: ignore
        from android import activity  # type: ignore

        self.activity = activity
        self.Intent = autoclass("android.content.Intent")
        self.PythonActivity = autoclass("org.kivy.android.PythonActivity")
        self.Activity = autoclass("android.app.Activity")
        self.Uri = autoclass("android.net.Uri")
        self.OpenableColumns = autoclass("android.provider.OpenableColumns")
        self.ActivityNotFoundException = autoclass("android.content.ActivityNotFoundException")

        self._bound = False
        self._callback_ok: Optional[Callable[[str], None]] = None      # получит uri_str (content://...)
        self._callback_cancel: Optional[Callable[[], None]] = None

    def _reset_callbacks(self):
        self._callback_ok = None
        self._callback_cancel = None

    def bind_once(self):
        if self._bound:
            return
        self.activity.bind(on_activity_result=self._on_activity_result)
        self._bound = True

    def open_xlsx(self, on_ok: Callable[[str], None], on_cancel: Callable[[], None]):
        """
        Открывает системный проводник.
        on_ok получает content:// URI (строкой).
        """
        self.bind_once()
        self._callback_ok = on_ok
        self._callback_cancel = on_cancel

        from android.runnable import run_on_ui_thread  # type: ignore

        @run_on_ui_thread
        def _go():
            try:
                intent = self.Intent(self.Intent.ACTION_OPEN_DOCUMENT)
                intent.addCategory(self.Intent.CATEGORY_OPENABLE)

                intent.setType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

                intent.addFlags(self.Intent.FLAG_GRANT_READ_URI_PERMISSION)

                self.PythonActivity.mActivity.startActivityForResult(intent, self.REQUEST_CODE)
                Logger.info("[PRICE] SAF chooser started")

            except self.ActivityNotFoundException:
                Logger.exception("[SAF] No activity to handle OPEN_DOCUMENT")
                self._schedule_cancel()
            except Exception:
                Logger.exception("[SAF] Failed to launch picker")
                self._schedule_cancel()

        _go()

    def _schedule_cancel(self):
        from kivy.clock import Clock

        cb = self._callback_cancel

        def _call():
            try:
                if callable(cb):
                    cb()
            except Exception:
                Logger.exception("[PRICE] cancel callback failed")

        Clock.schedule_once(lambda *_: _call(), 0)
        self._reset_callbacks()

    def _schedule_ok(self, uri_value: str):
        from kivy.clock import Clock

        cb = self._callback_ok

        def _call():
            try:
                if callable(cb):
                    cb(uri_value)
            except Exception:
                Logger.exception("[PRICE] ok callback failed")

        Clock.schedule_once(lambda *_: _call(), 0)
        self._reset_callbacks()

    def _on_activity_result(self, requestCode, resultCode, intent):
        if requestCode != self.REQUEST_CODE:
            return

        try:
            if resultCode != self.Activity.RESULT_OK or intent is None:
                Logger.info("[PRICE] PICKER cancel (RESULT not OK or intent None)")
                self._schedule_cancel()
                return

            # uri может прийти через getData() или ClipData
            uri = intent.getData()
            if uri is None:
                try:
                    clip = intent.getClipData()
                    if clip and clip.getItemCount() > 0:
                        uri = clip.getItemAt(0).getUri()
                except Exception:
                    pass

            if uri is None:
                Logger.info("[PRICE] PICKER cancel (uri None)")
                self._schedule_cancel()
                return

            uri_str = uri.toString()
            Logger.info(f"[PRICE] PICKER uri={uri_str}")

            # ВАЖНО: возвращаем URI, а не локальный путь
            self._schedule_ok(uri_str)

        except Exception:
            Logger.exception("[SAF] on_activity_result failed")
            self._schedule_cancel()

    def get_display_name(self, uri_str: str) -> Optional[str]:
        try:
            resolver = self.PythonActivity.mActivity.getContentResolver()
            uri = self.Uri.parse(uri_str)
            cursor = resolver.query(uri, None, None, None, None)
            if cursor is None:
                return None
            name = None
            try:
                if cursor.moveToFirst():
                    idx = cursor.getColumnIndex(self.OpenableColumns.DISPLAY_NAME)
                    if idx >= 0:
                        name = cursor.getString(idx)
            finally:
                cursor.close()
            return name
        except Exception:
            Logger.exception("[SAF] get_display_name failed")
            return None

    def copy_to_file(self, uri_str: str, target: Path) -> Path:
        """
        content:// -> target (локально в user_data_dir)
        """
        target.parent.mkdir(parents=True, exist_ok=True)

        tmp_fd, tmp_path = tempfile.mkstemp(prefix="saf_tmp_", suffix=".xlsx", dir=str(target.parent))
        os.close(tmp_fd)
        tmp_file = Path(tmp_path)
        try:
            Logger.info(f"[PRICE] COPY -> {tmp_file}")
            copy_from_uri_to_file(uri_str, str(tmp_file))

            size_bytes = tmp_file.stat().st_size if tmp_file.exists() else 0
            Logger.info(f"[PRICE] SIZE after copy: {size_bytes}")
            if size_bytes <= 0:
                raise ValueError("Файл пуст или не скопирован")

            try:
                tmp_file.replace(target)
            except Exception:
                shutil.copy2(tmp_file, target)
            return target
        finally:
            if tmp_file.exists() and tmp_file != target:
                try:
                    tmp_file.unlink()
                except Exception:
                    pass


# ----------------- APP -----------------

class CarDamageApp(App):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)

        # price
        self.price_data: Dict[str, float] = {}
        self.price_names: Dict[str, str] = {}
        self.price_qty: Dict[str, float] = {}
        self.limit_value: int = DEFAULT_LIMIT
        self.selected_parts: Dict[str, float] = {}
        self.total_sum: float = 0.0
        self.price_path: Optional[Path] = None

        # ui refs
        self.car_widget: Optional[Any] = None
        self.sum_label: Optional[Label] = None
        self.limit_label: Optional[Label] = None
        self.detail_label: Optional[Label] = None
        self.message_label: Optional[Label] = None
        self.calibration_toggle: Optional[Button] = None
        self.calibration_spinner: Optional[Spinner] = None
        self.ep_button: Optional[Button] = None

        # storage
        self.store: Optional[JsonStore] = None
        self.zones_file: Optional[Path] = None

        # zones + calibration
        self.part_zones: Dict[str, List[float]] = {}
        self.calibration_enabled = False
        self.calibration_part = PART_KEYS[0]
        self.calibration_points: Dict[str, List[Tuple[float, float]]] = {k: [] for k in PART_KEYS}

        # europrotocol
        self.ep_checklist: Dict[str, bool] = dict(DEFAULT_EP_CHECKLIST)
        self.ep_popup: Optional[Popup] = None
        self.ep_result_popup: Optional[Popup] = None
        self.ep_checkboxes: Dict[str, CheckBox] = {}
        self.ep_toggles: Dict[str, Tuple[ToggleButton, ToggleButton]] = {}

        # loading
        self.loading_popup: Optional[Popup] = None
        self.loading_label: Optional[Label] = None

        # SAF
        self.saf: Optional[AndroidSAF] = None
        self._chooser_busy = False

    # ---------- core safe helpers ----------

    def run_bg(
        self,
        task_name: str,
        worker_fn: Callable[[], Any],
        on_ok: Callable[[Any], None],
        on_err: Callable[[Exception], None],
    ) -> None:
        def wrapper():
            try:
                res = worker_fn()
            except Exception as exc:
                Logger.exception(f"[BG] {task_name} failed")
                Clock.schedule_once(lambda *_: on_err(exc), 0)
                return
            Clock.schedule_once(lambda *_: on_ok(res), 0)

        threading.Thread(target=wrapper, daemon=True).start()

    def show_loading(self, text: str = "Загрузка..."):
        if self.loading_popup and self.loading_label:
            self.loading_label.text = text
            try:
                self.loading_popup.open()
            except Exception:
                pass
            return

        label = Label(text=text, halign="center", valign="middle")
        label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
        spinner = Spinner(text="", size_hint=(None, None), size=(dp(48), dp(48)), values=())
        box = BoxLayout(orientation="vertical", spacing=dp(12), padding=dp(16))
        box.add_widget(label)
        box.add_widget(spinner)

        popup = Popup(title="Загрузка", content=box, size_hint=(0.8, 0.25), auto_dismiss=False)
        self.loading_popup = popup
        self.loading_label = label
        popup.open()

    def hide_loading(self):
        if not self.loading_popup:
            return
        try:
            self.loading_popup.dismiss()
        except Exception:
            Logger.exception("[UI] Failed to dismiss loading popup")
        self.loading_popup = None
        self.loading_label = None

    def _set_message(self, text: str, error: bool = False):
        if not self.message_label:
            return
        self.message_label.text = text
        self.message_label.color = (1, 0.3, 0.3, 1) if error else (0.6, 0.9, 0.6, 1)

    def _show_error_popup(self, text: str):
        try:
            box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
            lbl = Label(text=text, halign="center", valign="middle")
            lbl.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            box.add_widget(lbl)
            btn = Button(text="Закрыть", size_hint_y=None, height=dp(40))
            popup = Popup(title="Ошибка", content=box, size_hint=(0.85, 0.35))
            btn.bind(on_release=lambda *_: popup.dismiss())
            box.add_widget(btn)
            popup.open()
        except Exception:
            Logger.exception("[UI] Failed to show error popup")

    def _human_part(self, part_key: str) -> str:
        return PART_TITLES.get(part_key, part_key.replace("_", " ").title())

    # ---------- build (anti "black screen") ----------

    def build(self):
        try:
            ensure_default_image()
            ensure_regions_file()

            # SAF init
            if platform == "android":
                try:
                    self.saf = AndroidSAF()
                except Exception:
                    self.saf = None
                    Logger.exception("[INIT] AndroidSAF init failed")

            # storage
            store_path = Path(self.user_data_dir) / "price_cache.json"
            store_path.parent.mkdir(parents=True, exist_ok=True)
            self.store = JsonStore(str(store_path))
            self.zones_file = Path(self.user_data_dir) / "zones.json"

            Logger.info(f"[APP] user_data_dir={self.user_data_dir}")
            Logger.info(f"[APP] zones_file={self.zones_file}")

            self._init_zones()

            root = BoxLayout(orientation="vertical", padding=(dp(12), dp(12)), spacing=dp(8))

            # top panel
            top_panel = BoxLayout(size_hint_y=None, height=dp(64), spacing=dp(12), padding=(dp(4), 0))

            btn_load = Button(text="Загрузить прайс (.xlsx)", size_hint=(None, 1), width=dp(220))
            btn_load.bind(on_release=lambda *_: self._on_load_price_pressed())
            top_panel.add_widget(btn_load)

            info_box = BoxLayout(orientation="vertical", size_hint=(1, 1), spacing=dp(4))
            self.sum_label = Label(text="Сумма: 0 ₽", halign="right", valign="middle")
            self.sum_label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            info_box.add_widget(self.sum_label)

            self.limit_label = Label(text=self._limit_text(), halign="right", valign="middle")
            self.limit_label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            info_box.add_widget(self.limit_label)

            top_panel.add_widget(info_box)
            root.add_widget(top_panel)

            # calibration panel
            calibration_panel = BoxLayout(orientation="vertical", size_hint_y=None, height=dp(120), spacing=dp(4))
            row1 = BoxLayout(spacing=dp(8))

            self.calibration_toggle = Button(text=self._calibration_button_text(), size_hint=(None, 1), width=dp(160))
            self.calibration_toggle.bind(on_release=lambda *_: self._toggle_calibration_mode())
            row1.add_widget(self.calibration_toggle)

            self.calibration_spinner = Spinner(text=self.calibration_part, values=PART_KEYS, size_hint=(None, 1), width=dp(160))
            self.calibration_spinner.bind(text=self._on_calibration_part_changed)
            row1.add_widget(self.calibration_spinner)

            btn_reset_points = Button(text="Сбросить текущую деталь")
            btn_reset_points.bind(on_release=lambda *_: self._reset_current_calibration())
            row1.add_widget(btn_reset_points)

            calibration_panel.add_widget(row1)

            row2 = BoxLayout(spacing=dp(8))
            btn_save_zones = Button(text="Сохранить зоны")
            btn_save_zones.bind(on_release=lambda *_: self._save_zones_to_file())
            row2.add_widget(btn_save_zones)

            btn_load_zones = Button(text="Загрузить зоны")
            btn_load_zones.bind(on_release=lambda *_: self._load_saved_zones(silent=False))
            row2.add_widget(btn_load_zones)

            btn_export_zones = Button(text="Экспорт зон")
            btn_export_zones.bind(on_release=lambda *_: self._export_zones())
            row2.add_widget(btn_export_zones)

            btn_import_zones = Button(text="Импорт зон")
            btn_import_zones.bind(on_release=lambda *_: self._import_zones())
            row2.add_widget(btn_import_zones)

            calibration_panel.add_widget(row2)
            root.add_widget(calibration_panel)

            # detail label
            self.detail_label = Label(text="Деталь: —", size_hint_y=None, height=dp(28), halign="left", valign="middle")
            self.detail_label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            root.add_widget(self.detail_label)

            # reset + EP
            reset_row = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(8))
            btn_reset_total = Button(text="Сброс", size_hint=(None, 1), width=dp(120))
            btn_reset_total.bind(on_release=lambda *_: self._reset_selection())
            reset_row.add_widget(btn_reset_total)

            self.ep_button = Button(text="Проверить ЕП", size_hint=(None, 1), width=dp(140))
            self.ep_button.bind(on_release=lambda *_: self._open_ep_popup())
            reset_row.add_widget(self.ep_button)
            reset_row.add_widget(Label())
            root.add_widget(reset_row)

            # message label
            self.message_label = Label(
                text="",
                size_hint_y=None,
                height=dp(24),
                halign="left",
                valign="middle",
                color=(1, 0.3, 0.3, 1),
            )
            self.message_label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            root.add_widget(self.message_label)

            # car widget (safe)
            if CarPartsImage is None:
                root.add_widget(Label(text="❌ Не найден ui/car_parts_image.py", halign="center"))
                self._set_message("CarPartsImage не загрузился — проверь структуру проекта", error=True)
            else:
                try:
                    self.car_widget = CarPartsImage(source=str(DEFAULT_IMAGE_PATH), regions_path=REGIONS_PATH)
                    self.car_widget.set_zones(self.part_zones)
                    self.car_widget.bind(on_part_select=self._on_part_tapped)
                    self.car_widget.bind(on_calibration_tap=self._on_calibration_tap)
                    root.add_widget(self.car_widget)
                except Exception:
                    Logger.exception("[UI] Failed to init CarPartsImage")
                    root.add_widget(Label(text="❌ Ошибка инициализации изображения (см. логи)", halign="center"))
                    self._set_message("Ошибка рендера (см. logcat)", error=True)

            # schedule autoloads
            Clock.schedule_once(lambda *_: self._load_ep_state(), 0)
            Clock.schedule_once(lambda *_: self._autoload_price(), 0)
            Clock.schedule_once(lambda *_: self._update_ep_button_state(), 0)

            return root

        except Exception:
            Logger.exception("[BUILD] Fatal build error -> fallback UI")
            box = BoxLayout(orientation="vertical", padding=dp(16), spacing=dp(10))
            box.add_widget(Label(text="❌ Ошибка запуска приложения", halign="center"))
            box.add_widget(Label(text="Открой logcat и пришли логи", halign="center"))
            return box

    # ---------- UI small ----------

    def _limit_text(self) -> str:
        return f"Лимит: {self.limit_value} ₽"

    def _update_sum_label(self):
        if self.sum_label:
            self.sum_label.text = f"Сумма: {format_rubles(self.total_sum)} ₽"
        self._update_ep_button_state()

    def _update_ep_button_state(self):
        if not self.ep_button:
            return
        has_price = bool(self.price_data)
        if not has_price:
            self.ep_button.disabled = True
            self.ep_button.text = "Проверить ЕП (нет прайса)"
            self.ep_button.opacity = 0.6
            return
        self.ep_button.disabled = False
        if self.total_sum <= 0:
            self.ep_button.text = "Проверить ЕП (сумма 0)"
            self.ep_button.opacity = 0.8
        else:
            self.ep_button.text = "Проверить ЕП"
            self.ep_button.opacity = 1.0

    def _reset_selection(self):
        self.selected_parts.clear()
        self.total_sum = 0.0
        if self.detail_label:
            self.detail_label.text = "Деталь: —"
        if self.car_widget:
            try:
                self.car_widget.set_active_part(None)
            except Exception:
                pass
        self._update_sum_label()

    # ---------- PART TAP ----------

    def _on_part_tapped(self, widget, part_key: str):
        display_name = self.price_names.get(part_key) or self._human_part(part_key)

        if part_key in self.selected_parts:
            amount = self.selected_parts.pop(part_key)
            self.total_sum = max(0.0, self.total_sum - amount)
            if self.detail_label:
                self.detail_label.text = f"Деталь: {display_name} — снята"
            if self.car_widget:
                self.car_widget.set_active_part(None)
            self._update_sum_label()
            return

        price_value = self.price_data.get(part_key)
        if price_value is None:
            if self.detail_label:
                self.detail_label.text = f"Деталь: {display_name} — нет в прайсе"
            if self.car_widget:
                self.car_widget.set_active_part(part_key)
            return

        qty = self.price_qty.get(part_key, 1.0) or 1.0
        amount = price_value * qty
        self.selected_parts[part_key] = amount
        self.total_sum += amount

        if self.detail_label:
            postfix = f"{format_rubles(price_value)} ₽"
            if qty != 1.0:
                postfix = f"{format_rubles(price_value)} ₽ × {qty:g}"
            self.detail_label.text = f"Деталь: {display_name} — {postfix}"

        if self.car_widget:
            self.car_widget.set_active_part(part_key)

        self._update_sum_label()

    # ---------- CALIBRATION ----------

    def _calibration_button_text(self) -> str:
        return f"Калибровка: {'ON' if self.calibration_enabled else 'OFF'}"

    def _toggle_calibration_mode(self):
        self.calibration_enabled = not self.calibration_enabled
        if self.calibration_toggle:
            self.calibration_toggle.text = self._calibration_button_text()
        if self.car_widget:
            self.car_widget.set_calibration_mode(self.calibration_enabled)
            if not self.calibration_enabled:
                self.car_widget.set_calibration_points([])
        self._set_message("Калибровка включена" if self.calibration_enabled else "Калибровка выключена")

    def _on_calibration_part_changed(self, spinner, value):
        self.calibration_part = value
        if self.calibration_enabled and self.car_widget:
            self.car_widget.set_calibration_points(self.calibration_points.get(value, []))
        self._set_message(f"Текущая деталь: {value}")

    def _reset_current_calibration(self):
        part = self.calibration_part
        self.calibration_points[part] = []
        if self.car_widget:
            self.car_widget.set_calibration_points([])
        self._set_message(f"Точки для {part} очищены")

    def _on_calibration_tap(self, widget, u: Optional[float], v_top: Optional[float]):
        if not self.calibration_enabled:
            return
        if u is None or v_top is None:
            self._set_message("Тап вне изображения", error=True)
            return

        part = self.calibration_part
        points = self.calibration_points.setdefault(part, [])
        if len(points) >= 4:
            points.clear()
        points.append((u, v_top))

        if self.car_widget:
            self.car_widget.set_calibration_points(points)

        self._set_message(f"Калибровка: {part} точка {len(points)}/4")

        if len(points) == 4:
            xs = [p[0] for p in points]
            ys = [p[1] for p in points]
            rect = [round(min(xs), 4), round(min(ys), 4), round(max(xs), 4), round(max(ys), 4)]
            self.part_zones[part] = rect

            if self.car_widget:
                self.car_widget.set_zones(self.part_zones)
                self.car_widget.show_calibration_rect(rect)

            self.calibration_points[part] = []
            if self.car_widget:
                self.car_widget.set_calibration_points([])

            self._save_zones_to_file(silent=True)

    # ---------- EXCEL IMPORT (MAIN FIX) ----------

    def _on_load_price_pressed(self):
        """
        Android: SAF picker (stable)
        Desktop: plyer chooser
        """
        if self._chooser_busy:
            Logger.info("[PRICE] Chooser already active, skipping")
            return
        self._chooser_busy = True

        if platform == "android":
            if self.saf:
                self._set_message("Открываю проводник...")
                Logger.info("[PRICE] Launching SAF chooser")
                from kivy.clock import Clock

                self.saf.open_xlsx(
                    on_ok=lambda uri: Clock.schedule_once(lambda *_: self._on_android_uri_selected(uri), 0),
                    on_cancel=lambda: Clock.schedule_once(lambda *_: self._on_android_cancelled(), 0),
                )
            else:
                self._chooser_busy = False
                self._set_message("SAF недоступен на устройстве", error=True)
            return

        # Desktop fallback
        self._open_desktop_filechooser()

    def _on_android_cancelled(self):
        self._chooser_busy = False
        self._set_message("Выбор отменён")

    def _on_android_uri_selected(self, uri_str: str):
        """
        Здесь НЕТ "selection пустой": SAF всегда даст uri или cancel.
        """
        self._chooser_busy = False
        try:
            display_name = self.saf.get_display_name(uri_str) if self.saf else None
            display_name = display_name or "prices.xlsx"

            if not display_name.lower().endswith(".xlsx"):
                self._set_message("Выберите .xlsx файл прайса", error=True)
                return

            Logger.info(f"[PRICE] PICKER -> uri={uri_str}, name={display_name}")
            self.show_loading("Копирование файла…")

            def worker():
                target = Path(self.user_data_dir) / "prices.xlsx"
                if not self.saf:
                    raise ValueError("SAF не инициализирован")
                Logger.info(f"[PRICE] COPY start -> {target}")
                self.saf.copy_to_file(uri_str, target)
                size_bytes = target.stat().st_size if target.exists() else 0
                if size_bytes <= 0:
                    raise ValueError("Файл пуст или не скопирован")
                Logger.info(f"[PRICE] SIZE ok: {size_bytes} bytes")
                Logger.info("[PRICE] OPENPYXL start")
                prices, names, qty_map = load_prices_xlsx(target)
                if not prices:
                    raise ValueError("В прайсе нет цен")
                Logger.info(f"[PRICE] OPENPYXL done positions={len(prices)}")
                Logger.info(f"[PRICE] DONE uri={uri_str}")
                return {
                    "path": target,
                    "display_name": display_name,
                    "prices": prices,
                    "names": names,
                    "qty_map": qty_map,
                    "size": size_bytes,
                }

            self.run_bg(
                "android_copy_and_load_price",
                worker_fn=worker,
                on_ok=lambda payload: self._on_price_loaded(payload, silent=False),
                on_err=lambda exc: self._on_price_failed(exc, silent=False),
            )
        except Exception as exc:
            Logger.exception("[PRICE] Android uri handler failed")
            self.hide_loading()
            message = str(exc) or "Ошибка выбора файла"
            self._set_message(message, error=True)
            self._show_error_popup(message)

    def _open_desktop_filechooser(self):
        try:
            if not filechooser:
                self._chooser_busy = False
                self._set_message("Файловый диалог недоступен", error=True)
                return

            def cb(selection):
                self._chooser_busy = False
                if isinstance(selection, str):
                    selection = [selection]
                if not selection:
                    self._set_message("Выбор отменён")
                    return
                p = Path(str(selection[0]).replace("file://", ""))
                if not p.exists():
                    self._set_message("Файл недоступен", error=True)
                    return
                if p.suffix.lower() != ".xlsx":
                    self._set_message("Выберите .xlsx файл прайса", error=True)
                    return
                self.show_loading("Загрузка прайса…")
                self.run_bg(
                    "desktop_load_price",
                    worker_fn=lambda: self._parse_price_file(p, p.name),
                    on_ok=lambda payload: self._on_price_loaded(payload, silent=False),
                    on_err=lambda exc: self._on_price_failed(exc, silent=False),
                )

            filechooser.open_file(title="Выбор прайса", filters=(("Excel files", "*.xlsx"),), on_selection=cb)
        except Exception:
            self._chooser_busy = False
            Logger.exception("[PRICE] Desktop chooser failed")
            self._set_message("Не удалось открыть проводник", error=True)

    def _parse_price_file(self, path: Path, display_name: Optional[str] = None):
        if not path or not path.exists():
            raise ValueError("Файл прайса недоступен")
        if path.suffix.lower() != ".xlsx":
            raise ValueError("Поддерживаются только .xlsx файлы")
        size_bytes = path.stat().st_size if path.exists() else 0
        Logger.info(f"[PRICE] Reading {path} ({size_bytes} bytes)")
        prices, names, qty_map = load_prices_xlsx(path)
        if not prices:
            raise ValueError("В прайсе нет цен")
        return {
            "path": path,
            "display_name": display_name or path.name,
            "prices": prices,
            "names": names,
            "qty_map": qty_map,
            "size": size_bytes,
        }

    def _on_price_loaded(self, payload: Dict[str, Any], silent: bool = False):
        self.hide_loading()
        if not payload:
            return

        path = payload.get("path")
        display_name = payload.get("display_name") or (path.name if path else "")
        prices = payload.get("prices") or {}
        names = payload.get("names") or {}
        qty_map = payload.get("qty_map") or {}
        size_bytes = payload.get("size")

        self.price_data = prices
        self.price_names = names
        self.price_qty = qty_map
        self.price_path = path
        self._reset_selection()

        if not silent:
            postfix = f"{len(prices)} позиций ({display_name})"
            if size_bytes is not None:
                postfix += f", {size_bytes} байт"
            self._set_message(f"Прайс загружен: {postfix}")

        if self.store and path:
            self.store.put(STORE_KEY, path=str(path))
        Logger.info(f"[PRICE] Loaded payload from {path} (positions={len(prices)}, size={size_bytes})")

    def _on_price_failed(self, exc: Exception, silent: bool = False):
        self.hide_loading()
        msg = "Не удалось прочитать прайс"
        if isinstance(exc, ValueError) and str(exc):
            msg = str(exc)
        Logger.error(f"[PRICE] Load failed: {exc}")
        if not silent:
            self._set_message(msg, error=True)
            self._show_error_popup(msg)

    def _autoload_price(self):
        if not self.store or not self.store.exists(STORE_KEY):
            return
        data = self.store.get(STORE_KEY)
        path_value = data.get("path")
        if not path_value:
            return
        candidate = Path(path_value)
        if not candidate.exists():
            return
        self.run_bg(
            "autoload_price",
            worker_fn=lambda: self._parse_price_file(candidate, candidate.name),
            on_ok=lambda payload: self._on_price_loaded(payload, silent=True),
            on_err=lambda exc: self._on_price_failed(exc, silent=True),
        )

    # ---------- EUROPROTOCOL ----------

    def _load_ep_state(self):
        if not self.store or not self.store.exists(EP_STORE_KEY):
            return
        data = self.store.get(EP_STORE_KEY)
        for key, default in DEFAULT_EP_CHECKLIST.items():
            self.ep_checklist[key] = bool(data.get(key, default))

    def _save_ep_state(self):
        if not self.store:
            return
        payload = {key: bool(self.ep_checklist.get(key, default)) for key, default in DEFAULT_EP_CHECKLIST.items()}
        self.store.put(EP_STORE_KEY, **payload)

    def _open_ep_popup(self):
        if not self.price_data:
            self._set_message("Сначала загрузите прайс для расчёта", error=True)
            return
        if self.total_sum <= 0:
            self._set_message("Сумма 0 ₽ — выберите повреждения", error=True)

        if self.ep_popup:
            self.ep_popup.dismiss()

        content = self._build_ep_popup_content()
        popup = Popup(title="Европротокол", content=content, size_hint=(0.9, 0.9))
        popup.bind(on_dismiss=lambda *_: self._on_ep_popup_closed())
        self.ep_popup = popup
        popup.open()

    def _on_ep_popup_closed(self):
        self.ep_popup = None
        self.ep_checkboxes.clear()
        self.ep_toggles.clear()

    def _build_ep_popup_content(self):
        self.ep_checkboxes.clear()
        self.ep_toggles.clear()

        box = BoxLayout(orientation="vertical", padding=(dp(12), dp(12)), spacing=dp(10))
        info = Label(
            text=f"Текущая сумма: {format_rubles(self.total_sum)} ₽",
            size_hint_y=None,
            height=dp(28),
            halign="left",
            valign="middle",
        )
        info.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
        box.add_widget(info)

        scroll = ScrollView(size_hint=(1, 1))
        inner = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))

        for key in EP_REQUIRED_KEYS:
            row = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(8))
            checkbox = CheckBox(size_hint=(None, None), size=(dp(24), dp(24)), active=bool(self.ep_checklist.get(key, True)))
            checkbox.bind(active=lambda widget, value, item=key: self._on_ep_checkbox_change(item, value))
            self.ep_checkboxes[key] = checkbox
            row.add_widget(checkbox)
            label = Label(text=EP_LABELS.get(key, key), halign="left", valign="middle")
            label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            row.add_widget(label)
            inner.add_widget(row)

        toggle_keys = ["has_disagreements", "has_photo_fixation"]
        for key in toggle_keys:
            row = BoxLayout(size_hint_y=None, height=dp(56), spacing=dp(8))
            label = Label(text=EP_LABELS.get(key, key), halign="left", valign="middle")
            label.bind(size=lambda lbl, *_: setattr(lbl, "text_size", (lbl.width, None)))
            row.add_widget(label)

            toggles_box = BoxLayout(size_hint=(None, 1), width=dp(180), spacing=dp(6))
            current_value = bool(self.ep_checklist.get(key, DEFAULT_EP_CHECKLIST.get(key, False)))

            yes_btn = ToggleButton(text="Да", group=f"ep_{key}", state="down" if current_value else "normal")
            no_btn = ToggleButton(text="Нет", group=f"ep_{key}", state="down" if not current_value else "normal")

            yes_btn.bind(on_state=lambda btn, state, item=key: self._on_ep_toggle_change(item, True) if state == "down" else None)
            no_btn.bind(on_state=lambda btn, state, item=key: self._on_ep_toggle_change(item, False) if state == "down" else None)

            toggles_box.add_widget(yes_btn)
            toggles_box.add_widget(no_btn)
            self.ep_toggles[key] = (yes_btn, no_btn)

            row.add_widget(toggles_box)
            inner.add_widget(row)

        scroll.add_widget(inner)
        box.add_widget(scroll)

        buttons = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        btn_submit = Button(text="Вывод")
        btn_submit.bind(on_release=lambda *_: self._on_ep_submit())
        buttons.add_widget(btn_submit)

        btn_reset = Button(text="Сбросить галочки")
        btn_reset.bind(on_release=lambda *_: self._reset_ep_checklist_ui())
        buttons.add_widget(btn_reset)

        btn_close = Button(text="Закрыть")
        btn_close.bind(on_release=lambda *_: self.ep_popup.dismiss() if self.ep_popup else None)
        buttons.add_widget(btn_close)

        box.add_widget(buttons)
        return box

    def _on_ep_checkbox_change(self, key: str, value: bool):
        self.ep_checklist[key] = bool(value)
        self._save_ep_state()

    def _on_ep_toggle_change(self, key: str, value: bool):
        self.ep_checklist[key] = value
        self._save_ep_state()

    def _reset_ep_checklist_ui(self):
        self.ep_checklist = dict(DEFAULT_EP_CHECKLIST)
        for key, checkbox in self.ep_checkboxes.items():
            checkbox.active = bool(self.ep_checklist.get(key, False))
        for key, (yes_btn, no_btn) in self.ep_toggles.items():
            v = bool(self.ep_checklist.get(key, False))
            yes_btn.state = "down" if v else "normal"
            no_btn.state = "down" if not v else "normal"
        self._save_ep_state()

    def _get_ep_limit_and_mode(self) -> Tuple[int, str]:
        has_disagreements = bool(self.ep_checklist.get("has_disagreements", False))
        has_photo = bool(self.ep_checklist.get("has_photo_fixation", False))
        if not has_disagreements and has_photo:
            return EP_LIMITS["no_disagreements_with_photo"], "без разногласий + фотофиксация"
        if not has_disagreements and not has_photo:
            return EP_LIMITS["no_disagreements_without_photo"], "без разногласий, без фотофиксации"
        if has_disagreements and has_photo:
            return EP_LIMITS["disagreements_with_photo"], "есть разногласия + фотофиксация"
        return EP_LIMITS["disagreements_without_photo"], "есть разногласия, без фотофиксации"

    def evaluate_europrotocol(self) -> Dict[str, Any]:
        total_value = float(self.total_sum)
        reasons: List[str] = []

        if total_value <= 0:
            return {"ok": False, "limit": 0, "total": total_value, "reasons": ["Не выбраны повреждения"], "mode": ""}

        for key in EP_REQUIRED_KEYS:
            if not bool(self.ep_checklist.get(key, False)):
                reasons.append(f"Не выполнено условие: {EP_LABELS.get(key, key)}")

        if reasons:
            return {"ok": False, "limit": 0, "total": total_value, "reasons": reasons, "mode": ""}

        limit_value, mode = self._get_ep_limit_and_mode()
        if limit_value <= 0:
            return {
                "ok": False,
                "limit": limit_value,
                "total": total_value,
                "reasons": ["При разногласиях без фотофиксации европротокол недоступен"],
                "mode": mode,
            }

        if total_value <= limit_value:
            return {"ok": True, "limit": limit_value, "total": total_value, "reasons": [], "mode": mode}

        return {
            "ok": False,
            "limit": limit_value,
            "total": total_value,
            "reasons": [f"Превышен лимит на {format_rubles(total_value - limit_value)} ₽"],
            "mode": mode,
        }

    def _on_ep_submit(self):
        result = self.evaluate_europrotocol()
        decision = "✅ можно" if result["ok"] else "❌ нельзя"
        summary = f"ЕП: {decision}, лимит {format_rubles(result['limit'])} ₽"
        self._set_message(summary, error=not result["ok"])
        self._show_ep_result_popup(result)

    def _show_ep_result_popup(self, result: Dict[str, Any]):
        if self.ep_result_popup:
            self.ep_result_popup.dismiss()

        box = BoxLayout(orientation="vertical", padding=(dp(12), dp(12)), spacing=dp(8))
        lines = [
            f"Сумма: {format_rubles(result['total'])} ₽",
            f"Лимит: {format_rubles(result['limit'])} ₽",
            f"Режим: {result.get('mode', '')}",
            f"Решение: {'✅ можно' if result['ok'] else '❌ нельзя'}",
        ]
        for line in lines:
            lbl = Label(text=line, halign="left", valign="middle", size_hint_y=None, height=dp(24))
            lbl.bind(size=lambda l, *_: setattr(l, "text_size", (l.width, None)))
            box.add_widget(lbl)

        if result.get("reasons"):
            reason_title = Label(text="Причины:", halign="left", valign="middle", size_hint_y=None, height=dp(24))
            reason_title.bind(size=lambda l, *_: setattr(l, "text_size", (l.width, None)))
            box.add_widget(reason_title)
            for reason in result["reasons"]:
                lbl = Label(text=f"• {reason}", halign="left", valign="middle", size_hint_y=None, height=dp(24))
                lbl.bind(size=lambda l, *_: setattr(l, "text_size", (l.width, None)))
                box.add_widget(lbl)

        btn_close = Button(text="Закрыть", size_hint_y=None, height=dp(40))
        btn_close.bind(on_release=lambda *_: self.ep_result_popup.dismiss() if self.ep_result_popup else None)
        box.add_widget(btn_close)

        popup = Popup(title="Результат ЕП", content=box, size_hint=(0.85, 0.7))
        popup.bind(on_dismiss=lambda *_: setattr(self, "ep_result_popup", None))
        self.ep_result_popup = popup
        popup.open()

    # ---------- ZONES persistence ----------

    def _read_zones_file(self, path: Path) -> Dict[str, List[float]]:
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return {key: [0.0, 0.0, 0.0, 0.0] for key in PART_KEYS}
        zones: Dict[str, List[float]] = {}
        for key in PART_KEYS:
            rect = data.get(key)
            if isinstance(rect, list) and len(rect) == 4:
                zones[key] = [float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3])]
        return zones or {key: [0.0, 0.0, 0.0, 0.0] for key in PART_KEYS}

    def _init_zones(self):
        self.part_zones = {}
        if self.zones_file and self._load_saved_zones(silent=True):
            return
        self.part_zones = self._read_zones_file(REGIONS_PATH)
        self._save_zones_to_file(silent=True)

    def _save_zones_to_file(self, silent: bool = False):
        if not self.zones_file:
            return
        try:
            self.zones_file.parent.mkdir(parents=True, exist_ok=True)
            self.zones_file.write_text(json.dumps(self.part_zones, ensure_ascii=False, indent=2), encoding="utf-8")
            if not silent:
                self._set_message("Зоны сохранены")
        except Exception:
            Logger.exception("[ZONES] Save zones error")
            self._set_message("Ошибка сохранения зон", error=True)

    def _load_saved_zones(self, silent: bool = True):
        if not self.zones_file or not self.zones_file.exists():
            return False
        try:
            data = json.loads(self.zones_file.read_text(encoding="utf-8"))
            for key in PART_KEYS:
                rect = data.get(key)
                if isinstance(rect, list) and len(rect) == 4:
                    self.part_zones[key] = [float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3])]
            if self.car_widget:
                self.car_widget.set_zones(self.part_zones)
            if not silent:
                self._set_message("Зоны загружены")
            return True
        except Exception:
            Logger.exception("[ZONES] Load zones error")
            if not silent:
                self._set_message("Ошибка загрузки зон", error=True)
            return False

    def _export_zones(self):
        self._save_zones_to_file(silent=True)
        self._set_message("Экспорт зон: добавь свою реализацию при необходимости")

    def _import_zones(self):
        self._set_message("Импорт зон: добавь свою реализацию при необходимости")


if __name__ == "__main__":
    CarDamageApp().run()
