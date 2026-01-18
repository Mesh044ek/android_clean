# android_intent_picker.py
from __future__ import annotations

from typing import Callable, Optional

from kivy.logger import Logger
from kivy.utils import platform

REQUEST_CODE_XLSX = 42421


class AndroidIntentPicker:
    """
    Надёжный Android SAF picker через ACTION_OPEN_DOCUMENT.
    Возвращает строку URI вида content://...
    """

    def __init__(
        self,
        on_ok: Callable[[str], None],
        on_cancel: Optional[Callable[[], None]] = None,
        mime: str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ):
        self.on_ok = on_ok
        self.on_cancel = on_cancel
        self.mime = mime

        if platform != "android":
            raise RuntimeError("AndroidIntentPicker работает только на Android")

        from jnius import autoclass  # pylint: disable=import-error
        from android import activity  # pylint: disable=import-error

        self.activity = activity
        self.PythonActivity = autoclass("org.kivy.android.PythonActivity")
        self.Intent = autoclass("android.content.Intent")
        self.Activity = autoclass("android.app.Activity")
        self._bound = False

    def _ensure_bind(self):
        if self._bound:
            return
        self.activity.bind(on_activity_result=self._on_activity_result)
        self._bound = True

    def open_xlsx(self):
        from android.runnable import run_on_ui_thread  # pylint: disable=import-error
        from jnius import jarray, jstring  # pylint: disable=import-error

        self._ensure_bind()

        @run_on_ui_thread
        def _go():
            try:
                intent = self.Intent(self.Intent.ACTION_OPEN_DOCUMENT)
                intent.addCategory(self.Intent.CATEGORY_OPENABLE)
                # Лучше ставить */* + EXTRA_MIME_TYPES — так меньше "пустых" выборов на некоторых прошивках
                intent.setType("*/*")
                mime_types = jarray(jstring)([
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "application/octet-stream",
                ])
                intent.putExtra(self.Intent.EXTRA_MIME_TYPES, mime_types)
                intent.addFlags(self.Intent.FLAG_GRANT_READ_URI_PERMISSION)
                intent.addFlags(self.Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION)

                self.PythonActivity.mActivity.startActivityForResult(intent, REQUEST_CODE_XLSX)
                Logger.info("[PICKER] ACTION_OPEN_DOCUMENT launched")
            except Exception:
                Logger.exception("[PICKER] Failed to launch picker")
                if self.on_cancel:
                    self.on_cancel()

        _go()

    def _on_activity_result(self, requestCode, resultCode, intent):
        if requestCode != REQUEST_CODE_XLSX:
            return

        try:
            if resultCode != self.Activity.RESULT_OK or intent is None:
                Logger.info("[PICKER] Cancelled (RESULT not OK or intent None)")
                if self.on_cancel:
                    self.on_cancel()
                return

            uri = intent.getData()
            if uri is None:
                Logger.info("[PICKER] Cancelled (uri is None)")
                if self.on_cancel:
                    self.on_cancel()
                return

            uri_str = uri.toString()
            Logger.info(f"[PICKER] Selected uri={uri_str}")

            # Сохраняем долгосрочный доступ (persistable)
            try:
                flags = intent.getFlags()
                take_flags = flags & (self.Intent.FLAG_GRANT_READ_URI_PERMISSION | self.Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION)
                resolver = self.PythonActivity.mActivity.getContentResolver()
                resolver.takePersistableUriPermission(uri, take_flags)
                Logger.info("[PICKER] Persistable permission taken")
            except Exception:
                Logger.exception("[PICKER] Persistable permission failed (not fatal)")

            self.on_ok(uri_str)
        except Exception:
            Logger.exception("[PICKER] on_activity_result failed")
            if self.on_cancel:
                self.on_cancel()
