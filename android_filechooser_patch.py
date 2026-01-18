"""
Runtime patch for plyer's Android file chooser to handle modern SAF URIs.

Applies only on Android; silently ignored elsewhere.
"""

from __future__ import annotations

from kivy.logger import Logger

try:  # pragma: no cover - only available on device
    from plyer.platforms.android import filechooser as _fc_module
    from plyer.platforms.android.filechooser import AndroidFileChooser as _BaseChooser
    from jnius import JavaException  # type: ignore
except Exception:  # noqa: BLE001
    _fc_module = None
    _BaseChooser = None


if _fc_module and _BaseChooser:  # pragma: no cover - executed on Android
    Activity = _fc_module.Activity
    DocumentsContract = _fc_module.DocumentsContract
    ContentUris = _fc_module.ContentUris
    Uri = _fc_module.Uri
    Long = _fc_module.Long

    class SafeAndroidFileChooser(_BaseChooser):
        def _on_activity_result(self, request_code, result_code, data):
            if request_code != self.select_code:
                return
            if result_code != Activity.RESULT_OK:
                return

            selection = []
            try:
                clip = data.getClipData() if data else None
                if clip:
                    for idx in range(clip.getItemCount()):
                        uri = clip.getItemAt(idx).getUri()
                        resolved = self._resolve_uri(uri)
                        if resolved:
                            selection.append(resolved)
                else:
                    uri = data.getData() if data else None
                    if uri:
                        resolved = self._resolve_uri(uri)
                        if resolved:
                            selection.append(resolved)
            except Exception:  # noqa: BLE001
                Logger.exception("AndroidFileChooser: failed to handle selection")

            self.selection = selection
            self._handle_selection(selection)

        @staticmethod
        def _handle_downloads_documents(uri):
            downloads = [
                'content://downloads/public_downloads',
                'content://downloads/my_downloads',
                'content://downloads/all_downloads',
            ]

            file_id = DocumentsContract.getDocumentId(uri)
            if file_id and file_id.startswith("raw:"):
                # SAF grants access via the original URI; direct path may be blocked.
                return uri.toString()

            try:
                long_id = Long.valueOf(file_id)
            except Exception:  # noqa: BLE001
                # Some OEMs return non-numeric ids like "msf:40" — pass the URI back so plyer returns it.
                Logger.warning("AndroidFileChooser: unexpected downloads id %s", file_id)
                return uri.toString()

            try_uris = [
                ContentUris.withAppendedId(Uri.parse(down), long_id)
                for down in downloads
            ]

            path = None
            for down in try_uris:
                try:
                    path = SafeAndroidFileChooser._parse_content(
                        uri=down,
                        projection=['_data'],
                        selection=None,
                        selection_args=None,
                        sort_order=None,
                    )
                except JavaException:  # content provider mismatch
                    Logger.exception("AndroidFileChooser: downloads provider error")
                if path:
                    break

            if not path:
                for down in try_uris:
                    try:
                        path = SafeAndroidFileChooser._parse_content(
                            uri=down,
                            projection=None,
                            selection=None,
                            selection_args=None,
                            sort_order=None,
                            index_all=True,
                        )
                    except JavaException:
                        Logger.exception("AndroidFileChooser: downloads alt provider")
                    if path:
                        break

            return path or uri.toString()

    _fc_module.AndroidFileChooser = SafeAndroidFileChooser

    def _patched_instance():
        return SafeAndroidFileChooser()

    _fc_module.instance = _patched_instance
