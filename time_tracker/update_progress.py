"""UI de progression pour le téléchargement de mise à jour."""

from __future__ import annotations

import threading
import tkinter as tk
from tkinter import ttk

from time_tracker.logging_setup import get_logger
from time_tracker.theme import THEME, Theme, apply_ttk_theme, apply_window, dialog_header, font_ui
from time_tracker.updater import (
    UpdateAvailability,
    download_update,
    format_download_progress_label,
)


class UpdateDownloadDialog(tk.Toplevel):
    """Dialogue modal non fermable pendant le téléchargement."""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        remote_version: str,
        theme: Theme = THEME,
    ) -> None:
        super().__init__(parent)
        self.title("Téléchargement")
        self._theme = theme
        self._known_total = False
        apply_window(self, theme)
        apply_ttk_theme(ttk.Style(self), theme)
        self.resizable(False, False)
        if isinstance(parent, (tk.Tk, tk.Toplevel)):
            self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", lambda: None)

        dialog_header(self, "Téléchargement…")
        body = tk.Frame(self, bg=theme.bg, padx=18, pady=16)
        body.pack(fill="both", expand=True)
        tk.Label(
            body,
            text=f"Version {remote_version}",
            bg=theme.bg,
            fg=theme.muted,
            font=font_ui(9),
            anchor="w",
        ).pack(fill="x")
        self._status = tk.Label(
            body,
            text="Préparation…",
            bg=theme.bg,
            fg=theme.text,
            font=font_ui(9),
            anchor="w",
        )
        self._status.pack(fill="x", pady=(10, 8))
        self._bar = ttk.Progressbar(
            body,
            style="App.Horizontal.TProgressbar",
            mode="indeterminate",
            maximum=100,
            length=340,
        )
        self._bar.pack(fill="x")
        self._bar.start(12)
        self.geometry("400x180")
        self.update_idletasks()

    def set_progress(self, bytes_read: int, total: int | None) -> None:
        if not self.winfo_exists():
            return
        self._status.configure(text=format_download_progress_label(bytes_read, total))
        if total is not None and total > 0:
            if not self._known_total:
                self._known_total = True
                self._bar.stop()
                self._bar.configure(mode="determinate", maximum=100, value=0)
            pct = min(100, int((100 * bytes_read) / total))
            self._bar.configure(value=pct)
        elif not self._known_total and str(self._bar.cget("mode")) != "indeterminate":
            self._bar.configure(mode="indeterminate")
            self._bar.start(12)

    def close(self) -> None:
        try:
            self._bar.stop()
        except tk.TclError:
            pass
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()


def download_update_with_progress_dialog(
    availability: UpdateAvailability,
    *,
    parent: tk.Misc | None = None,
) -> str | None:
    """Télécharge avec barre de progression.

    Si ``parent`` est None, crée une root Tk temporaire (démarrage frozen).
    Sinon, dialogue modal bloquant sur le parent (``wait_window``).
    """
    logger = get_logger()
    own_root: tk.Tk | None = None
    if parent is None:
        own_root = tk.Tk()
        own_root.withdraw()
        apply_window(own_root)
        host: tk.Misc = own_root
    else:
        host = parent

    dialog = UpdateDownloadDialog(host, remote_version=availability.remote_version)
    result: dict[str, str | None] = {"dest": None}
    done = threading.Event()

    def on_progress(bytes_read: int, total: int | None) -> None:
        try:
            host.after(0, dialog.set_progress, bytes_read, total)
        except tk.TclError:
            return

    def _finish() -> None:
        dialog.close()
        done.set()
        if own_root is not None:
            own_root.quit()

    def worker() -> None:
        try:
            result["dest"] = download_update(availability, on_progress=on_progress)
        except Exception as exc:
            logger.warning("update.download_ui_failed reason=%s", type(exc).__name__)
            result["dest"] = None
        finally:
            try:
                host.after(0, _finish)
            except tk.TclError:
                done.set()

    threading.Thread(target=worker, daemon=True).start()
    if own_root is not None:
        own_root.mainloop()
        try:
            own_root.destroy()
        except tk.TclError:
            pass
        return result["dest"]

    dialog.wait_window()
    done.wait(timeout=1.0)
    return result["dest"]
