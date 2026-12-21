import os
import logging
import threading
from pathlib import Path
from typing import Callable, Optional
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler, FileSystemEvent

logger = logging.getLogger(__name__)

IGNORE_PREFIXES = ('~$', '.', 'desktop', 'thumbs')
IGNORE_SUFFIXES = ('.tmp', '.gdoc', '.gsheet', '.gdraw', '.ini', '.db', '.lnk', '.crdownload')
SUPPORTED_A = ('.pdf', '.docx', '.doc')
SUPPORTED_B = ('.pdf',)
SUPPORTED_SK = ('.pdf',)


def _should_ignore(path):
    name = os.path.basename(path).lower()
    return (
        any(name.startswith(p) for p in IGNORE_PREFIXES) or
        any(name.endswith(s) for s in IGNORE_SUFFIXES)
    )


class _DebounceHandler(FileSystemEventHandler):

    def __init__(self, folder_type, callback, debounce_seconds=3.0):
        super().__init__()
        self.folder_type = folder_type
        self.callback = callback
        self.debounce_seconds = debounce_seconds
        self._timers = {}
        self._lock = threading.Lock()

    def _accept(self, path):
        if _should_ignore(path):
            return False
        ext = Path(path).suffix.lower()
        if self.folder_type == 'A' and ext not in SUPPORTED_A:
            return False
        if self.folder_type == 'B' and ext not in SUPPORTED_B:
            return False
        if self.folder_type == 'SK' and ext not in SUPPORTED_SK:
            return False
        return True

    def _schedule(self, path, event_type):
        if not self._accept(path):
            return
        with self._lock:
            existing = self._timers.get(path)
            if existing:
                existing.cancel()
            t = threading.Timer(self.debounce_seconds, self._fire, args=[path, event_type])
            self._timers[path] = t
            t.start()

    def _fire(self, path, event_type):
        with self._lock:
            self._timers.pop(path, None)
        if event_type != 'deleted' and not os.path.exists(path):
            return
        try:
            self.callback(path, event_type, self.folder_type)
        except Exception as e:
            logger.error(f"Watcher callback error: {e}")

    def on_created(self, event):
        if not event.is_directory:
            self._schedule(event.src_path, 'created')

    def on_modified(self, event):
        if not event.is_directory:
            self._schedule(event.src_path, 'modified')

    def on_moved(self, event):
        if not event.is_directory:
            self._schedule(event.dest_path, 'moved')

    def on_deleted(self, event):
        if not event.is_directory:
            if not self._accept(event.src_path):
                return
            with self._lock:
                t = self._timers.pop(event.src_path, None)
                if t:
                    t.cancel()
            self.callback(event.src_path, 'deleted', self.folder_type)

    def cancel_all(self):
        with self._lock:
            for t in self._timers.values():
                t.cancel()
            self._timers.clear()


class FolderWatcher:

    def __init__(self, config, callback):
        self.config = config
        self.callback = callback
        self._observer = None
        self._handler_a = None
        self._handler_b = None
        self._handler_sk = None
        self._poll_stop = threading.Event()
        self._poll_thread = None
        self._running = False

    @property
    def is_running(self):
        return self._running

    def start(self):
        folder_a = self.config.get('folder_a', '').strip()
        folder_b = self.config.get('folder_b', '').strip()
        folder_sk = self.config.get('folder_sk', '').strip()
        debounce = float(self.config.get('debounce_seconds', 3))

        has_ab = folder_a and folder_b and os.path.isdir(folder_a) and os.path.isdir(folder_b)
        has_sk = folder_sk and os.path.isdir(folder_sk)

        if not has_ab and not has_sk:
            return False, "Belum ada folder yang dikonfigurasi (Folder A/B atau Folder SK)"

        self._observer = Observer()
        watched = []

        if has_ab:
            self._handler_a = _DebounceHandler('A', self.callback, debounce)
            self._handler_b = _DebounceHandler('B', self.callback, debounce)
            self._observer.schedule(self._handler_a, folder_a, recursive=True)
            self._observer.schedule(self._handler_b, folder_b, recursive=False)
            watched.extend([f"A: {folder_a}", f"B: {folder_b}"])

        if has_sk:
            self._handler_sk = _DebounceHandler('SK', self.callback, debounce)
            self._observer.schedule(self._handler_sk, folder_sk, recursive=True)
            self._poll_stop.clear()
            self._poll_thread = threading.Thread(target=self._sk_poll_worker, daemon=True)
            self._poll_thread.start()
            watched.append(f"SK: {folder_sk} (watchdog+poll)")

        self._observer.start()
        self._running = True
        logger.info(f"Watcher aktif - {' | '.join(watched)}")
        return True, ""

    def _sk_poll_worker(self):
        import re
        while not self._poll_stop.is_set():
            if self._poll_stop.wait(3.0):
                break
            folder_sk = self.config.get('folder_sk', '').strip()
            if not folder_sk or not os.path.isdir(folder_sk):
                continue
            try:
                for f in os.listdir(folder_sk):
                    if not f.lower().endswith('.pdf'):
                        continue
                    if _should_ignore(f):
                        continue
                    stem = Path(f).stem
                    if re.match(r'^\d{18}_[A-Z]', stem):
                        continue
                    full_path = os.path.join(folder_sk, f)
                    if os.path.isfile(full_path) and self._handler_sk:
                        self._handler_sk._schedule(full_path, 'created')
            except Exception as e:
                logger.debug(f"Poll SK error: {e}")

    def stop(self):
        self._poll_stop.set()
        if self._poll_thread and self._poll_thread.is_alive():
            self._poll_thread.join(timeout=2)
        if self._handler_a:
            self._handler_a.cancel_all()
        if self._handler_b:
            self._handler_b.cancel_all()
        if self._handler_sk:
            self._handler_sk.cancel_all()
        if self._observer and self._running:
            self._observer.stop()
            self._observer.join(timeout=5)
        self._running = False
        logger.info("Watcher dihentikan")

    def restart_if_running(self, new_config=None):
        if new_config:
            self.config = new_config
        if self._running:
            self.stop()
            return self.start()
        return False, ""
