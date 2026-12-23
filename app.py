# -*- coding: utf-8 -*-
"""食堂配送分析合并工具 v1.3.8-stable — 轻薄桌面外壳与 JS Bridge。"""
import datetime
import json
import os
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
import webview

from core.writer import merge_with_stats
from storage import StateStore

APP_VERSION = 'v1.3.8-stable'
ISSUES_URL = 'https://github.com/HHitCBW/CanteenMergeTool/issues'
ALLOWED_OPEN_SUFFIXES = {'.xlsx', '.xls'}


def is_safe_excel_path(path: str, xlsx_only: bool = False) -> bool:
    """安全白名单：只允许访问真实存在的 Excel 表格文件，阻止通过 JS 桥打开任意可执行文件。"""
    try:
        if not path:
            return False
        p = Path(path).resolve()
        if not p.is_file():
            return False
        sfx = p.suffix.lower()
        return sfx == '.xlsx' if xlsx_only else sfx in ALLOWED_OPEN_SUFFIXES
    except Exception:
        return False


def resource_path(rel: str) -> Path:
    base = Path(getattr(sys, '_MEIPASS', str(Path(__file__).parent)))
    return base / rel


class DesktopApi:
    """暴露给离线前端的轻量桥接接口（不包含业务逻辑与持久化细节）。"""

    def __init__(self, store: StateStore):
        self.window = None
        self.store = store
        self._merge_lock = threading.Lock()

    def get_init_state(self):
        snap = self.store.snapshot()
        snap['version'] = APP_VERSION
        return snap

    def save_ui_pref(self, theme: str, dark: bool):
        ok = self.store.save_ui_pref(theme, dark)
        return {'ok': ok, 'error': self.store.last_error}

    def set_custom_rule(self, name: str, cat: str):
        return {'custom_rules': self.store.set_custom_rule(name, cat), 'error': self.store.last_error}

    def batch_save_rules(self, mapping: dict):
        return {'custom_rules': self.store.batch_save_rules(mapping), 'error': self.store.last_error}

    def delete_custom_rule(self, name: str):
        return {'custom_rules': self.store.delete_custom_rule(name), 'error': self.store.last_error}

    def export_rules(self):
        if not self.window:
            return {'ok': False, 'error': '窗口尚未就绪'}
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'SAVE', getattr(webview, 'SAVE_DIALOG', 20))
        res = self.window.create_file_dialog(
            dialog_type,
            save_filename='canteen_rules_backup.json',
            file_types=('JSON 词典文件 (*.json)',),
        )
        dst = res[0] if isinstance(res, (list, tuple)) and res else (res if isinstance(res, str) else '')
        if not dst:
            return {'ok': False, 'cancelled': True}
        try:
            cnt = self.store.export_rules_file(Path(dst))
            return {'ok': True, 'count': cnt, 'path': str(dst)}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def import_rules(self):
        if not self.window:
            return {'ok': False, 'error': '窗口尚未就绪'}
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'OPEN', getattr(webview, 'OPEN_DIALOG', 10))
        res = self.window.create_file_dialog(
            dialog_type,
            allow_multiple=False,
            file_types=('JSON 词典文件 (*.json)',),
        )
        src = str(res[0]) if res and len(res) > 0 else ''
        if not src:
            return {'ok': False, 'cancelled': True}
        try:
            added, rules = self.store.import_rules_file(Path(src))
            return {'ok': True, 'count': added, 'custom_rules': rules}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def pick_file(self, kind: str):
        if not self.window:
            return ''
        file_types = (
            ('Excel 表格 (*.xlsx;*.xls)', '所有文件 (*.*)')
            if kind == 'src'
            else ('Excel 表格 (*.xlsx)', '所有文件 (*.*)')
        )
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'OPEN', getattr(webview, 'OPEN_DIALOG', 10))
        res = self.window.create_file_dialog(dialog_type, allow_multiple=False, file_types=file_types)
        return str(res[0]) if res and len(res) > 0 else ''

    def open_issues(self):
        try:
            webbrowser.open(ISSUES_URL)
            return {'ok': True}
        except Exception:
            return {'ok': False}

    def open_path(self, path: str, reveal_folder: bool = False):
        if not is_safe_excel_path(path, xlsx_only=False):
            return {'ok': False, 'error': '仅允许打开 .xlsx / .xls 表格文件'}
        p = Path(path).resolve()
        try:
            if reveal_folder:
                subprocess.Popen(['explorer', '/select,', str(p)])
            else:
                os.startfile(str(p))
            return {'ok': True}
        except Exception:
            return {'ok': False}

    def _eval(self, js: str):
        if self.window:
            try:
                self.window.evaluate_js(js)
            except Exception:
                pass

    def run_merge(
        self,
        src_path: str,
        tgt_path: str,
        temp_manual: dict = None,
        duplicate_policy: str = 'ask',
        skip_unknown: bool = False,
    ):
        if not is_safe_excel_path(src_path, xlsx_only=False) or not is_safe_excel_path(tgt_path, xlsx_only=True):
            self._eval(f'window.__onMergeDone({json.dumps({"ok": False, "error": "仅允许合并有效的 .xls/.xlsx 表格文件"}, ensure_ascii=False)})')
            return {'started': False}

        if not self._merge_lock.acquire(blocking=False):
            return {'started': False, 'busy': True}

        merged_manual = self.store.custom_rules()
        if isinstance(temp_manual, dict):
            merged_manual.update(temp_manual)

        policy = duplicate_policy if duplicate_policy in ('ask', 'skip', 'force') else 'ask'

        def worker():
            try:
                workdir = Path(tgt_path).parent
                out, unknown, stats = merge_with_stats(
                    src_path,
                    tgt_path,
                    workdir,
                    manual=merged_manual,
                    progress=lambda s: self._eval(f'window.__onLog({json.dumps(str(s), ensure_ascii=False)})'),
                    duplicate_policy=policy,
                    skip_unknown=bool(skip_unknown),
                )
                if out is None and unknown is None and isinstance(stats, dict) and 'duplicates' in stats:
                    self._eval(f'window.__onDuplicates({json.dumps(stats["duplicates"], ensure_ascii=False)})')
                    return

                if unknown:
                    self._eval(f'window.__onUnknown({json.dumps(unknown, ensure_ascii=False)})')
                    return

                history = self.store.append_history({
                    'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
                    'src_name': Path(src_path).name,
                    'tgt_name': Path(tgt_path).name,
                    'out_name': Path(out).name,
                    'out_path': str(out),
                    'total_rows': stats['total_rows'],
                    'total_amount': stats['total_amount'],
                    'counts': stats['counts'],
                })
                payload = {'ok': True, 'out_name': Path(out).name, 'stats': stats, 'history': history}
                self._eval(f'window.__onMergeDone({json.dumps(payload, ensure_ascii=False)})')
            except Exception as e:
                payload = {'ok': False, 'error': str(e)}
                self._eval(f'window.__onMergeDone({json.dumps(payload, ensure_ascii=False)})')
            finally:
                self._merge_lock.release()

        threading.Thread(target=worker, daemon=True).start()
        return {'started': True}


def bind_drag_drop(window: webview.Window):
    """绑定原生文件拖放事件。"""
    try:
        from webview.dom import DOMEventHandler

        def make_handler(kind: str):
            def on_drop(e):
                files = e.get('dataTransfer', {}).get('files', [])
                if files:
                    full = files[0].get('pywebviewFullPath', '')
                    if full:
                        window.evaluate_js(
                            f'window.__onDroppedFile({json.dumps(kind)}, {json.dumps(full, ensure_ascii=False)})'
                        )
            return on_drop

        el_src = window.dom.get_element('#dzSrc')
        el_tgt = window.dom.get_element('#dzTgt')
        if el_src:
            el_src.events.drop += DOMEventHandler(make_handler('src'), True, True)
        if el_tgt:
            el_tgt.events.drop += DOMEventHandler(make_handler('tgt'), True, True)
    except Exception:
        pass


def main():
    api = DesktopApi(StateStore())
    entry_url = resource_path('assets/index.html').as_uri()
    win = webview.create_window(
        f'食堂配送分析合并工具 {APP_VERSION}',
        url=entry_url,
        js_api=api,
        width=980,
        height=700,
        min_size=(780, 580),
        background_color='#FAF9F5',
    )
    api.window = win
    webview.start(bind_drag_drop, win, gui='edgechromium', debug=False)


if __name__ == '__main__':
    main()
