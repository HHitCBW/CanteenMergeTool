# -*- coding: utf-8 -*-
"""食堂配送分析合并工具 v1.3.6（StudyWhale 同源现代离线 WebUI 桌面外壳）。
底层 100% 复用 merge_core.py，界面通过 Windows 内置 Edge WebView2 渲染。
"""
import datetime
import json
import os
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
import webview
from merge_core import CATS, merge_with_stats

ISSUES_URL = 'https://github.com/HHitCBW/CanteenMergeTool/issues'


def resource_path(rel: str) -> Path:
    base = Path(getattr(sys, '_MEIPASS', str(Path(__file__).parent)))
    return base / rel


def config_file() -> Path:
    root = Path(os.environ.get('APPDATA', str(Path.home()))) / 'CanteenMergeTool'
    root.mkdir(parents=True, exist_ok=True)
    return root / 'state.json'


def load_store() -> dict:
    p = config_file()
    if p.exists():
        try:
            data = json.loads(p.read_text(encoding='utf-8'))
            if isinstance(data, dict):
                return data
        except Exception:
            pass
    return {'theme': 'claude', 'dark': False, 'custom_rules': {}, 'history': []}


def save_store(data: dict) -> None:
    try:
        config_file().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    except Exception:
        pass


class Api:
    def __init__(self):
        self.window = None
        self.store = load_store()
        self.store.setdefault('theme', 'claude')
        self.store.setdefault('dark', False)
        self.store.setdefault('custom_rules', {})
        self.store.setdefault('history', [])

    def get_init_state(self):
        return self.store

    def save_ui_pref(self, theme: str, dark: bool):
        self.store['theme'] = theme
        self.store['dark'] = bool(dark)
        save_store(self.store)
        return {'ok': True}

    def set_custom_rule(self, name: str, cat: str):
        name = (name or '').strip()
        if name and cat in CATS:
            self.store['custom_rules'][name] = cat
            save_store(self.store)
        return {'custom_rules': self.store['custom_rules']}

    def batch_save_rules(self, mapping: dict):
        if isinstance(mapping, dict):
            for k, v in mapping.items():
                k = str(k).strip()
                if k and v in CATS:
                    self.store['custom_rules'][k] = v
            save_store(self.store)
        return {'custom_rules': self.store['custom_rules']}

    def delete_custom_rule(self, name: str):
        self.store['custom_rules'].pop(name, None)
        save_store(self.store)
        return {'custom_rules': self.store['custom_rules']}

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
        if res and len(res) > 0:
            return str(res[0])
        return ''

    def open_issues(self):
        try:
            webbrowser.open(ISSUES_URL)
            return {'ok': True}
        except Exception:
            return {'ok': False}

    def open_path(self, path: str, reveal_folder: bool = False):
        p = Path(path)
        if not p.exists():
            return {'ok': False}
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

    def run_merge(self, src_path: str, tgt_path: str, temp_manual: dict = None):
        merged_manual = dict(self.store.get('custom_rules', {}))
        if isinstance(temp_manual, dict):
            merged_manual.update(temp_manual)

        def worker():
            try:
                workdir = Path(tgt_path).parent
                out, unknown, stats = merge_with_stats(
                    src_path,
                    tgt_path,
                    workdir,
                    manual=merged_manual,
                    progress=lambda s: self._eval(f'window.__onLog({json.dumps(str(s), ensure_ascii=False)})'),
                )
                if unknown:
                    self._eval(f'window.__onUnknown({json.dumps(unknown, ensure_ascii=False)})')
                    return

                record = {
                    'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
                    'src_name': Path(src_path).name,
                    'tgt_name': Path(tgt_path).name,
                    'out_name': Path(out).name,
                    'out_path': str(out),
                    'total_rows': stats['total_rows'],
                    'total_amount': stats['total_amount'],
                    'counts': stats['counts'],
                }
                self.store['history'].insert(0, record)
                self.store['history'] = self.store['history'][:20]
                save_store(self.store)

                payload = {
                    'ok': True,
                    'out_name': Path(out).name,
                    'stats': stats,
                    'history': self.store['history'],
                }
                self._eval(f'window.__onMergeDone({json.dumps(payload, ensure_ascii=False)})')
            except Exception as e:
                payload = {'ok': False, 'error': str(e)}
                self._eval(f'window.__onMergeDone({json.dumps(payload, ensure_ascii=False)})')

        threading.Thread(target=worker, daemon=True).start()
        return {'started': True}


def bind_drag_drop(window: webview.Window):
    """绑定 pywebview 原生文件拖放事件，将拖入的 Excel 文件自动填入对应槽位。"""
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
    api = Api()
    html_text = resource_path('assets/ui.html').read_text(encoding='utf-8')
    win = webview.create_window(
        '食堂配送分析合并工具',
        html=html_text,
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
