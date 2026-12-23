# -*- coding: utf-8 -*-
"""CanteenMergeTool v1.3.8-beta — 双模式桌面外壳与 JS Bridge（食堂合并 + 通用规则驱动分类）。"""
import datetime
import json
import os
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
import webview

from core.general_io import export_general_classification, inspect_excel, run_general_classification
from core.profiles import ProfileManager, slugify_profile_id
from core.writer import merge_with_stats
from storage import StateStore

APP_VERSION = 'v1.3.8-beta'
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
    """暴露给离线前端的双模式轻量桥接接口。"""

    def __init__(self, store: StateStore, profiles: ProfileManager):
        self.window = None
        self.store = store
        self.profiles = profiles
        self._merge_lock = threading.Lock()

    def get_init_state(self):
        snap = self.store.snapshot()
        snap['version'] = APP_VERSION
        snap['profiles'] = self.profiles.list_profiles()
        return snap

    def save_ui_pref(self, theme: str, dark: bool, mode: str = None, active_profile_id: str = None):
        ok = self.store.save_ui_pref(theme, dark, mode=mode, active_profile_id=active_profile_id)
        return {'ok': ok, 'error': self.store.last_error}

    # ---------- Profile 场景规则配置管理 ----------
    def get_profiles(self):
        return {'ok': True, 'profiles': self.profiles.list_profiles()}

    def save_profile(self, data: dict):
        try:
            payload = dict(data or {})
            if not str(payload.get('id', '')).strip():
                payload['id'] = slugify_profile_id(payload.get('name', 'custom'))
            saved = self.profiles.save_profile(payload)
            return {'ok': True, 'profile': saved, 'profiles': self.profiles.list_profiles()}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def delete_profile(self, profile_id: str):
        try:
            deleted = self.profiles.delete_profile(profile_id)
            return {'ok': True, 'deleted': deleted, 'profiles': self.profiles.list_profiles()}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def export_profile(self, profile_id: str):
        if not self.window:
            return {'ok': False, 'error': '窗口尚未就绪'}
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'SAVE', getattr(webview, 'SAVE_DIALOG', 20))
        res = self.window.create_file_dialog(
            dialog_type,
            save_filename=f'profile_{profile_id}.json',
            file_types=('场景规则配置文件 (*.json)',),
        )
        dst = res[0] if isinstance(res, (list, tuple)) and res else (res if isinstance(res, str) else '')
        if not dst:
            return {'ok': False, 'cancelled': True}
        try:
            self.profiles.export_profile(profile_id, Path(dst))
            return {'ok': True, 'path': str(dst)}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def import_profile(self):
        if not self.window:
            return {'ok': False, 'error': '窗口尚未就绪'}
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'OPEN', getattr(webview, 'OPEN_DIALOG', 10))
        res = self.window.create_file_dialog(
            dialog_type,
            allow_multiple=False,
            file_types=('场景规则配置文件 (*.json)',),
        )
        src = str(res[0]) if res and len(res) > 0 else ''
        if not src:
            return {'ok': False, 'cancelled': True}
        try:
            prof = self.profiles.import_profile(Path(src))
            return {'ok': True, 'profile': prof, 'profiles': self.profiles.list_profiles()}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ---------- 精确词典管理（兼容食堂与通用多场景） ----------
    def set_custom_rule(self, name: str, cat: str, profile_id: str = 'canteen'):
        allowed = None
        if profile_id == 'canteen':
            rules = self.store.set_custom_rule(name, cat)
        else:
            try:
                prof = self.profiles.get_profile(profile_id)
                allowed = [c['name'] for c in prof.get('categories', [])]
            except Exception:
                allowed = None
            rules = self.store.set_profile_rule(profile_id, name, cat, allowed_cats=allowed)
        return {
            'custom_rules': self.store.custom_rules(),
            'profile_rules': self.store.snapshot()['profile_rules'],
            'rules': rules,
            'error': self.store.last_error,
        }

    def batch_save_rules(self, mapping: dict, profile_id: str = 'canteen'):
        if profile_id == 'canteen':
            rules = self.store.batch_save_rules(mapping)
        else:
            try:
                prof = self.profiles.get_profile(profile_id)
                allowed = [c['name'] for c in prof.get('categories', [])]
            except Exception:
                allowed = None
            rules = self.store.batch_save_profile_rules(profile_id, mapping, allowed_cats=allowed)
        return {
            'custom_rules': self.store.custom_rules(),
            'profile_rules': self.store.snapshot()['profile_rules'],
            'rules': rules,
            'error': self.store.last_error,
        }

    def delete_custom_rule(self, name: str, profile_id: str = 'canteen'):
        if profile_id == 'canteen':
            rules = self.store.delete_custom_rule(name)
        else:
            rules = self.store.delete_profile_rule(profile_id, name)
        return {
            'custom_rules': self.store.custom_rules(),
            'profile_rules': self.store.snapshot()['profile_rules'],
            'rules': rules,
            'error': self.store.last_error,
        }

    def export_rules(self, profile_id: str = 'canteen'):
        if not self.window:
            return {'ok': False, 'error': '窗口尚未就绪'}
        dialog_type = getattr(getattr(webview, 'FileDialog', None), 'SAVE', getattr(webview, 'SAVE_DIALOG', 20))
        res = self.window.create_file_dialog(
            dialog_type,
            save_filename=f'{profile_id}_dict_backup.json',
            file_types=('JSON 词典文件 (*.json)',),
        )
        dst = res[0] if isinstance(res, (list, tuple)) and res else (res if isinstance(res, str) else '')
        if not dst:
            return {'ok': False, 'cancelled': True}
        try:
            cnt = self.store.export_rules_file(Path(dst), profile_id=profile_id)
            return {'ok': True, 'count': cnt, 'path': str(dst)}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def import_rules(self, profile_id: str = 'canteen'):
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
            allowed = None
            if profile_id != 'canteen':
                try:
                    prof = self.profiles.get_profile(profile_id)
                    allowed = [c['name'] for c in prof.get('categories', [])]
                except Exception:
                    allowed = None
            added, _ = self.store.import_rules_file(Path(src), profile_id=profile_id, allowed_cats=allowed)
            return {
                'ok': True,
                'count': added,
                'custom_rules': self.store.custom_rules(),
                'profile_rules': self.store.snapshot()['profile_rules'],
            }
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ---------- 文件选择与打开 ----------
    def pick_file(self, kind: str):
        if not self.window:
            return ''
        file_types = (
            ('Excel 表格 (*.xlsx;*.xls)', '所有文件 (*.*)')
            if kind in ('src', 'general')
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

    # ---------- 模式 A：食堂合并执行（与 Stable 100% 保持一致） ----------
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

    # ---------- 模式 B：通用规则驱动 Excel 分类（Beta） ----------
    def inspect_general_excel(self, path: str):
        if not is_safe_excel_path(path, xlsx_only=False):
            return {'ok': False, 'error': '仅支持打开真实存在的 .xls / .xlsx 文件'}
        try:
            info = inspect_excel(path)
            return {'ok': True, 'info': info}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def preview_general(
        self,
        path: str,
        sheet_name: str,
        header_row: int,
        target_col: int,
        profile_id: str,
        overrides: dict = None,
    ):
        if not is_safe_excel_path(path, xlsx_only=False):
            return {'ok': False, 'error': '无效的 Excel 文件路径'}
        try:
            prof = self.profiles.get_profile(profile_id)
            user_exact = self.store.profile_rules(profile_id)
            data = run_general_classification(
                path=path,
                sheet_name=sheet_name,
                header_row=int(header_row),
                target_col=int(target_col),
                profile=prof,
                user_exact_map=user_exact,
                overrides=overrides or {},
            )
            return {'ok': True, 'result': data}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def export_general(
        self,
        path: str,
        sheet_name: str,
        header_row: int,
        target_col: int,
        profile_id: str,
        overrides: dict = None,
        split_sheets: bool = False,
    ):
        if not is_safe_excel_path(path, xlsx_only=False):
            return {'ok': False, 'error': '无效的 Excel 文件路径'}
        try:
            prof = self.profiles.get_profile(profile_id)
            user_exact = self.store.profile_rules(profile_id)
            exp = export_general_classification(
                path=path,
                sheet_name=sheet_name,
                header_row=int(header_row),
                target_col=int(target_col),
                profile=prof,
                out_dir=Path(path).parent,
                user_exact_map=user_exact,
                overrides=overrides or {},
                split_sheets=bool(split_sheets),
            )
            ghist = self.store.append_general_history({
                'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
                'profile_name': prof.get('name', profile_id),
                'src_name': Path(path).name,
                'out_name': exp['out_name'],
                'out_path': exp['out_path'],
                'total': exp['summary']['total'],
                'matched': exp['summary']['matched'],
                'conflict': exp['summary']['conflict'],
                'unmatched': exp['summary']['unmatched'],
            })
            return {'ok': True, 'export': exp, 'general_history': ghist}
        except Exception as e:
            return {'ok': False, 'error': str(e)}


def bind_drag_drop(window: webview.Window):
    """绑定原生文件拖放事件（覆盖食堂双槽位 + 通用单槽位）。"""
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

        for selector, kind in (('#dzSrc', 'src'), ('#dzTgt', 'tgt'), ('#dzGenSrc', 'general')):
            el = window.dom.get_element(selector)
            if el:
                el.events.drop += DOMEventHandler(make_handler(kind), True, True)
    except Exception:
        pass


def main():
    api = DesktopApi(StateStore(), ProfileManager())
    entry_url = resource_path('assets/index.html').as_uri()
    win = webview.create_window(
        f'CanteenMergeTool {APP_VERSION} · 通用 Excel 自动分类与食堂合并',
        url=entry_url,
        js_api=api,
        width=1060,
        height=740,
        min_size=(840, 620),
        background_color='#FAF9F5',
    )
    api.window = win
    webview.start(bind_drag_drop, win, gui='edgechromium', debug=False)


if __name__ == '__main__':
    main()
