# -*- coding: utf-8 -*-
"""CanteenMergeTool v1.3.9 — 双模式桌面外壳、JS Bridge 与纯应用内自更新。"""
import datetime
import json
import os
import subprocess
import sys
import threading
import time
import webbrowser
from pathlib import Path
import webview

from core.general_io import (
    build_preview_payload,
    export_general_classification,
    inspect_excel,
    run_general_classification,
)
from core.profiles import ProfileManager, slugify_profile_id
from core.updater import (
    apply_downloaded_update,
    check_for_updates,
    cleanup_stale_backup,
    download_update_file,
)
from core.writer import merge_with_stats
from storage import StateStore

APP_VERSION = 'v1.3.9'
ISSUES_URL = 'https://github.com/HHitCBW/CanteenMergeTool/issues'
ALLOWED_OPEN_SUFFIXES = {'.xlsx', '.xls'}
ALLOWED_GENERAL_SUFFIXES = {'.xlsx', '.xls', '.csv'}


def is_safe_excel_path(path: str, xlsx_only: bool = False, allow_csv: bool = False) -> bool:
    """安全白名单：只允许访问真实存在的表格文件，阻止通过 JS 桥打开任意可执行文件。"""
    try:
        if not path:
            return False
        p = Path(path).resolve()
        if not p.is_file():
            return False
        sfx = p.suffix.lower()
        if xlsx_only:
            return sfx == '.xlsx'
        allowed = ALLOWED_GENERAL_SUFFIXES if allow_csv else ALLOWED_OPEN_SUFFIXES
        return sfx in allowed
    except Exception:
        return False


def resource_path(rel: str) -> Path:
    base = Path(getattr(sys, '_MEIPASS', str(Path(__file__).parent)))
    return base / rel


class DesktopApi:
    """暴露给离线前端的双模式轻量桥接接口（含纯应用内更新）。"""

    def __init__(self, store: StateStore, profiles: ProfileManager):
        self.window = None
        self.store = store
        self.profiles = profiles
        self._merge_lock = threading.Lock()
        self._update_lock = threading.Lock()
        self._update_cancel = threading.Event()
        self._last_downloaded_update = ''

    def get_init_state(self):
        snap = self.store.snapshot()
        snap['version'] = APP_VERSION
        snap['profiles'] = self.profiles.list_profiles()
        snap['profile_warnings'] = list(self.profiles.last_warnings)
        snap['is_frozen'] = bool(getattr(sys, 'frozen', False))
        return snap

    def save_ui_pref(self, theme: str, dark: bool, mode: str = None, active_profile_id: str = None):
        ok = self.store.save_ui_pref(theme, dark, mode=mode, active_profile_id=active_profile_id)
        return {'ok': ok, 'error': self.store.last_error}

    # ---------- Profile 场景规则配置管理 ----------
    def get_profiles(self):
        return {
            'ok': True,
            'profiles': self.profiles.list_profiles(),
            'warnings': list(self.profiles.last_warnings),
        }

    def save_profile(self, data: dict):
        try:
            payload = dict(data or {})
            if not str(payload.get('id', '')).strip():
                payload['id'] = slugify_profile_id(payload.get('name', 'custom'))
            pid = str(payload['id']).strip()

            # 读取保存前分类名，用于检测分类改名/删除并同步迁移词典，防止出现幽灵分类
            old_cats = []
            try:
                old_prof = self.profiles.get_profile(pid)
                old_cats = [c['name'] for c in old_prof.get('categories', [])]
            except Exception:
                old_cats = []

            saved = self.profiles.save_profile(payload)
            new_cats = [c['name'] for c in saved.get('categories', [])]

            removed = [c for c in old_cats if c not in new_cats]
            added = [c for c in new_cats if c not in old_cats]
            rename_map = {}
            if len(removed) == 1 and len(added) == 1:
                rename_map[removed[0]] = added[0]
            self.store.reconcile_profile_rules(pid, new_cats, rename_map=rename_map)

            return {
                'ok': True,
                'profile': saved,
                'profiles': self.profiles.list_profiles(),
                'profile_rules': self.store.snapshot()['profile_rules'],
            }
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    def delete_profile(self, profile_id: str):
        try:
            is_builtin = False
            try:
                is_builtin = bool(self.profiles.get_profile(profile_id).get('builtin', False))
            except Exception:
                is_builtin = False
            deleted = self.profiles.delete_profile(profile_id)
            if deleted and not is_builtin:
                self.store.clear_profile_rules(profile_id)
            return {
                'ok': True,
                'deleted': deleted,
                'profiles': self.profiles.list_profiles(),
                'profile_rules': self.store.snapshot()['profile_rules'],
            }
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
        if kind == 'general':
            file_types = ('表格文件 (*.xlsx;*.xls;*.csv)', '所有文件 (*.*)')
        elif kind == 'src':
            file_types = ('Excel 表格 (*.xlsx;*.xls)', '所有文件 (*.*)')
        else:
            file_types = ('Excel 表格 (*.xlsx)', '所有文件 (*.*)')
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
        if not is_safe_excel_path(path, xlsx_only=False, allow_csv=True):
            return {'ok': False, 'error': '仅允许打开 .xlsx / .xls / .csv 表格文件'}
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

    # ---------- 应用内自动检测、下载与热替换更新（绝不跳转浏览器） ----------
    def check_update(self, silent: bool = False):
        """后台异步检测 GitHub Latest Release，并通过 window.__onUpdateChecked 回调前端。"""
        def worker():
            res = check_for_updates(APP_VERSION, timeout=8.0)
            payload = dict(res)
            payload['silent'] = bool(silent)
            self._eval(f'window.__onUpdateChecked({json.dumps(payload, ensure_ascii=False)})')

        threading.Thread(target=worker, daemon=True).start()
        return {'started': True}

    def start_update_download(self, download_url: str, asset_name: str, sha256: str = '', size: int = 0):
        """在应用内后台流式下载新版本并校验 SHA-256。"""
        if not self._update_lock.acquire(blocking=False):
            return {'started': False, 'busy': True}
        self._update_cancel.clear()

        def worker():
            try:
                res = download_update_file(
                    download_url=download_url,
                    asset_name=asset_name,
                    expected_sha256=sha256 or '',
                    expected_size=int(size or 0),
                    progress_cb=lambda p: self._eval(
                        f'window.__onUpdateProgress({json.dumps(p, ensure_ascii=False)})'
                    ),
                    cancel_event=self._update_cancel,
                )
                self._last_downloaded_update = res['path']
                payload = {'ok': True, 'download': res}
                self._eval(f'window.__onUpdateDownloaded({json.dumps(payload, ensure_ascii=False)})')
            except Exception as e:
                payload = {
                    'ok': False,
                    'cancelled': self._update_cancel.is_set(),
                    'error': str(e),
                }
                self._eval(f'window.__onUpdateDownloaded({json.dumps(payload, ensure_ascii=False)})')
            finally:
                self._update_lock.release()

        threading.Thread(target=worker, daemon=True).start()
        return {'started': True}

    def cancel_update_download(self):
        self._update_cancel.set()
        return {'ok': True}

    def apply_update(self, downloaded_path: str = ''):
        """应用内热替换当前 EXE 并自动重启新版本。"""
        target = str(downloaded_path or self._last_downloaded_update or '').strip()
        if not target:
            return {'ok': False, 'error': '尚未找到已下载的更新文件'}
        try:
            res = apply_downloaded_update(target)
            if res.get('applied') and self.window:
                def _close_later():
                    time.sleep(0.25)
                    try:
                        self.window.destroy()
                    except Exception:
                        os._exit(0)
                threading.Thread(target=_close_later, daemon=True).start()
            return {'ok': True, 'result': res}
        except Exception as e:
            return {'ok': False, 'error': str(e)}

    # ---------- 模式 A：食堂合并执行 ----------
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

    # ---------- 模式 B：通用规则驱动 Excel / CSV 分类 ----------
    def inspect_general_excel(self, path: str):
        if not is_safe_excel_path(path, xlsx_only=False, allow_csv=True):
            return {'ok': False, 'error': '仅支持打开真实存在的 .xlsx / .xls / .csv 文件'}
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
        if not is_safe_excel_path(path, xlsx_only=False, allow_csv=True):
            return {'ok': False, 'error': '无效的表格文件路径'}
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
            return {'ok': True, 'result': build_preview_payload(data)}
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
        overwrite: bool = False,
    ):
        if not is_safe_excel_path(path, xlsx_only=False, allow_csv=True):
            return {'ok': False, 'error': '无效的表格文件路径'}
        try:
            prof = self.profiles.get_profile(profile_id)
            user_exact = self.store.profile_rules(profile_id)
            try:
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
                    overwrite=bool(overwrite),
                )
            except PermissionError:
                # 源目录不可写时（如只读共享目录），自动弹出另存为对话框供用户指定输出位置
                if not self.window:
                    raise
                dialog_type = getattr(getattr(webview, 'FileDialog', None), 'SAVE', getattr(webview, 'SAVE_DIALOG', 20))
                res = self.window.create_file_dialog(
                    dialog_type,
                    save_filename=f'{Path(path).stem}_分类结果.xlsx',
                    file_types=('Excel 工作簿 (*.xlsx)',),
                )
                dst = res[0] if isinstance(res, (list, tuple)) and res else (res if isinstance(res, str) else '')
                if not dst:
                    return {'ok': False, 'cancelled': True, 'error': '已取消保存'}
                exp = export_general_classification(
                    path=path,
                    sheet_name=sheet_name,
                    header_row=int(header_row),
                    target_col=int(target_col),
                    profile=prof,
                    user_exact_map=user_exact,
                    overrides=overrides or {},
                    split_sheets=bool(split_sheets),
                    overwrite=True,
                    out_path=Path(dst),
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
    cleanup_stale_backup()
    api = DesktopApi(StateStore(), ProfileManager())
    entry_url = resource_path('assets/index.html').as_uri()
    win = webview.create_window(
        f'CanteenMergeTool {APP_VERSION} · 食堂合并与通用 Excel 自动分类',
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
