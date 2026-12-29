# -*- coding: utf-8 -*-
"""本地状态持久化模块（v1.3.8-beta）：多 Profile 词典隔离 + 旧版 state.json 无损兼容 + 原子写入。"""
import json
import os
from pathlib import Path
import threading
from typing import Dict, List, Optional

from core.rules import CATS


def default_config_path() -> Path:
    root = Path(os.environ.get('APPDATA', str(Path.home()))) / 'CanteenMergeTool'
    root.mkdir(parents=True, exist_ok=True)
    return root / 'state.json'


class StateStore:
    def __init__(self, path: Path = None):
        self.path = Path(path) if path is not None else default_config_path()
        self._lock = threading.RLock()
        self.last_error = ''
        self.data = self._load()

    def _load(self) -> dict:
        base = {
            'theme': 'claude',
            'dark': False,
            'mode': 'canteen',
            'active_profile_id': 'office',
            'custom_rules': {},
            'profile_rules': {},
            'history': [],
            'general_history': [],
        }
        if self.path.exists():
            try:
                loaded = json.loads(self.path.read_text(encoding='utf-8'))
                if isinstance(loaded, dict):
                    base.update(loaded)
            except Exception as e:
                self.last_error = f'读取配置文件失败，已使用默认配置：{e}'

        # 向下兼容迁移：同步老版顶层 custom_rules 与 profile_rules['canteen']
        top_rules = base.get('custom_rules') if isinstance(base.get('custom_rules'), dict) else {}
        prof_rules = base.get('profile_rules') if isinstance(base.get('profile_rules'), dict) else {}
        canteen_rules = dict(top_rules)
        if isinstance(prof_rules.get('canteen'), dict):
            canteen_rules.update(prof_rules['canteen'])
        base['custom_rules'] = canteen_rules
        prof_rules['canteen'] = dict(canteen_rules)
        base['profile_rules'] = prof_rules
        return base

    def _save(self) -> bool:
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            tmp = self.path.with_suffix(self.path.suffix + '.tmp')
            tmp.write_text(json.dumps(self.data, ensure_ascii=False, indent=2), encoding='utf-8')
            os.replace(tmp, self.path)
            self.last_error = ''
            return True
        except Exception as e:
            self.last_error = f'保存本地配置失败：{e}'
            return False

    def snapshot(self) -> dict:
        with self._lock:
            return {
                'theme': self.data.get('theme', 'claude'),
                'dark': bool(self.data.get('dark', False)),
                'mode': self.data.get('mode', 'canteen'),
                'active_profile_id': self.data.get('active_profile_id', 'office'),
                'custom_rules': dict(self.data.get('custom_rules', {})),
                'profile_rules': {k: dict(v) for k, v in (self.data.get('profile_rules') or {}).items() if isinstance(v, dict)},
                'history': list(self.data.get('history', [])),
                'general_history': list(self.data.get('general_history', [])),
                'last_error': self.last_error,
            }

    def save_ui_pref(self, theme: str, dark: bool, mode: Optional[str] = None, active_profile_id: Optional[str] = None) -> bool:
        with self._lock:
            self.data['theme'] = theme or 'claude'
            self.data['dark'] = bool(dark)
            if mode in ('canteen', 'general'):
                self.data['mode'] = mode
            if active_profile_id:
                self.data['active_profile_id'] = str(active_profile_id)
            return self._save()

    # ---------- 食堂兼容词典 API（双向同步 profile_rules['canteen']） ----------
    def custom_rules(self) -> dict:
        with self._lock:
            return dict(self.data.get('custom_rules', {}))

    def set_custom_rule(self, name: str, cat: str) -> dict:
        return self.set_profile_rule('canteen', name, cat, allowed_cats=CATS)

    def batch_save_rules(self, mapping: dict) -> dict:
        return self.batch_save_profile_rules('canteen', mapping, allowed_cats=CATS)

    def delete_custom_rule(self, name: str) -> dict:
        return self.delete_profile_rule('canteen', name)

    # ---------- 通用多 Profile 精确词典 API ----------
    def profile_rules(self, profile_id: str) -> Dict[str, str]:
        with self._lock:
            pid = str(profile_id or 'canteen')
            if pid == 'canteen':
                return dict(self.data.get('custom_rules', {}))
            return dict((self.data.get('profile_rules') or {}).get(pid, {}))

    def set_profile_rule(self, profile_id: str, name: str, cat: str, allowed_cats: Optional[List[str]] = None) -> dict:
        with self._lock:
            pid = str(profile_id or 'canteen')
            name = (name or '').strip()
            cat = (cat or '').strip()
            if name and cat and (allowed_cats is None or cat in allowed_cats):
                all_pr = self.data.setdefault('profile_rules', {})
                bucket = all_pr.setdefault(pid, {})
                bucket[name] = cat
                if pid == 'canteen':
                    self.data.setdefault('custom_rules', {})[name] = cat
                self._save()
            return self.profile_rules(pid)

    def batch_save_profile_rules(self, profile_id: str, mapping: dict, allowed_cats: Optional[List[str]] = None) -> dict:
        with self._lock:
            pid = str(profile_id or 'canteen')
            if isinstance(mapping, dict):
                all_pr = self.data.setdefault('profile_rules', {})
                bucket = all_pr.setdefault(pid, {})
                for k, v in mapping.items():
                    ks = str(k).strip()
                    vs = str(v).strip()
                    if ks and vs and (allowed_cats is None or vs in allowed_cats):
                        bucket[ks] = vs
                        if pid == 'canteen':
                            self.data.setdefault('custom_rules', {})[ks] = vs
                self._save()
            return self.profile_rules(pid)

    def delete_profile_rule(self, profile_id: str, name: str) -> dict:
        with self._lock:
            pid = str(profile_id or 'canteen')
            all_pr = self.data.setdefault('profile_rules', {})
            all_pr.setdefault(pid, {}).pop(name, None)
            if pid == 'canteen':
                self.data.setdefault('custom_rules', {}).pop(name, None)
            self._save()
            return self.profile_rules(pid)

    def clear_profile_rules(self, profile_id: str) -> bool:
        """删除自定义场景时同步清理其词典数据，避免遗留孤立词条。"""
        with self._lock:
            pid = str(profile_id or '').strip()
            if not pid or pid == 'canteen':
                return False
            all_pr = self.data.setdefault('profile_rules', {})
            if pid in all_pr:
                all_pr.pop(pid, None)
                return self._save()
            return False

    def reconcile_profile_rules(self, profile_id: str, valid_cats: List[str], rename_map: Optional[Dict[str, str]] = None) -> int:
        """场景分类改名或删减后同步迁移/清理词典，防止出现指向不存在分类的幽灵规则。"""
        with self._lock:
            pid = str(profile_id or '').strip()
            if not pid or pid == 'canteen':
                return 0
            valid_set = {str(c).strip() for c in (valid_cats or []) if str(c).strip()}
            if not valid_set:
                return 0
            all_pr = self.data.setdefault('profile_rules', {})
            bucket = all_pr.get(pid)
            if not isinstance(bucket, dict) or not bucket:
                return 0
            rmap = {str(k).strip(): str(v).strip() for k, v in (rename_map or {}).items()}
            changed = 0
            new_bucket = {}
            for k, cat in bucket.items():
                mapped = rmap.get(cat, cat)
                if mapped in valid_set:
                    new_bucket[k] = mapped
                    if mapped != cat:
                        changed += 1
                else:
                    changed += 1
            if changed:
                all_pr[pid] = new_bucket
                self._save()
            return changed

    def export_rules_file(self, dst_path: Path, profile_id: str = 'canteen') -> int:
        with self._lock:
            rules = self.profile_rules(profile_id)
            payload = {'format': 'canteen_rules_v2', 'profile_id': profile_id, 'rules': rules}
            Path(dst_path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
            return len(rules)

    def import_rules_file(self, src_path: Path, profile_id: str = 'canteen', allowed_cats: Optional[List[str]] = None) -> tuple:
        raw = json.loads(Path(src_path).read_text(encoding='utf-8'))
        mapping = raw.get('rules', raw) if isinstance(raw, dict) else {}
        if not isinstance(mapping, dict):
            raise ValueError('词典文件格式无效，应为 JSON 对象。')
        pid = str(profile_id or 'canteen')
        if pid == 'canteen' and allowed_cats is None:
            allowed_cats = CATS
        added = 0
        with self._lock:
            all_pr = self.data.setdefault('profile_rules', {})
            bucket = all_pr.setdefault(pid, {})
            for k, v in mapping.items():
                ks = str(k).strip()
                vs = str(v).strip()
                if ks and vs and (allowed_cats is None or vs in allowed_cats):
                    bucket[ks] = vs
                    if pid == 'canteen':
                        self.data.setdefault('custom_rules', {})[ks] = vs
                    added += 1
            self._save()
            return added, self.profile_rules(pid)

    def append_history(self, record: dict, limit: int = 20) -> list:
        with self._lock:
            hist = self.data.setdefault('history', [])
            hist.insert(0, record)
            self.data['history'] = hist[:limit]
            self._save()
            return list(self.data['history'])

    def append_general_history(self, record: dict, limit: int = 20) -> list:
        with self._lock:
            hist = self.data.setdefault('general_history', [])
            hist.insert(0, record)
            self.data['general_history'] = hist[:limit]
            self._save()
            return list(self.data['general_history'])
