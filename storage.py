# -*- coding: utf-8 -*-
"""本地状态持久化模块（v1.3.8-stable）：线程安全 + 原子写入 + 词典导入导出。"""
import json
import os
from pathlib import Path
import threading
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
        base = {'theme': 'claude', 'dark': False, 'custom_rules': {}, 'history': []}
        if self.path.exists():
            try:
                loaded = json.loads(self.path.read_text(encoding='utf-8'))
                if isinstance(loaded, dict):
                    base.update(loaded)
            except Exception as e:
                self.last_error = f'读取配置文件失败，已使用默认配置：{e}'
        return base

    def _save(self) -> bool:
        """先写入同目录临时文件再原子替换，防止中途崩溃导致 state.json 损坏。"""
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
                'custom_rules': dict(self.data.get('custom_rules', {})),
                'history': list(self.data.get('history', [])),
                'last_error': self.last_error,
            }

    def save_ui_pref(self, theme: str, dark: bool) -> bool:
        with self._lock:
            self.data['theme'] = theme or 'claude'
            self.data['dark'] = bool(dark)
            return self._save()

    def custom_rules(self) -> dict:
        with self._lock:
            return dict(self.data.get('custom_rules', {}))

    def set_custom_rule(self, name: str, cat: str) -> dict:
        with self._lock:
            name = (name or '').strip()
            if name and cat in CATS:
                self.data.setdefault('custom_rules', {})[name] = cat
                self._save()
            return self.custom_rules()

    def batch_save_rules(self, mapping: dict) -> dict:
        with self._lock:
            if isinstance(mapping, dict):
                rules = self.data.setdefault('custom_rules', {})
                for k, v in mapping.items():
                    k = str(k).strip()
                    if k and v in CATS:
                        rules[k] = v
                self._save()
            return self.custom_rules()

    def delete_custom_rule(self, name: str) -> dict:
        with self._lock:
            self.data.setdefault('custom_rules', {}).pop(name, None)
            self._save()
            return self.custom_rules()

    def export_rules_file(self, dst_path: Path) -> int:
        with self._lock:
            rules = self.custom_rules()
            payload = {'format': 'canteen_rules_v1', 'rules': rules}
            Path(dst_path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
            return len(rules)

    def import_rules_file(self, src_path: Path) -> tuple:
        raw = json.loads(Path(src_path).read_text(encoding='utf-8'))
        mapping = raw.get('rules', raw) if isinstance(raw, dict) else {}
        if not isinstance(mapping, dict):
            raise ValueError('词典文件格式无效，应为 JSON 对象。')
        added = 0
        with self._lock:
            rules = self.data.setdefault('custom_rules', {})
            for k, v in mapping.items():
                k = str(k).strip()
                if k and v in CATS:
                    rules[k] = v
                    added += 1
            self._save()
            return added, self.custom_rules()

    def append_history(self, record: dict, limit: int = 20) -> list:
        with self._lock:
            hist = self.data.setdefault('history', [])
            hist.insert(0, record)
            self.data['history'] = hist[:limit]
            self._save()
            return list(self.data['history'])
