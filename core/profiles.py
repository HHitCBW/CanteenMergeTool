# -*- coding: utf-8 -*-
"""分类场景配置（Profile）管理模块（v1.3.8-beta）。

采用只读内置预设 + 可写用户配置双层设计：
- 内置预设：随源码或 PyInstaller 打包位于 profiles/*.json（只读）
- 用户配置：保存于 %APPDATA%/CanteenMergeTool/profiles/*.json（可写，覆盖同名内置预设或新增自定义场景）
"""
import copy
import json
import os
from pathlib import Path
import re
import sys
import threading
from typing import Dict, List, Optional

DEFAULT_PALETTE = ['#2D8A61', '#C44559', '#C98223', '#6D5BD0', '#2B7CD3', '#0F766E', '#B45309', '#4F5BD5']
_ID_RE = re.compile(r'^[a-zA-Z0-9_-]{1,48}$')


def builtin_profiles_dir() -> Path:
    base = Path(getattr(sys, '_MEIPASS', str(Path(__file__).resolve().parent.parent)))
    return base / 'profiles'


def default_user_profiles_dir() -> Path:
    root = Path(os.environ.get('APPDATA', str(Path.home()))) / 'CanteenMergeTool' / 'profiles'
    root.mkdir(parents=True, exist_ok=True)
    return root


def slugify_profile_id(raw: str) -> str:
    s = re.sub(r'[^a-zA-Z0-9_-]+', '_', str(raw or '').strip()).strip('_').lower()
    return s[:40] or 'custom_profile'


def validate_profile(data: dict) -> dict:
    """校验并规范化 Profile 字典结构，防止损坏配置文件导致引擎异常。"""
    if not isinstance(data, dict):
        raise ValueError('Profile 配置必须是 JSON 对象。')
    pid = str(data.get('id', '')).strip()
    if not pid or not _ID_RE.match(pid):
        raise ValueError('Profile 的 id 只能包含字母、数字、下划线或短横线。')
    name = str(data.get('name', '')).strip()
    if not name:
        raise ValueError('Profile 名称不能为空。')

    cats_raw = data.get('categories')
    if not isinstance(cats_raw, list) or not cats_raw:
        raise ValueError('Profile 至少需要包含 1 个分类定义。')

    categories = []
    seen_names = set()
    for idx, c in enumerate(cats_raw):
        if not isinstance(c, dict):
            raise ValueError(f'第 {idx + 1} 个分类配置格式无效。')
        cname = str(c.get('name', '')).strip()
        if not cname:
            raise ValueError(f'第 {idx + 1} 个分类名称不能为空。')
        if cname in seen_names:
            raise ValueError(f'存在重复的分类名称：{cname}')
        seen_names.add(cname)

        try:
            prio = int(c.get('priority', 10))
        except Exception:
            prio = 10

        kws = [str(k).strip() for k in (c.get('keywords') or []) if str(k).strip()]
        exc = [str(e).strip() for e in (c.get('exclude') or []) if str(e).strip()]
        color = str(c.get('color', '')).strip() or DEFAULT_PALETTE[idx % len(DEFAULT_PALETTE)]
        categories.append({
            'name': cname,
            'priority': prio,
            'color': color,
            'keywords': list(dict.fromkeys(kws)),
            'exclude': list(dict.fromkeys(exc)),
        })

    norm_in = data.get('normalize') if isinstance(data.get('normalize'), dict) else {}
    exact_in = data.get('exact_map') if isinstance(data.get('exact_map'), dict) else {}
    exact_map = {str(k).strip(): str(v).strip() for k, v in exact_in.items() if str(k).strip() and str(v).strip()}

    return {
        'id': pid,
        'name': name,
        'description': str(data.get('description', '')).strip(),
        'version': int(data.get('version', 1)),
        'builtin': bool(data.get('builtin', False)),
        'normalize': {
            'strip_brackets': bool(norm_in.get('strip_brackets', True)),
            'lowercase': bool(norm_in.get('lowercase', True)),
            'halfwidth': bool(norm_in.get('halfwidth', True)),
        },
        'exact_map': exact_map,
        'categories': categories,
    }


class ProfileManager:
    """管理内置与用户自定义分类场景（Profile），线程安全且原子落盘。"""

    def __init__(self, builtin_dir: Optional[Path] = None, user_dir: Optional[Path] = None):
        self.builtin_dir = Path(builtin_dir) if builtin_dir is not None else builtin_profiles_dir()
        self.user_dir = Path(user_dir) if user_dir is not None else default_user_profiles_dir()
        self._lock = threading.RLock()
        self.last_warnings: List[str] = []

    def _load_dir(self, folder: Path, mark_builtin: bool, warnings: Optional[List[str]] = None) -> Dict[str, dict]:
        out: Dict[str, dict] = {}
        if not folder.exists():
            return out
        for f in sorted(folder.glob('*.json')):
            try:
                raw = json.loads(f.read_text(encoding='utf-8'))
                if mark_builtin:
                    raw['builtin'] = True
                prof = validate_profile(raw)
                out[prof['id']] = prof
            except Exception as e:
                if warnings is not None:
                    warnings.append(f'自定义场景配置 {f.name} 损坏已跳过：{e}')
                continue
        return out

    def list_profiles(self) -> List[dict]:
        """列出全部可用 Profile（同名用户配置自动覆盖内置预设并标记 customized）。"""
        with self._lock:
            warnings: List[str] = []
            builtins = self._load_dir(self.builtin_dir, mark_builtin=True)
            users = self._load_dir(self.user_dir, mark_builtin=False, warnings=warnings)
            self.last_warnings = warnings
            merged: Dict[str, dict] = {}
            for pid, prof in builtins.items():
                item = copy.deepcopy(prof)
                item['customized'] = False
                merged[pid] = item
            for pid, prof in users.items():
                item = copy.deepcopy(prof)
                item['builtin'] = pid in builtins
                item['customized'] = True
                merged[pid] = item
            # 固定排序：office -> warehouse -> canteen -> 自定义
            order = {'office': 0, 'warehouse': 1, 'canteen': 2}
            return sorted(merged.values(), key=lambda p: (order.get(p['id'], 100), p['name']))

    def get_profile(self, profile_id: str) -> dict:
        with self._lock:
            for prof in self.list_profiles():
                if prof['id'] == profile_id:
                    return prof
            raise KeyError(f'未找到分类场景配置：{profile_id}')

    def save_profile(self, data: dict) -> dict:
        """保存新建或修改后的 Profile 到用户可写目录（原子写入）。"""
        with self._lock:
            builtins = self._load_dir(self.builtin_dir, mark_builtin=True)
            prof = validate_profile(data)
            prof['builtin'] = prof['id'] in builtins
            self.user_dir.mkdir(parents=True, exist_ok=True)
            dst = self.user_dir / f"{prof['id']}.json"
            tmp = dst.with_suffix('.json.tmp')
            tmp.write_text(json.dumps(prof, ensure_ascii=False, indent=2), encoding='utf-8')
            os.replace(tmp, dst)
            prof['customized'] = True
            return prof

    def delete_profile(self, profile_id: str) -> bool:
        """删除用户自定义配置；若是内置预设的修改版，则等效于恢复默认。"""
        pid = str(profile_id or '').strip()
        if not pid or not _ID_RE.match(pid):
            raise ValueError('无效的 Profile ID（仅允许字母、数字、下划线或短横线）。')
        with self._lock:
            dst = (self.user_dir / f"{pid}.json").resolve()
            if dst.parent != self.user_dir.resolve():
                raise ValueError('非法的配置路径访问。')
            if dst.exists():
                dst.unlink()
                return True
            return False

    def export_profile(self, profile_id: str, dst_path: Path) -> Path:
        prof = self.get_profile(profile_id)
        out = copy.deepcopy(prof)
        out.pop('customized', None)
        Path(dst_path).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding='utf-8')
        return Path(dst_path)

    def import_profile(self, src_path: Path) -> dict:
        raw = json.loads(Path(src_path).read_text(encoding='utf-8'))
        prof = validate_profile(raw)
        return self.save_profile(prof)
