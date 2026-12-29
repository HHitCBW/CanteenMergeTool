# -*- coding: utf-8 -*-
"""应用内静默检测、安全下载、SHA-256 校验与 Windows 自更新模块（v1.3.9，纯标准库零依赖）。

设计原则：
1. 纯应用内完成检测、下载与热替换重启，不跳转外部浏览器；
2. 零外部依赖（仅用 Python 标准库 urllib / hashlib / json / subprocess / tempfile）；
3. 启动静默检测失败时零干扰，不影响工具纯离线使用；
4. 安全兜底：支持直连 GitHub 与国内镜像自动回退；存在官方 SHA-256 时严格校验，无 SHA-256 时禁止走第三方镜像；
5. 支持任意中文/英文路径替换，替换失败自动回滚旧版本备份。
"""
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import urllib.error
import urllib.request
from typing import Callable, Dict, List, Optional, Tuple

GITHUB_OWNER = 'HHitCBW'
GITHUB_REPO = 'CanteenMergeTool'
RELEASES_API_URL = f'https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest'

# 国内加速镜像前缀（仅在具备官方 SHA-256 校验值时启用回退，防止第三方篡改）
MIRROR_PREFIXES = (
    'https://ghfast.top/',
    'https://gh-proxy.com/',
)

_VER_RE = re.compile(r'^\s*v?(\d+)\.(\d+)\.(\d+)(?:[-._]?(alpha|beta|rc)\.?(\d*))?\s*$', re.IGNORECASE)
_SHA256_BODY_RE = re.compile(r'sha[-_ ]?256[^\da-fA-F]{0,12}([0-9a-fA-F]{64})', re.IGNORECASE)
_PRE_RANK = {'alpha': 1, 'beta': 2, 'rc': 3}


def parse_version(ver: str) -> Tuple[int, int, int, int, int]:
    """将版本号解析为可比较的五元组 (major, minor, patch, stage_rank, pre_num)。

    正式版 stage_rank=10，高于同主版本号的 alpha(1)/beta(2)/rc(3)，例如：
    v1.3.9 > v1.3.8 > v1.3.8-beta > v1.3.6
    """
    m = _VER_RE.match(str(ver or ''))
    if not m:
        nums = [int(x) for x in re.findall(r'\d+', str(ver or ''))[:3]]
        while len(nums) < 3:
            nums.append(0)
        return (nums[0], nums[1], nums[2], 0, 0)
    major, minor, patch = int(m.group(1)), int(m.group(2)), int(m.group(3))
    pre_tag = (m.group(4) or '').lower()
    if not pre_tag:
        return (major, minor, patch, 10, 0)
    pre_num = int(m.group(5)) if m.group(5) else 0
    return (major, minor, patch, _PRE_RANK.get(pre_tag, 0), pre_num)


def is_newer_version(remote_ver: str, current_ver: str) -> bool:
    """判断远端版本是否严格新于当前版本。"""
    return parse_version(remote_ver) > parse_version(current_ver)


def _extract_sha256(asset: dict, release_body: str) -> str:
    """从 GitHub Release Asset digest 或正文中提取 64 位 SHA-256 校验值。"""
    digest = str(asset.get('digest') or '').strip()
    if digest.lower().startswith('sha256:'):
        cand = digest.split(':', 1)[1].strip().lower()
        if re.fullmatch(r'[0-9a-f]{64}', cand):
            return cand
    m = _SHA256_BODY_RE.search(str(release_body or ''))
    if m:
        return m.group(1).lower()
    return ''


def _pick_windows_exe_asset(assets: List[dict]) -> Optional[dict]:
    """优先挑选 win64 .exe 资产，其次任意 .exe 资产。"""
    exe_assets = [
        a for a in (assets or [])
        if isinstance(a, dict)
        and str(a.get('name', '')).lower().endswith('.exe')
        and str(a.get('browser_download_url', '')).startswith('https://')
    ]
    if not exe_assets:
        return None
    for a in exe_assets:
        low = str(a.get('name', '')).lower()
        if 'win64' in low or 'windows' in low:
            return a
    return exe_assets[0]


def parse_release_payload(payload: dict, current_version: str) -> dict:
    """解析 GitHub Releases Latest JSON 响应，返回标准更新描述结构。"""
    if not isinstance(payload, dict):
        raise ValueError('更新元数据格式无效')
    tag = str(payload.get('tag_name') or '').strip()
    if not tag:
        raise ValueError('未获取到远端版本号')
    body = str(payload.get('body') or '').strip()
    name = str(payload.get('name') or tag).strip()
    published_at = str(payload.get('published_at') or '').strip()
    asset = _pick_windows_exe_asset(payload.get('assets') or [])

    download_url = str(asset.get('browser_download_url') or '') if asset else ''
    asset_name = str(asset.get('name') or '') if asset else ''
    asset_size = int(asset.get('size') or 0) if asset else 0
    sha256 = _extract_sha256(asset or {}, body)

    has_update = is_newer_version(tag, current_version)
    return {
        'has_update': has_update,
        'current_version': current_version,
        'latest_version': tag,
        'release_name': name,
        'published_at': published_at,
        'notes': body,
        'asset_name': asset_name,
        'asset_size': asset_size,
        'download_url': download_url,
        'sha256': sha256,
        'can_auto_download': bool(download_url),
        'is_frozen': bool(getattr(sys, 'frozen', False)),
    }


def _http_get_json(url: str, timeout: float = 8.0) -> dict:
    req = urllib.request.Request(
        url,
        headers={
            'Accept': 'application/vnd.github+json',
            'User-Agent': f'{GITHUB_REPO}-Updater/1.3.9',
            'X-GitHub-Api-Version': '2022-11-28',
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode('utf-8', errors='replace')
        return json.loads(raw)


def check_for_updates(current_version: str, timeout: float = 8.0) -> dict:
    """检查 GitHub Latest Release，返回标准更新结果（不弹窗、不打开浏览器）。"""
    try:
        payload = _http_get_json(RELEASES_API_URL, timeout=timeout)
        info = parse_release_payload(payload, current_version)
        return {'ok': True, 'info': info}
    except urllib.error.HTTPError as e:
        if e.code == 403:
            return {'ok': False, 'error': 'GitHub 接口请求频率受限，请稍后再试'}
        if e.code == 404:
            return {'ok': False, 'error': '未找到正式发布版本'}
        return {'ok': False, 'error': f'检查更新失败（HTTP {e.code}）'}
    except Exception as e:
        return {'ok': False, 'error': f'网络连接失败（纯离线环境下可忽略）：{e}'}


def build_download_candidates(download_url: str, expected_sha256: str) -> List[Tuple[str, str]]:
    """构造下载候选列表 [(来源标签, URL), ...]。

    仅在存在官方 SHA-256 校验值时启用国内镜像回退，保证文件完整性 100% 可验证。
    """
    url = str(download_url or '').strip()
    if not url.startswith('https://'):
        return []
    candidates: List[Tuple[str, str]] = [('GitHub 官方源', url)]
    if expected_sha256 and re.fullmatch(r'[0-9a-fA-F]{64}', expected_sha256):
        for idx, prefix in enumerate(MIRROR_PREFIXES, 1):
            candidates.append((f'国内加速镜像 {idx}', prefix + url))
    return candidates


def download_update_file(
    download_url: str,
    asset_name: str,
    expected_sha256: str = '',
    expected_size: int = 0,
    dest_dir: Optional[Path] = None,
    progress_cb: Optional[Callable[[dict], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    timeout: float = 20.0,
) -> dict:
    """流式下载更新包并校验 SHA-256，支持直连失败自动切国内加速镜像。"""
    candidates = build_download_candidates(download_url, expected_sha256)
    if not candidates:
        raise ValueError('无效的更新下载地址')

    work_dir = Path(dest_dir) if dest_dir is not None else (Path(tempfile.gettempdir()) / 'CanteenMergeTool_update')
    work_dir.mkdir(parents=True, exist_ok=True)
    safe_name = re.sub(r'[\\/:*?"<>|]+', '_', str(asset_name or 'CanteenMergeTool_update.exe')).strip() or 'CanteenMergeTool_update.exe'
    final_path = work_dir / safe_name
    part_path = work_dir / (safe_name + '.part')

    last_err = None
    for source_label, url in candidates:
        if cancel_event and cancel_event.is_set():
            raise RuntimeError('已取消下载')
        if part_path.exists():
            try:
                part_path.unlink()
            except Exception:
                pass
        try:
            if progress_cb:
                progress_cb({
                    'stage': 'connecting',
                    'source': source_label,
                    'downloaded': 0,
                    'total': expected_size,
                    'percent': 0,
                })
            req = urllib.request.Request(
                url,
                headers={'User-Agent': f'{GITHUB_REPO}-Updater/1.3.9'},
            )
            hasher = hashlib.sha256()
            downloaded = 0
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                hdr_len = resp.headers.get('Content-Length')
                total = int(hdr_len) if hdr_len and hdr_len.isdigit() else int(expected_size or 0)
                with open(part_path, 'wb') as f:
                    last_pct = -1
                    while True:
                        if cancel_event and cancel_event.is_set():
                            raise RuntimeError('已取消下载')
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        f.write(chunk)
                        hasher.update(chunk)
                        downloaded += len(chunk)
                        pct = int(min(99, downloaded * 100 / total)) if total > 0 else 0
                        if progress_cb and (pct != last_pct or downloaded == total):
                            last_pct = pct
                            progress_cb({
                                'stage': 'downloading',
                                'source': source_label,
                                'downloaded': downloaded,
                                'total': total,
                                'percent': pct,
                            })

            if downloaded <= 0:
                raise IOError('下载文件为空')

            actual_sha = hasher.hexdigest().lower()
            if expected_sha256:
                if progress_cb:
                    progress_cb({
                        'stage': 'verifying',
                        'source': source_label,
                        'downloaded': downloaded,
                        'total': downloaded,
                        'percent': 100,
                    })
                if actual_sha != expected_sha256.lower():
                    raise ValueError(f'SHA-256 校验失败（预期 {expected_sha256[:12]}…，实际 {actual_sha[:12]}…）')

            os.replace(part_path, final_path)
            return {
                'path': str(final_path),
                'size': downloaded,
                'sha256': actual_sha,
                'verified': bool(expected_sha256),
                'source': source_label,
            }
        except Exception as e:
            last_err = f'{source_label}: {e}'
            if part_path.exists():
                try:
                    part_path.unlink()
                except Exception:
                    pass
            if cancel_event and cancel_event.is_set():
                raise RuntimeError('已取消下载') from e
            continue

    raise RuntimeError(f'所有下载源均失败：{last_err}')


def build_replace_script(current_exe: Path, new_exe: Path, pid: int) -> str:
    """生成 Windows 自替换批处理脚本内容（等待进程退出 → 备份旧版 → 替换 → 启动新版）。"""
    cur_s = str(current_exe)
    new_s = str(new_exe)
    bak_s = str(current_exe) + '.old'
    return (
        '@echo off\r\n'
        'chcp 65001 >nul 2>nul\r\n'
        'setlocal\r\n'
        f'set "TARGET={cur_s}"\r\n'
        f'set "NEWEXE={new_s}"\r\n'
        f'set "BACKUP={bak_s}"\r\n'
        f'set "PID={int(pid)}"\r\n'
        'set /a RETRY=0\r\n'
        ':waitloop\r\n'
        'tasklist /FI "PID eq %PID%" 2>nul | find "%PID%" >nul\r\n'
        'if not errorlevel 1 (\r\n'
        '  set /a RETRY+=1\r\n'
        '  if %RETRY% LSS 40 (\r\n'
        '    ping -n 1 -w 500 127.0.0.1 >nul\r\n'
        '    goto waitloop\r\n'
        '  )\r\n'
        ')\r\n'
        'ping -n 1 -w 400 127.0.0.1 >nul\r\n'
        'if exist "%BACKUP%" del /F /Q "%BACKUP%" >nul 2>nul\r\n'
        'move /Y "%TARGET%" "%BACKUP%" >nul 2>nul\r\n'
        'if errorlevel 1 goto fail\r\n'
        'move /Y "%NEWEXE%" "%TARGET%" >nul 2>nul\r\n'
        'if errorlevel 1 (\r\n'
        '  move /Y "%BACKUP%" "%TARGET%" >nul 2>nul\r\n'
        '  goto fail\r\n'
        ')\r\n'
        'start "" "%TARGET%"\r\n'
        'ping -n 2 -w 500 127.0.0.1 >nul\r\n'
        'del /F /Q "%BACKUP%" >nul 2>nul\r\n'
        'del /F /Q "%~f0" >nul 2>nul\r\n'
        'exit /b 0\r\n'
        ':fail\r\n'
        'exit /b 1\r\n'
    )


def apply_downloaded_update(downloaded_exe: str) -> dict:
    """触发应用内热替换并重启；若处于源码开发模式则仅返回安装包路径。"""
    new_p = Path(downloaded_exe).resolve()
    if not new_p.is_file():
        raise FileNotFoundError(f'更新文件不存在：{downloaded_exe}')

    if not getattr(sys, 'frozen', False):
        return {
            'applied': False,
            'source_mode': True,
            'path': str(new_p),
            'message': f'当前为源码运行模式，新版本 EXE 已下载并校验通过：{new_p}',
        }

    current_exe = Path(sys.executable).resolve()
    # 先测试当前 exe 所在目录是否可写，避免启动脚本后静默失败
    probe = current_exe.parent / f'.cmt_update_probe_{os.getpid()}.tmp'
    try:
        probe.write_text('ok', encoding='utf-8')
        probe.unlink()
    except Exception as e:
        raise PermissionError(
            f'当前程序目录无写入权限（{current_exe.parent}），请将软件移至普通目录或手动替换：{new_p}'
        ) from e

    script_dir = new_p.parent
    bat_path = script_dir / f'apply_update_{os.getpid()}.bat'
    bat_path.write_text(build_replace_script(current_exe, new_p, os.getpid()), encoding='utf-8')

    creationflags = 0
    if os.name == 'nt':
        creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0) | getattr(subprocess, 'DETACHED_PROCESS', 0)
    subprocess.Popen(
        ['cmd', '/c', str(bat_path)],
        cwd=str(script_dir),
        creationflags=creationflags,
        close_fds=True,
    )
    return {
        'applied': True,
        'source_mode': False,
        'target': str(current_exe),
        'script': str(bat_path),
    }


def cleanup_stale_backup():
    """启动时顺手清理上次热更新残留的 .old 备份文件（静默忽略异常）。"""
    if not getattr(sys, 'frozen', False):
        return
    try:
        bak = Path(str(Path(sys.executable).resolve()) + '.old')
        if bak.exists():
            bak.unlink()
    except Exception:
        pass
