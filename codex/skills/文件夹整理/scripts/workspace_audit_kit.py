# -*- coding: utf-8 -*-
"""
文件夹整理通用工具库（workspace_audit_kit.py）
提供科研/工程项目自包含总汇工作区构建所需的 8 项标准能力：
  1. inventory      只读盘点多个源目录的文件数、体积与同名副本时间戳对比；
  2. scan-deps      扫描 .py / .ps1 脚本中的跨目录相对路径、import 与外部路径隐患；
  3. copy-tree      高速无损只读复制（copy2 保留时间戳，自动跳过缓存与临时目录）；
  4. verify-scripts 对核心 Python 脚本执行 AST 语法体检并核对成对本地依赖文件；
  5. find-python    自动探测已安装指定依赖包（如 pandas/docx/openpyxl/reportlab）的 Python 解释器；
  6. verify-pptx    校验 PPTX 宿主机可读性、<p:sldIdLst> 实际播放顺序、原生图表与内嵌工作簿数量；
  7. manifest       生成全工作区 SHA-256 清单 CSV（UTF-8 BOM）与分目录统计 JSON；
  8. refresh-entry  在同步更新单文件（如根目录总说明）后局部刷新其在 SHA-256 清单中的条目。
"""
from __future__ import annotations

import argparse
import ast
import csv
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

DEFAULT_SKIP_DIRS = {"__pycache__", ".venv", ".idea", ".qa", ".制作", ".git"}
DEFAULT_SKIP_PREFIXES = (".chart-data-",)
DEFAULT_SKIP_SUFFIXES = (".pyc", ".pyo")

DEP_KEYWORDS = (
    "Path(", "parent", "parents[", "PSScriptRoot", "import ", "from ",
    ".gemini", "DEFAULT_KIT", "ROOT", "BASE_DIR", "Join-Path",
)


def sha256_file(path: Path) -> str:
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def should_skip_dir(name: str, extra_skip: Iterable[str] = ()) -> bool:
    if name in DEFAULT_SKIP_DIRS or name in set(extra_skip):
        return True
    return any(name.startswith(pref) for pref in DEFAULT_SKIP_PREFIXES)


def should_skip_file(name: str) -> bool:
    return any(name.endswith(suf) for suf in DEFAULT_SKIP_SUFFIXES)


def copy_file_safe(src: Path, dst: Path) -> int:
    if not src.is_file():
        raise FileNotFoundError(f"Missing source file: {src}")
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    return dst.stat().st_size


def copy_tree_clean(src_dir: Path, dst_dir: Path, *, extra_skip: Iterable[str] = ()) -> dict:
    """只读无损复制整个目录树，自动过滤缓存/临时目录与 .pyc。"""
    if not src_dir.is_dir():
        raise FileNotFoundError(f"Missing source directory: {src_dir}")
    files_copied = 0
    bytes_copied = 0
    for root, dirs, files in os.walk(src_dir):
        dirs[:] = sorted(d for d in dirs if not should_skip_dir(d, extra_skip))
        rel = Path(root).relative_to(src_dir)
        target_dir = dst_dir / rel
        target_dir.mkdir(parents=True, exist_ok=True)
        for fn in sorted(files):
            if should_skip_file(fn):
                continue
            bytes_copied += copy_file_safe(Path(root) / fn, target_dir / fn)
            files_copied += 1
    return {"files": files_copied, "bytes": bytes_copied}


def inventory_dirs(paths: list[Path], watch_names: list[str] | None = None) -> dict:
    """只读统计各候选目录体量，并列出重点同名文件的多副本对比。"""
    watch = set(watch_names or [])
    summary = {}
    duplicates: dict[str, list[dict]] = {}
    for p in paths:
        if not p.exists():
            summary[str(p)] = {"exists": False}
            continue
        if p.is_file():
            st = p.stat()
            summary[str(p)] = {
                "exists": True, "type": "file", "bytes": st.st_size,
                "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            }
            continue
        cnt = 0
        total = 0
        for root, dirs, files in os.walk(p):
            dirs[:] = [d for d in dirs if not should_skip_dir(d)]
            for fn in files:
                if should_skip_file(fn):
                    continue
                fp = Path(root) / fn
                try:
                    st = fp.stat()
                except OSError:
                    continue
                cnt += 1
                total += st.st_size
                if fn in watch:
                    duplicates.setdefault(fn, []).append({
                        "path": str(fp),
                        "bytes": st.st_size,
                        "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    })
        summary[str(p)] = {
            "exists": True, "type": "dir", "files": cnt,
            "bytes": total, "gb": round(total / 1024**3, 3),
        }
    return {"directories": summary, "watched_files": duplicates}


def scan_script_deps(scripts: list[Path], max_lines: int = 80) -> dict:
    """快速扫描脚本前部关键路径引用与 import 语句，识别搬迁断链隐患。"""
    result = {}
    for s in scripts:
        if not s.is_file():
            result[str(s)] = {"exists": False}
            continue
        lines = s.read_text(encoding="utf-8-sig", errors="ignore").splitlines()[:max_lines]
        hits = []
        for idx, line in enumerate(lines, 1):
            if any(k in line for k in DEP_KEYWORDS):
                hits.append(f"L{idx:02d}: {line.strip()[:140]}")
        result[str(s)] = {"exists": True, "hits": hits}
    return result


def verify_scripts_and_pairs(py_files: list[Path], pairs: list[tuple[Path, Path]] | None = None) -> dict:
    """执行 Python AST 语法解析，并验证成对本地依赖文件全部存在。"""
    parsed = []
    for pf in py_files:
        if not pf.is_file():
            raise FileNotFoundError(f"Missing Python script: {pf}")
        ast.parse(pf.read_text(encoding="utf-8-sig"), filename=str(pf))
        parsed.append(str(pf))
    checked_pairs = []
    for src, dep in (pairs or []):
        if not src.is_file() or not dep.is_file():
            raise FileNotFoundError(f"Broken local dependency pair: {src} -> {dep}")
        checked_pairs.append([str(src), str(dep)])
    return {"ast_ok": len(parsed), "pairs_ok": len(checked_pairs)}


def build_manifest(workspace: Path, output_dir: Path) -> dict:
    """扫描工作区生成全量 SHA-256 清单 CSV 与分目录体积统计 JSON。"""
    t0 = time.time()
    output_dir.mkdir(parents=True, exist_ok=True)
    csv_path = output_dir / "全工作区文件SHA256清单.csv"
    json_path = output_dir / "全工作区汇总统计.json"

    rows = []
    top_stats: dict[str, dict[str, int]] = {}
    total_bytes = 0
    for root, dirs, files in os.walk(workspace):
        dirs[:] = sorted(d for d in dirs if not should_skip_dir(d))
        for fn in sorted(files):
            if should_skip_file(fn):
                continue
            fp = Path(root) / fn
            if output_dir == fp.parent or output_dir in fp.parents:
                continue
            rel = fp.relative_to(workspace).as_posix()
            sz = fp.stat().st_size
            sha = sha256_file(fp)
            rows.append((rel, sz, sha))
            total_bytes += sz
            top = rel.split("/")[0]
            rec = top_stats.setdefault(top, {"files": 0, "bytes": 0})
            rec["files"] += 1
            rec["bytes"] += sz

    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["相对路径", "字节大小", "SHA256"])
        w.writerows(rows)

    summary = {
        "workspace": str(workspace),
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "elapsed_seconds": round(time.time() - t0, 2),
        "total_files": len(rows),
        "total_bytes": total_bytes,
        "total_gb": round(total_bytes / 1024**3, 3),
        "top_level_breakdown": {
            k: {"files": v["files"], "mb": round(v["bytes"] / 1024**2, 2)}
            for k, v in sorted(top_stats.items())
        },
    }
    json_path.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    return summary


def refresh_manifest_entry(workspace: Path, csv_path: Path, rel_posix: str) -> dict:
    """在同步更新某个单文件（如根目录总说明）后，局部刷新其在 SHA-256 清单中的记录。"""
    target = workspace / rel_posix
    if not target.is_file():
        raise FileNotFoundError(f"File not found for refresh: {target}")
    new_sz = target.stat().st_size
    new_sha = sha256_file(target)
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    updated = False
    for row in rows[1:]:
        if row and row[0] == rel_posix:
            row[1] = str(new_sz)
            row[2] = new_sha
            updated = True
            break
    if not updated:
        rows.append([rel_posix, str(new_sz), new_sha])
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    return {"rel_path": rel_posix, "bytes": new_sz, "sha256": new_sha, "updated_existing": updated}


def find_python_with_packages(packages: list[str], extra_roots: list[Path] | None = None) -> dict:
    """探测本机已安装指定 Python 依赖包的可用解释器，避免默认 python 缺包报错。"""
    home = Path.home()
    candidates: list[Path] = [Path(sys.executable)]
    for cmd_name in ("python", "python3"):
        found = shutil.which(cmd_name)
        if found:
            candidates.append(Path(found))
    known_paths = [
        home / ".cache/codex-runtimes/codex-primary-runtime/dependencies/python/python.exe",
        home / ".dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/python.exe",
        Path("D:/python/python.exe"),
    ]
    candidates.extend(known_paths)
    search_roots = [
        home / "AppData/Local/Programs/Python",
        home / "anaconda3",
        home / "miniconda3",
        *(extra_roots or []),
    ]
    for root in search_roots:
        if root.is_dir():
            for match in root.rglob("python.exe"):
                if "venv\\scripts\\nt\\" not in str(match).lower():
                    candidates.append(match)

    seen = set()
    uniq: list[Path] = []
    for c in candidates:
        try:
            rc = c.resolve()
        except OSError:
            continue
        if rc.is_file() and str(rc).lower() not in seen:
            seen.add(str(rc).lower())
            uniq.append(rc)

    import_stmt = "; ".join(f"import {pkg}" for pkg in packages) if packages else "pass"
    matched: list[str] = []
    checked: list[dict] = []
    for exe in uniq:
        try:
            r = subprocess.run(
                [str(exe), "-c", import_stmt],
                capture_output=True, text=True, timeout=10,
            )
            ok = r.returncode == 0
            checked.append({"python": str(exe), "ok": ok})
            if ok:
                matched.append(str(exe))
        except Exception as exc:
            checked.append({"python": str(exe), "ok": False, "error": str(exc)})
    return {
        "required_packages": packages,
        "recommended": matched[0] if matched else None,
        "matched": matched,
        "checked_count": len(checked),
    }


def verify_pptx_integrity(pptx_path: Path, *, min_charts: int = 0, min_embeddings: int = 0) -> dict:
    """验证 PPTX 可读性、实际播放顺序（<p:sldIdLst>）、原生图表与内嵌工作簿数量。"""
    if not pptx_path.is_file():
        raise FileNotFoundError(f"Missing PPTX file: {pptx_path}")
    ns = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    rid_attr = f"{{{ns['r']}}}id"
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        rels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rmap = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
        charts = sorted(n for n in names if re.search(r"(^|/)charts/chart[^/]*\.xml$", n))
        embeddings = sorted(n for n in names if n.startswith("ppt/embeddings/") and not n.endswith("/"))

        sld_ids = pres.findall(".//p:sldIdLst/p:sldId", ns)
        playback = []
        for idx, el in enumerate(sld_ids, 1):
            rid = el.attrib[rid_attr]
            target = rmap[rid].lstrip("/")
            if not target.startswith("ppt/"):
                target = "ppt/" + target
            if target not in names:
                raise KeyError(f"Broken slide reference at playback index {idx}: {target}")
            txt = " ".join(t.strip() for t in ET.fromstring(zf.read(target)).itertext() if t.strip())
            playback.append({"page": idx, "part": target.split("/")[-1], "preview": txt[:72]})

    if len(charts) < min_charts:
        raise AssertionError(f"Native chart count {len(charts)} < expected minimum {min_charts}")
    if len(embeddings) < min_embeddings:
        raise AssertionError(f"Embedded workbook count {len(embeddings)} < expected minimum {min_embeddings}")
    return {
        "file": str(pptx_path),
        "bytes": pptx_path.stat().st_size,
        "readable": True,
        "playback_slides": len(playback),
        "native_charts": len(charts),
        "embedded_files": len(embeddings),
        "slides": playback,
    }


def main():
    parser = argparse.ArgumentParser(description="文件夹整理通用盘点、复制与校验工具")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_inv = sub.add_parser("inventory", help="只读统计目录体量并核对同名多副本时间戳")
    p_inv.add_argument("paths", nargs="+", type=Path)
    p_inv.add_argument("--watch", nargs="*", default=[])

    p_dep = sub.add_parser("scan-deps", help="扫描脚本跨目录路径与 import 依赖")
    p_dep.add_argument("scripts", nargs="+", type=Path)
    p_dep.add_argument("--lines", type=int, default=80)

    p_cp = sub.add_parser("copy-tree", help="无损过滤复制目录树")
    p_cp.add_argument("src", type=Path)
    p_cp.add_argument("dst", type=Path)

    p_ver = sub.add_parser("verify-scripts", help="校验 Python AST 语法与成对依赖")
    p_ver.add_argument("--py", nargs="+", type=Path, required=True)
    p_ver.add_argument("--pair", nargs=2, action="append", type=Path, default=[])

    p_py = sub.add_parser("find-python", help="自动探测装齐指定依赖包的 Python 解释器")
    p_py.add_argument("--pkgs", nargs="*", default=["pandas", "docx", "openpyxl"])
    p_py.add_argument("--extra-root", nargs="*", type=Path, default=[])

    p_ppt = sub.add_parser("verify-pptx", help="验真 PPTX 可读性、播放页序、原生图表与内嵌工作簿")
    p_ppt.add_argument("pptx", type=Path)
    p_ppt.add_argument("--min-charts", type=int, default=0)
    p_ppt.add_argument("--min-embeddings", type=int, default=0)

    p_man = sub.add_parser("manifest", help="生成全工作区 SHA-256 清单与分目录统计")
    p_man.add_argument("workspace", type=Path)
    p_man.add_argument("output_dir", type=Path)

    p_ref = sub.add_parser("refresh-entry", help="刷新 SHA-256 清单中的单个文件条目")
    p_ref.add_argument("workspace", type=Path)
    p_ref.add_argument("csv_path", type=Path)
    p_ref.add_argument("rel_posix", type=str)

    args = parser.parse_args()
    if args.cmd == "inventory":
        out = inventory_dirs(args.paths, args.watch)
    elif args.cmd == "scan-deps":
        out = scan_script_deps(args.scripts, args.lines)
    elif args.cmd == "copy-tree":
        out = copy_tree_clean(args.src, args.dst)
    elif args.cmd == "verify-scripts":
        out = verify_scripts_and_pairs(args.py, [(a, b) for a, b in args.pair])
    elif args.cmd == "find-python":
        out = find_python_with_packages(args.pkgs, args.extra_root)
    elif args.cmd == "verify-pptx":
        out = verify_pptx_integrity(args.pptx, min_charts=args.min_charts, min_embeddings=args.min_embeddings)
    elif args.cmd == "manifest":
        out = build_manifest(args.workspace, args.output_dir)
    else:
        out = refresh_manifest_entry(args.workspace, args.csv_path, args.rel_posix)
    print(json.dumps(out, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
