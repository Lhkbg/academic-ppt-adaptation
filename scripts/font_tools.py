#!/usr/bin/env python3
"""Font discovery and text measurement (Pillow + actual font files)."""
from __future__ import annotations

import os
import platform
import re
from pathlib import Path

from common import has_cjk, normalize_ws

try:
    from PIL import ImageFont
except Exception:  # pragma: no cover
    ImageFont = None

_FONT_EXT = {".ttf", ".ttc", ".otf", ".otc"}

CJK_FALLBACKS = [
    "Microsoft YaHei", "Microsoft YaHei UI", "SimSun", "SimHei", "DengXian",
    "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "WenQuanYi Micro Hei",
    "Arial Unicode MS", "PingFang SC", "Hiragino Sans GB", "MS Gothic",
]
LATIN_FALLBACKS = ["Arial", "Calibri", "Helvetica", "DejaVu Sans", "Liberation Sans", "Segoe UI"]

_ALIASES = {
    "微软雅黑": "Microsoft YaHei", "microsoftyahei": "Microsoft YaHei",
    "等线": "DengXian", "宋体": "SimSun", "新宋体": "NSimSun", "黑体": "SimHei",
    "楷体": "KaiTi", "仿宋": "FangSong", "思源黑体": "Source Han Sans SC",
    "思源宋体": "Source Han Serif SC", "苹方": "PingFang SC",
}


def _norm(name: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(name or "").lower())


def _strip_suffix(name: str) -> str:
    s = re.sub(r"\((TrueType|OpenType|All Res|TrueType Collection)\)", "", str(name or ""), flags=re.I)
    return s.strip()


class FontResolver:
    """Resolve font family names to files and report availability."""

    def __init__(self):
        self.families: dict[str, dict] = {}
        self.inventory: list[dict] = []
        self._load()

    # -- discovery ---------------------------------------------------------
    def _add_file(self, family: str, path: Path, style: str = "regular"):
        if not path or not Path(path).exists():
            return
        for part in re.split(r"[&,]", family):
            fam = _strip_suffix(part)
            if not fam:
                continue
            key = _norm(fam)
            rec = {"family": fam, "path": str(path), "style": style}
            cur = self.families.get(key)
            if cur is None or (cur["style"] != "regular" and style == "regular"):
                self.families[key] = rec
            self.inventory.append(rec)

    def _load(self):
        sysname = platform.system()
        if sysname == "Windows":
            self._load_windows()
        elif sysname == "Darwin":
            self._load_dir(Path("/System/Library/Fonts"), recursive=True)
            self._load_dir(Path("/Library/Fonts"), recursive=True)
            self._load_dir(Path.home() / "Library/Fonts", recursive=True)
        else:
            self._load_fc_list()
            for d in ("/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts")):
                self._load_dir(Path(d), recursive=True)
        # matplotlib ships DejaVu; useful deterministic fallback
        try:
            import matplotlib  # type: ignore
            self._load_dir(Path(matplotlib.get_data_path()) / "fonts" / "ttf", recursive=False)
        except Exception:
            pass

    def _load_windows(self):
        fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        user_dir = Path.home() / "AppData" / "Local" / "Microsoft" / "Windows" / "Fonts"
        try:
            import winreg  # type: ignore
            for hive, sub in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                              (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")):
                try:
                    with winreg.OpenKey(hive, sub) as key:
                        i = 0
                        while True:
                            try:
                                name, filename, _ = winreg.EnumValue(key, i)
                            except OSError:
                                break
                            i += 1
                            fp = Path(filename)
                            if not fp.is_absolute():
                                fp = fonts_dir / filename
                                if not fp.exists():
                                    fp = user_dir / filename
                            if fp.suffix.lower() in _FONT_EXT:
                                low = fp.name.lower()
                                style = "regular"
                                if re.search(r"(bold|bd|heavy|black)", low):
                                    style = "bold"
                                if re.search(r"(italic|ital|oblique)", low):
                                    style = "italic"
                                self._add_file(name, fp, style)
                except OSError:
                    continue
        except Exception:
            pass
        self._load_dir(fonts_dir, recursive=False)
        self._load_dir(user_dir, recursive=False)

    def _load_fc_list(self):
        try:
            import subprocess
            out = subprocess.run(["fc-list", "--format", "%{family}|%{file}\n"], capture_output=True,
                                 text=True, timeout=15).stdout
            for line in out.splitlines():
                if "|" in line:
                    fam, path = line.split("|", 1)
                    self._add_file(fam, Path(path.strip()))
        except Exception:
            pass

    def _load_dir(self, d: Path, recursive=False):
        if not d or not Path(d).exists():
            return
        it = Path(d).rglob("*") if recursive else Path(d).glob("*")
        for p in it:
            if p.suffix.lower() in _FONT_EXT and p.is_file():
                # derive family from filename; only used when registry/fc-list misses
                stem = re.sub(r"[-_ ]?(regular|bold|italic|light|medium|semibold|black|thin|condensed)$", "",
                              p.stem, flags=re.I)
                if _norm(stem) not in self.families:
                    self._add_file(stem, p, "regular")
                # also map the raw stem
                if _norm(p.stem) not in self.families:
                    self._add_file(p.stem, p, "regular")

    # -- lookup ------------------------------------------------------------
    def get(self, family: str):
        if not family:
            return None
        fam = _ALIASES.get(str(family).strip().lower(), family)
        key = _norm(fam)
        if key in self.families:
            return self.families[key]
        # strip common suffixes like " Light"
        base = re.sub(r"\s+(Light|Regular|Bold|Semibold|SemiBold|Medium|Thin|Condensed)$", "", str(fam))
        key2 = _norm(base)
        if key2 in self.families:
            return self.families[key2]
        return None

    def path_for(self, family: str, text: str = "") -> str | None:
        hit = self.get(family)
        if hit:
            return hit["path"]
        pool = CJK_FALLBACKS if has_cjk(text) else LATIN_FALLBACKS
        for cand in pool:
            hit = self.get(cand)
            if hit and (not has_cjk(text) or self._supports_cjk(hit["path"])):
                return hit["path"]
        return None

    def _supports_cjk(self, path: str) -> bool:
        # file-name heuristics for common CJK fonts; avoids parsing cmap
        low = Path(path).name.lower()
        keys = ("msyh", "simsun", "simhei", "simkai", "simfang", "deng", "noto", "sourcehan", "wqy",
                "arialuni", "pingfang", "hiragino", "ming", "gothic", "malgun", "yahei", "nsimsun")
        return any(k in low for k in keys)

    def family_for_file(self, path: str) -> str | None:
        low = Path(path).name.lower()
        for key, rec in self.families.items():
            if Path(rec["path"]).name.lower() == low:
                return rec["family"]
        return None

    def availability(self, families: list[str]) -> dict:
        out = {}
        for fam in sorted({f for f in families if f}):
            hit = self.get(fam)
            out[fam] = {"available": bool(hit), "file": hit["path"] if hit else None}
        return out

    def summary(self) -> dict:
        uniq = sorted({r["family"] for r in self.inventory if r.get("family")})
        return {"family_count": len(uniq), "file_count": len({r["path"] for r in self.inventory}),
                "platform": platform.system()}


class FontMeasurer:
    """Measure text width in points with real font files; fallback records uncertainty."""

    def __init__(self, resolver: FontResolver | None = None, scale: int = 10):
        self.resolver = resolver or FontResolver()
        self.scale = scale
        self._cache: dict[tuple[str, int], object] = {}
        self._missing: set[str] = set()

    def _load(self, path: str, size_pt: float):
        px = max(4, int(round(size_pt * self.scale)))
        key = (path, px)
        if key not in self._cache:
            if ImageFont is None:
                self._cache[key] = None
            else:
                try:
                    self._cache[key] = ImageFont.truetype(path, px)
                except Exception:
                    self._cache[key] = None
        return self._cache[key]

    def width_pt(self, text: str, family: str, size_pt: float, bold: bool = False):
        """Return (width_pt, used_fallback)."""
        text = str(text or "")
        if not text:
            return 0.0, False
        path = self.resolver.path_for(family, text)
        if path:
            font = self._load(path, size_pt)
            if font is not None:
                try:
                    w = float(font.getlength(text)) / self.scale
                    return w * (1.03 if bold else 1.0), False
                except Exception:
                    pass
        # conservative estimate when no font is available (recorded as fallback)
        self._missing.add(family or "<none>")
        cjk = sum(1 for ch in text if has_cjk(ch))
        other = len(text) - cjk
        return (cjk * 1.0 + other * 0.55) * size_pt * (1.03 if bold else 1.0), True

    def wrap_lines(self, text: str, family: str, size_pt: float, avail_width_pt: float,
                   bold: bool = False) -> tuple[list[str], bool]:
        """Greedy wrap; returns lines and whether a fallback estimate was used."""
        used_fb = False
        lines: list[str] = []
        for hard in str(text or "").split("\n"):
            hard = hard.rstrip()
            if not hard.strip():
                lines.append("")
                continue
            tokens = re.findall(r"[\u3400-\u4dbf\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]|[^\s\u3400-\u4dbf\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]+|\s+", hard)
            cur = ""
            cur_w = 0.0
            for tok in tokens:
                if not tok.strip():
                    if cur and not cur.endswith(" "):
                        cur += " "
                    continue
                w, fb = self.width_pt(tok, family, size_pt, bold)
                used_fb = used_fb or fb
                space_w = 0.0
                if cur and not cur.endswith(" ") and not has_cjk(tok[0]):
                    space_w, _ = self.width_pt(" ", family, size_pt, bold)
                if cur and cur_w + space_w + w > avail_width_pt:
                    lines.append(cur.rstrip())
                    cur = tok
                    cur_w = w
                else:
                    if cur and space_w:
                        cur += " "
                        cur_w += space_w
                    cur += tok
                    cur_w += w
            lines.append(cur.rstrip())
        return lines, used_fb

    def missing_families(self) -> list[str]:
        return sorted(self._missing)


def font_inventory_for_profile(resolver: FontResolver) -> dict:
    return {"summary": resolver.summary(), "families": sorted({r["family"] for r in resolver.inventory if r.get("family")})}
