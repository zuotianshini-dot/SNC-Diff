"""检测本机 Microsoft Office 与 WPS Office。"""

from __future__ import annotations

import glob
import os
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Protocol


MS_WORD_PROGIDS = ("Word.Application",)
MS_EXCEL_PROGIDS = ("Excel.Application",)
MS_PPT_PROGIDS = ("PowerPoint.Application",)
WPS_WORD_PROGIDS = ("KWPS.Application", "WPS.Application")
WPS_EXCEL_PROGIDS = ("KET.Application", "ET.Application")
WPS_PPT_PROGIDS = ("KWPP.Application", "WPP.Application")

ENGINE_AUTO = "auto"
ENGINE_WPS = "wps"
ENGINE_MICROSOFT = "microsoft"
ENGINE_BUILTIN = "builtin"

ENGINE_LABELS_ZH = {
    ENGINE_AUTO: "自动",
    ENGINE_WPS: "WPS Office",
    ENGINE_MICROSOFT: "Microsoft Office",
    ENGINE_BUILTIN: "内置解析器",
}


class DetectionBackend(Protocol):
    def is_windows(self) -> bool: ...
    def env(self, name: str) -> str | None: ...
    def path_exists(self, path: str) -> bool: ...
    def glob(self, pattern: str) -> list[str]: ...
    def registry_has(self, hive: str, path: str) -> bool: ...
    def registry_get(self, hive: str, path: str, name: str = "") -> str | None: ...
    def progid_registered(self, progid: str) -> bool: ...


class SystemDetectionBackend:
    """真实系统探测：注册表、路径、COM ProgID。"""

    def is_windows(self) -> bool:
        return sys.platform == "win32"

    def env(self, name: str) -> str | None:
        return os.environ.get(name)

    def path_exists(self, path: str) -> bool:
        return Path(path).exists()

    def glob(self, pattern: str) -> list[str]:
        return glob.glob(pattern)

    def registry_has(self, hive: str, path: str) -> bool:
        if not self.is_windows():
            return False
        try:
            import winreg

            root = _hive(winreg, hive)
            with winreg.OpenKey(root, path):
                return True
        except OSError:
            return False

    def registry_get(self, hive: str, path: str, name: str = "") -> str | None:
        if not self.is_windows():
            return None
        try:
            import winreg

            root = _hive(winreg, hive)
            with winreg.OpenKey(root, path) as key:
                value, _ = winreg.QueryValueEx(key, name)
                return str(value) if value is not None else None
        except OSError:
            return None

    def progid_registered(self, progid: str) -> bool:
        return self.registry_has("HKCR", progid)


def _hive(winreg_mod, hive: str):
    mapping = {
        "HKCR": winreg_mod.HKEY_CLASSES_ROOT,
        "HKLM": winreg_mod.HKEY_LOCAL_MACHINE,
        "HKCU": winreg_mod.HKEY_CURRENT_USER,
    }
    return mapping[hive]


@dataclass
class AppPresence:
    available: bool = False
    progid: str | None = None
    executable: str | None = None


@dataclass
class SuiteInfo:
    key: str
    display_name: str
    word: AppPresence = field(default_factory=AppPresence)
    excel: AppPresence = field(default_factory=AppPresence)
    powerpoint: AppPresence = field(default_factory=AppPresence)
    install_paths: list[str] = field(default_factory=list)

    @property
    def installed(self) -> bool:
        return bool(
            self.word.available
            or self.excel.available
            or self.powerpoint.available
            or self.install_paths
        )

    def app_for_kind(self, kind: str) -> AppPresence:
        if kind == "excel":
            return self.excel
        if kind == "ppt":
            return self.powerpoint
        return self.word


@dataclass
class DetectionResult:
    is_windows: bool
    microsoft: SuiteInfo
    wps: SuiteInfo
    notes: list[str] = field(default_factory=list)

    @property
    def any_suite(self) -> bool:
        return self.microsoft.installed or self.wps.installed

    @property
    def both_suites(self) -> bool:
        return self.microsoft.installed and self.wps.installed

    def status_text(self) -> str:
        if not self.is_windows:
            return "当前不是 Windows 系统，无法调用本机 WPS/Office，将使用内置解析器"
        parts: list[str] = []
        if self.microsoft.installed:
            parts.append("Microsoft Office（" + _suite_apps(self.microsoft) + "）")
        if self.wps.installed:
            parts.append("WPS Office（" + _suite_apps(self.wps) + "）")
        if not parts:
            return "未检测到 Microsoft Office 或 WPS Office，将使用内置解析器"
        return "已检测到：" + "；".join(parts)

    def available_engines(self) -> list[str]:
        engines = [ENGINE_AUTO]
        if self.wps.installed:
            engines.append(ENGINE_WPS)
        if self.microsoft.installed:
            engines.append(ENGINE_MICROSOFT)
        engines.append(ENGINE_BUILTIN)
        return engines

    def resolve_engine(self, preferred: str, file_path: str | None = None) -> str:
        preferred = preferred or ENGINE_AUTO
        if preferred == ENGINE_BUILTIN:
            return ENGINE_BUILTIN
        if preferred == ENGINE_WPS:
            return ENGINE_WPS if self.wps.installed else (
                ENGINE_MICROSOFT if self.microsoft.installed else ENGINE_BUILTIN
            )
        if preferred == ENGINE_MICROSOFT:
            return ENGINE_MICROSOFT if self.microsoft.installed else (
                ENGINE_WPS if self.wps.installed else ENGINE_BUILTIN
            )
        # 自动：WPS 专有格式优先 WPS；否则有 WPS 用 WPS，再 Microsoft。
        ext = Path(file_path).suffix.lower() if file_path else ""
        if ext in {".wps", ".et", ".dps"} and self.wps.installed:
            return ENGINE_WPS
        if self.wps.installed:
            return ENGINE_WPS
        if self.microsoft.installed:
            return ENGINE_MICROSOFT
        return ENGINE_BUILTIN

    def progid_for(self, engine: str, kind: str) -> str | None:
        suite = self.wps if engine == ENGINE_WPS else self.microsoft if engine == ENGINE_MICROSOFT else None
        if suite is None:
            return None
        app = suite.app_for_kind(kind)
        return app.progid


def _suite_apps(suite: SuiteInfo) -> str:
    names = []
    if suite.word.available:
        names.append("文字")
    if suite.excel.available:
        names.append("表格")
    if suite.powerpoint.available:
        names.append("演示")
    if not names and suite.install_paths:
        names.append("已安装")
    return "、".join(names) if names else "已安装"


class OfficeDetector:
    def __init__(self, backend: DetectionBackend | None = None) -> None:
        self.backend = backend or SystemDetectionBackend()

    def detect(self) -> DetectionResult:
        backend = self.backend
        microsoft = SuiteInfo(key="microsoft", display_name="Microsoft Office")
        wps = SuiteInfo(key="wps", display_name="WPS Office")
        notes: list[str] = []

        if not backend.is_windows():
            notes.append("非 Windows 环境，跳过 COM / 注册表检测。")
            return DetectionResult(
                is_windows=False, microsoft=microsoft, wps=wps, notes=notes
            )

        self._detect_microsoft(microsoft)
        self._detect_wps(wps)
        return DetectionResult(
            is_windows=True, microsoft=microsoft, wps=wps, notes=notes
        )

    def _first_progid(self, progids: tuple[str, ...]) -> str | None:
        for progid in progids:
            if self.backend.progid_registered(progid):
                return progid
        return None

    def _detect_microsoft(self, suite: SuiteInfo) -> None:
        word_id = self._first_progid(MS_WORD_PROGIDS)
        excel_id = self._first_progid(MS_EXCEL_PROGIDS)
        ppt_id = self._first_progid(MS_PPT_PROGIDS)

        paths = self._microsoft_paths()
        suite.install_paths = paths
        word_exe = _first_existing(self.backend, [p for p in paths if p.lower().endswith("winword.exe")])
        excel_exe = _first_existing(self.backend, [p for p in paths if p.lower().endswith("excel.exe")])
        ppt_exe = _first_existing(self.backend, [p for p in paths if p.lower().endswith("powerpnt.exe")])

        suite.word = AppPresence(bool(word_id or word_exe), word_id or ("Word.Application" if word_exe else None), word_exe)
        suite.excel = AppPresence(bool(excel_id or excel_exe), excel_id or ("Excel.Application" if excel_exe else None), excel_exe)
        suite.powerpoint = AppPresence(bool(ppt_id or ppt_exe), ppt_id or ("PowerPoint.Application" if ppt_exe else None), ppt_exe)

        if not suite.installed:
            # 注册表安装根路径也算安装痕迹
            for hive, key in (
                ("HKLM", r"SOFTWARE\Microsoft\Office"),
                ("HKLM", r"SOFTWARE\WOW6432Node\Microsoft\Office"),
                ("HKCU", r"SOFTWARE\Microsoft\Office"),
            ):
                if self.backend.registry_has(hive, key):
                    suite.install_paths.append(f"{hive}\\{key}")
                    break

    def _microsoft_paths(self) -> list[str]:
        roots = [
            self.backend.env("ProgramFiles") or r"C:\Program Files",
            self.backend.env("ProgramFiles(x86)") or r"C:\Program Files (x86)",
        ]
        found: list[str] = []
        versions = ("Office16", "Office15", "Office14", "Office12")
        relatives = []
        for ver in versions:
            relatives.extend(
                [
                    rf"Microsoft Office\root\{ver}\WINWORD.EXE",
                    rf"Microsoft Office\root\{ver}\EXCEL.EXE",
                    rf"Microsoft Office\root\{ver}\POWERPNT.EXE",
                    rf"Microsoft Office\{ver}\WINWORD.EXE",
                    rf"Microsoft Office\{ver}\EXCEL.EXE",
                    rf"Microsoft Office\{ver}\POWERPNT.EXE",
                ]
            )
        for root in roots:
            for rel in relatives:
                path = str(Path(root) / rel)
                if self.backend.path_exists(path):
                    found.append(path)

        for hive in ("HKLM", "HKCU"):
            for ver in ("16.0", "15.0", "14.0"):
                for app, exe in (("Word", "WINWORD.EXE"), ("Excel", "EXCEL.EXE"), ("PowerPoint", "POWERPNT.EXE")):
                    install_root = self.backend.registry_get(
                        hive, rf"SOFTWARE\Microsoft\Office\{ver}\{app}\InstallRoot", "Path"
                    )
                    if install_root:
                        candidate = str(Path(install_root) / exe)
                        if self.backend.path_exists(candidate):
                            found.append(candidate)
        # 去重并保持顺序
        unique: list[str] = []
        for item in found:
            if item not in unique:
                unique.append(item)
        return unique

    def _detect_wps(self, suite: SuiteInfo) -> None:
        word_id = self._first_progid(WPS_WORD_PROGIDS)
        excel_id = self._first_progid(WPS_EXCEL_PROGIDS)
        ppt_id = self._first_progid(WPS_PPT_PROGIDS)

        paths = self._wps_paths()
        suite.install_paths = paths
        word_exe = _first_existing(
            self.backend,
            [p for p in paths if Path(p).name.lower() in {"wps.exe", "wpscloudsvr.exe"}],
        )
        excel_exe = _first_existing(
            self.backend, [p for p in paths if Path(p).name.lower() == "et.exe"]
        )
        ppt_exe = _first_existing(
            self.backend, [p for p in paths if Path(p).name.lower() == "wpp.exe"]
        )

        suite.word = AppPresence(
            bool(word_id or word_exe),
            word_id or ("KWPS.Application" if word_exe else None),
            word_exe,
        )
        suite.excel = AppPresence(
            bool(excel_id or excel_exe),
            excel_id or ("KET.Application" if excel_exe else None),
            excel_exe,
        )
        suite.powerpoint = AppPresence(
            bool(ppt_id or ppt_exe),
            ppt_id or ("KWPP.Application" if ppt_exe else None),
            ppt_exe,
        )

        if not suite.installed:
            for hive, key in (
                ("HKLM", r"SOFTWARE\Kingsoft\Office"),
                ("HKLM", r"SOFTWARE\WOW6432Node\Kingsoft\Office"),
                ("HKCU", r"SOFTWARE\Kingsoft\Office"),
                ("HKLM", r"SOFTWARE\Kingsoft\WPS Office"),
                ("HKCU", r"SOFTWARE\Kingsoft\WPS Office"),
            ):
                if self.backend.registry_has(hive, key):
                    suite.install_paths.append(f"{hive}\\{key}")
                    break

    def _wps_paths(self) -> list[str]:
        found: list[str] = []
        local = self.backend.env("LOCALAPPDATA") or ""
        pf = self.backend.env("ProgramFiles") or r"C:\Program Files"
        pf86 = self.backend.env("ProgramFiles(x86)") or r"C:\Program Files (x86)"
        patterns = []
        if local:
            patterns.extend(
                [
                    str(Path(local) / "Kingsoft" / "WPS Office" / "*" / "office6" / "wps.exe"),
                    str(Path(local) / "Kingsoft" / "WPS Office" / "*" / "office6" / "et.exe"),
                    str(Path(local) / "Kingsoft" / "WPS Office" / "*" / "office6" / "wpp.exe"),
                    str(Path(local) / "Kingsoft" / "WPS Office" / "ksolaunch.exe"),
                ]
            )
        for root in (pf, pf86):
            patterns.extend(
                [
                    str(Path(root) / "Kingsoft" / "WPS Office" / "office6" / "wps.exe"),
                    str(Path(root) / "Kingsoft" / "WPS Office" / "office6" / "et.exe"),
                    str(Path(root) / "Kingsoft" / "WPS Office" / "office6" / "wpp.exe"),
                    str(Path(root) / "Kingsoft" / "WPS Office" / "*" / "office6" / "wps.exe"),
                    str(Path(root) / "Kingsoft" / "WPS Office" / "*" / "office6" / "et.exe"),
                    str(Path(root) / "Kingsoft" / "WPS Office" / "*" / "office6" / "wpp.exe"),
                ]
            )
        for pattern in patterns:
            found.extend(self.backend.glob(pattern))
            if "*" not in pattern and self.backend.path_exists(pattern):
                found.append(pattern)

        for hive, key in (
            ("HKCU", r"SOFTWARE\Kingsoft\Office\6.0\Common"),
            ("HKLM", r"SOFTWARE\Kingsoft\Office\6.0\Common"),
            ("HKLM", r"SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\Common"),
        ):
            install_root = self.backend.registry_get(hive, key, "InstallRoot")
            if install_root:
                for exe in ("wps.exe", "et.exe", "wpp.exe"):
                    candidate = str(Path(install_root) / "office6" / exe)
                    if self.backend.path_exists(candidate):
                        found.append(candidate)
                    candidate2 = str(Path(install_root) / exe)
                    if self.backend.path_exists(candidate2):
                        found.append(candidate2)

        unique: list[str] = []
        for item in found:
            if item not in unique:
                unique.append(item)
        return unique


def _first_existing(backend: DetectionBackend, paths: list[str]) -> str | None:
    for path in paths:
        if path and backend.path_exists(path):
            return path
    return None


def detect_office(backend: DetectionBackend | None = None) -> DetectionResult:
    return OfficeDetector(backend).detect()
