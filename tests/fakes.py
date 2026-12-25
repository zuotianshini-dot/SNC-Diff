"""可注入的检测与 COM 假后端。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.office_detector import DetectionBackend


class FakeDetectionBackend:
    def __init__(
        self,
        *,
        windows: bool = True,
        progids: set[str] | None = None,
        paths: set[str] | None = None,
        registry: set[tuple[str, str]] | None = None,
        registry_values: dict[tuple[str, str, str], str] | None = None,
        env: dict[str, str] | None = None,
        globs: dict[str, list[str]] | None = None,
    ) -> None:
        self.windows = windows
        self.progids = progids or set()
        self.paths = set(paths or [])
        self.registry = registry or set()
        self.registry_values = registry_values or {}
        self._env = env or {
            "ProgramFiles": r"C:\Program Files",
            "ProgramFiles(x86)": r"C:\Program Files (x86)",
            "LOCALAPPDATA": r"C:\Users\demo\AppData\Local",
        }
        self.globs = globs or {}

    def is_windows(self) -> bool:
        return self.windows

    def env(self, name: str) -> str | None:
        return self._env.get(name)

    def path_exists(self, path: str) -> bool:
        return path in self.paths

    def glob(self, pattern: str) -> list[str]:
        if pattern in self.globs:
            return list(self.globs[pattern])
        # 简单通配：若 pattern 含 *，返回 paths 中匹配前缀的项
        if "*" in pattern:
            prefix = pattern.split("*", 1)[0]
            suffix = pattern.rsplit("*", 1)[-1]
            return [p for p in self.paths if p.startswith(prefix) and p.endswith(suffix)]
        return [pattern] if pattern in self.paths else []

    def registry_has(self, hive: str, path: str) -> bool:
        if path in self.progids and hive == "HKCR":
            return True
        return (hive, path) in self.registry

    def registry_get(self, hive: str, path: str, name: str = "") -> str | None:
        return self.registry_values.get((hive, path, name))

    def progid_registered(self, progid: str) -> bool:
        return progid in self.progids


class FakeComBackend:
    def __init__(self, convert_map: dict[str, Path] | None = None) -> None:
        self.convert_map = convert_map or {}
        self.convert_calls: list[tuple[str, str, str]] = []
        self.compare_calls: list[tuple[str, str, str]] = []
        self.open_calls: list[str] = []
        self.quit_count = 0
        self.fail_convert = False

    def available(self) -> bool:
        return True

    def convert(self, source: Path, target: Path, progid: str, kind: str) -> Path:
        self.convert_calls.append((str(source), str(target), progid))
        if self.fail_convert:
            raise RuntimeError("模拟 COM 转换失败")
        mapped = self.convert_map.get(str(source))
        if mapped is None:
            raise RuntimeError(f"没有为 {source} 准备转换结果")
        target.write_bytes(Path(mapped).read_bytes())
        self.quit_count += 1
        return target

    def compare_word(self, original: Path, revised: Path, output: Path, progid: str) -> Path:
        self.compare_calls.append((str(original), str(revised), progid))
        output.write_bytes(Path(original).read_bytes())
        self.quit_count += 1
        return output

    def open_file(self, path: Path, progid: str | None, kind: str) -> None:
        self.open_calls.append(str(path))


# 让类型检查知道 FakeDetectionBackend 满足协议
_: DetectionBackend = FakeDetectionBackend()  # type: ignore[assignment]
