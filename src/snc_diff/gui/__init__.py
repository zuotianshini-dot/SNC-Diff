"""图形界面。"""

__all__ = ["run_app"]


def __getattr__(name: str):
    if name == "run_app":
        from snc_diff.gui.app import run_app

        return run_app
    raise AttributeError(name)
