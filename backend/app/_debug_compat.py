"""调试器兼容垫片
================

PyCharm（pydevd）调试模式会把 `asyncio.run` 替换成自己的嵌套事件循环实现，
该实现不接受 `loop_factory` 参数。而 uvicorn ≥0.36 内部调用
`asyncio_run(main, loop_factory=...)`，于是 debug 启动必报：

    TypeError: _patch_asyncio.<locals>.run() got an unexpected keyword
    argument 'loop_factory'

`apply()` 在检测到调试器附加时，用 `asyncio.Runner` 直跑并覆盖 uvicorn 内部的
`asyncio_run` 引用，绕开被补丁的 `asyncio.run`；正常运行（无调试器）不做任何事。
"""

from __future__ import annotations

import sys


def apply() -> None:
    """检测调试器并修复 uvicorn 的 asyncio_run 冲突（幂等，可重复调用）。"""
    # pydevd 既走 sys.settrace，也可能以模块形式提前导入，两个信号都认
    if sys.gettrace() is None and "pydevd" not in sys.modules:
        return
    try:
        import asyncio
        from uvicorn import _compat
        from uvicorn import server as _server
    except Exception:
        return

    def _asyncio_run(main, *, debug=False, loop_factory=None):
        # 不经过 asyncio.run（已被调试器补丁），直接用 Runner 起事件循环
        with asyncio.Runner(debug=debug, loop_factory=loop_factory) as runner:
            return runner.run(main)

    if _compat.asyncio_run is not _asyncio_run:
        _compat.asyncio_run = _asyncio_run
    # uvicorn.server 在模块顶层 `from uvicorn._compat import asyncio_run`，
    # 已经绑定了旧引用，需要一并覆盖
    if getattr(_server, "asyncio_run", None) is not _asyncio_run:
        _server.asyncio_run = _asyncio_run
