import argparse
import os
import uvicorn
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware


app = FastAPI(title="Desktop Local Backend", docs_url=None, redoc_url=None)
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:1420",
        "tauri://localhost",
        "http://tauri.localhost",
        "https://tauri.localhost",
    ],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type"],
)


@app.get("/api/health")
def health():
    return {"status": "ok"}


@app.get("/api/hello")
def hello():
    return {"message": "Hello from Python!", "runtime": "FastAPI"}


def _register_feature_routers() -> None:
    from app.importer.routes import router as importer_router

    app.include_router(importer_router)


_register_feature_routers()


def _start_parent_watchdog() -> None:
    """孤儿进程保险：桌面应用崩溃/被强杀时，Tauri 插件的退出清理（RunEvent::Exit
    kill 子进程）不会执行，后端会残留并占用 18765 端口。
    后端是桌面应用的子进程，这里每 3 秒检查一次父进程：父进程退出（进程被
    重新挂到 init/launchd）或已死，就立即退出。手动 python run.py 启动时
    父进程是终端/IDE，同样适用。"""
    import threading
    import time

    ppid = os.getppid()

    def _watch() -> None:
        while True:
            time.sleep(3)
            if os.getppid() != ppid:
                os._exit(0)
            try:
                os.kill(ppid, 0)     # 0 只探活，不发信号
            except OSError:
                os._exit(0)

    threading.Thread(target=_watch, daemon=True, name="parent-watchdog").start()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=18765)
    args = parser.parse_args()

    # PyCharm debug 模式下 asyncio.run 被 pydevd 补丁，与 uvicorn 的
    # loop_factory 参数冲突，先垫片修复（无调试器时是空操作）
    from app._debug_compat import apply as _apply_debug_compat

    _apply_debug_compat()

    # 桌面应用异常退出时自动带走后端，避免孤儿进程占端口
    _start_parent_watchdog()

    # 只绑定 loopback，不暴露到局域网。
    uvicorn.run(app, host="127.0.0.1", port=args.port, log_level="warning")


if __name__ == "__main__":
    main()
