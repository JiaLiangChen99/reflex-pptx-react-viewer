from pathlib import Path
from urllib.parse import unquote
import time

import reflex as rx
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import JSONResponse
from starlette.routing import Route

from .components import pptx_viewer

SAVED_DIR = Path(__file__).resolve().parent.parent / "saved_pptx"
SAVED_DIR.mkdir(parents=True, exist_ok=True)


class PptxDemoState(rx.State):
    file_url: str = "/sample.pptx"
    file_name: str = "sample.pptx"
    can_edit: bool = False
    read_only: bool = True
    show_toolbar: bool = False
    viewer_mode: str = "preview"
    locale: str = "zh-CN"
    active_slide: int = 0
    slide_count: int = 0
    is_dirty: bool = False
    status_message: str = "当前为只读预览模式（隐藏工具栏）"

    @rx.event
    def set_preview_mode(self):
        self.can_edit = False
        self.read_only = True
        self.show_toolbar = False
        self.viewer_mode = "preview"
        self.status_message = "已切换为只读预览模式（隐藏工具栏）"

    @rx.event
    def set_edit_mode(self):
        self.can_edit = True
        self.read_only = False
        self.show_toolbar = True
        self.viewer_mode = "edit"
        self.status_message = "已切换为编辑模式（原生保存按钮已接管到 /api/save-pptx）"

    @rx.event
    def start_presentation(self):
        self.viewer_mode = "present"
        self.status_message = "已进入全屏放映模式（单击画布翻页，Esc 退出）"

    @rx.event
    def handle_load(self, detail: dict):
        self.slide_count = detail.get("slideCount", 0)
        self.status_message = f"已加载 {self.file_name}（共 {self.slide_count} 页）"

    @rx.event
    def handle_active_slide_change(self, slide_index: int):
        self.active_slide = slide_index

    @rx.event
    def handle_dirty_change(self, dirty: bool):
        self.is_dirty = dirty

    @rx.event
    def handle_mode_change(self, mode: str):
        self.viewer_mode = mode

    @rx.event
    def handle_presentation_change(self, presenting: bool):
        if not presenting:
            self.viewer_mode = "edit" if self.can_edit else "preview"
            self.status_message = "已退出全屏放映"

    @rx.event
    def handle_save_success(self, data: dict):
        saved_name = data.get("filename", "unknown.pptx")
        size = data.get("size", 0)
        self.status_message = f"已保存到服务器: {saved_name} ({size} bytes)"

    @rx.event
    def handle_save_error(self, err: str):
        self.status_message = f"保存失败: {err}"


def index() -> rx.Component:
    return rx.box(
        rx.hstack(
            rx.heading(
                "PPTX 组件封装示例 (1:1 PowerPointViewer)",
                size="4",
                color="#0f172a",
            ),
            rx.spacer(),
            rx.button(
                "只读预览",
                on_click=PptxDemoState.set_preview_mode,
                variant=rx.cond(~PptxDemoState.can_edit, "solid", "outline"),
            ),
            rx.button(
                "编辑模式",
                on_click=PptxDemoState.set_edit_mode,
                variant=rx.cond(PptxDemoState.can_edit, "solid", "outline"),
                color_scheme="amber",
            ),
            rx.button(
                "全屏放映",
                on_click=PptxDemoState.start_presentation,
                variant="outline",
                color_scheme="indigo",
            ),
            rx.text(
                f"第 {PptxDemoState.active_slide + 1}/{PptxDemoState.slide_count} 页 · {PptxDemoState.status_message}",
                size="2",
                color="#475569",
            ),
            width="100%",
            align="center",
            padding="12px 16px",
            border_bottom="1px solid #e2e8f0",
            background="white",
        ),
        rx.box(
            pptx_viewer(
                file_url=PptxDemoState.file_url,
                file_name=PptxDemoState.file_name,
                can_edit=PptxDemoState.can_edit,
                read_only=PptxDemoState.read_only,
                show_toolbar=PptxDemoState.show_toolbar,
                show_thumbnails=True,
                viewer_mode=PptxDemoState.viewer_mode,
                locale=PptxDemoState.locale,
                save_endpoint="/api/save-pptx",
                on_load=PptxDemoState.handle_load,
                on_active_slide_change=PptxDemoState.handle_active_slide_change,
                on_dirty_change=PptxDemoState.handle_dirty_change,
                on_mode_change=PptxDemoState.handle_mode_change,
                on_presentation_change=PptxDemoState.handle_presentation_change,
                on_save_success=PptxDemoState.handle_save_success,
                on_save_error=PptxDemoState.handle_save_error,
            ),
            width="100%",
            height="calc(100vh - 64px)",
            padding="12px",
        ),
        width="100vw",
        height="100vh",
        overflow="hidden",
        background="#f1f5f9",
    )


async def save_pptx_endpoint(request: Request):
    raw_name = unquote(request.headers.get("X-Filename", "edited.pptx"))
    safe_name = Path(raw_name).name or "edited.pptx"
    stem = Path(safe_name).stem
    suffix = Path(safe_name).suffix or ".pptx"
    out_name = f"{stem}_{int(time.time())}{suffix}"
    out_path = SAVED_DIR / out_name
    body = await request.body()
    out_path.write_bytes(body)
    return JSONResponse({"ok": True, "filename": out_name, "size": len(body)})


api_app = Starlette(
    routes=[
        Route("/api/save-pptx", save_pptx_endpoint, methods=["POST"]),
    ]
)

app = rx.App(api_transformer=api_app)
app.add_page(index, route="/", title="PPTX 封装测试")
