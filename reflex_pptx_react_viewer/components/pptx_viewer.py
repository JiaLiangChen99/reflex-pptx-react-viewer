"""Reflex wrapper for pptx-react-viewer PowerPointViewer."""

from pathlib import Path
from typing import Any, Literal

import reflex as rx

_SRC_JSX = Path(__file__).resolve().parent / "pptx_panel.jsx"
_WEB_DIR = Path.cwd() / ".web"
if not _WEB_DIR.exists():
    _WEB_DIR = Path(__file__).resolve().parent.parent.parent / ".web"
if _WEB_DIR.exists():
    _WEB_COMPONENTS_DIR = _WEB_DIR / "components"
    _WEB_COMPONENTS_DIR.mkdir(parents=True, exist_ok=True)
    _DST_JSX = _WEB_COMPONENTS_DIR / "pptx_panel.jsx"
    if not _DST_JSX.exists() or _DST_JSX.read_bytes() != _SRC_JSX.read_bytes():
        _DST_JSX.write_bytes(_SRC_JSX.read_bytes())


ViewerMode = Literal["preview", "edit", "present", "master"]
RibbonDisplayMode = Literal["always", "tabs", "fullScreen"]


class PptxViewer(rx.NoSSRComponent):
    """1:1 Reflex wrapper around ``pptx-react-viewer`` ``PowerPointViewer``."""

    library = "$/components/pptx_panel.jsx"
    tag = "PptxViewer"
    lib_dependencies: list[str] = ["pptx-react-viewer"]

    # Content & document identity (file_url bridges PowerPointViewer's Uint8Array content)
    file_url: rx.Var[str] = ""
    content_base64: rx.Var[str] = ""
    file_name: rx.Var[str]
    file_path: rx.Var[str]

    # Native PowerPointViewerProps (1:1 camelCase mapping)
    can_edit: rx.Var[bool]
    read_only: rx.Var[bool]
    show_toolbar: rx.Var[bool]
    show_thumbnails: rx.Var[bool]
    initial_slide: rx.Var[int]
    ribbon_display: rx.Var[RibbonDisplayMode]

    # Controlled mode bridged to ref.setMode()
    viewer_mode: rx.Var[ViewerMode]

    # Autosave, fonts, security & viewport
    autosave: rx.Var[bool]
    autosave_interval_ms: rx.Var[int]
    author_name: rx.Var[str]
    google_fonts: rx.Var[bool] = False
    allow_external_content: rx.Var[bool] = False
    fit_padding: rx.Var[int]
    max_fit_scale: rx.Var[float]
    theme: rx.Var[dict[str, Any]]
    default_theme_key: rx.Var[str]

    # Localization (via PptxI18nProvider)
    locale: rx.Var[str] = "zh-CN"

    # Optional HTTP endpoint for native DocumentStorage.save()
    save_endpoint: rx.Var[str] = ""

    # Native PowerPointViewer event handlers
    on_load: rx.EventHandler[lambda detail: [detail]]
    on_error: rx.EventHandler[lambda message: [message]]
    on_dirty_change: rx.EventHandler[lambda is_dirty: [is_dirty]]
    on_active_slide_change: rx.EventHandler[lambda slide_index: [slide_index]]
    on_slide_count_change: rx.EventHandler[lambda count: [count]]
    on_mode_change: rx.EventHandler[lambda mode: [mode]]
    on_presentation_change: rx.EventHandler[lambda presenting: [presenting]]
    on_zoom_change: rx.EventHandler[lambda zoom: [zoom]]
    on_selection_change: rx.EventHandler[lambda element_ids: [element_ids]]
    on_ribbon_display_change: rx.EventHandler[lambda mode: [mode]]
    on_change: rx.EventHandler[lambda: []]
    on_notes_update: rx.EventHandler[lambda notes: [notes]]
    on_open_file: rx.EventHandler[lambda: []]
    on_theme_change: rx.EventHandler[lambda key: [key]]
    on_locale_change: rx.EventHandler[lambda code: [code]]

    # Host save callbacks (triggered via native DocumentStorage.save)
    on_save: rx.EventHandler[lambda payload: [payload]]
    on_save_success: rx.EventHandler[lambda data: [data]]
    on_save_error: rx.EventHandler[lambda message: [message]]


pptx_viewer = PptxViewer.create
