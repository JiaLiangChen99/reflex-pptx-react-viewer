# reflex-pptx-react-viewer

面向 [Reflex](https://reflex.dev/) 的 PowerPoint（`.pptx` / `.pptm` / `.ppsx` / `.potx` / `.ppt`）纯前端预览、编辑、全屏放映与保存组件。

## 组件来源

本项目基于开源 React 组件 [`pptx-react-viewer`](https://www.npmjs.com/package/pptx-react-viewer)（来自 [`ooxml`](https://github.com/ChristopherVR/ooxml) 生态）进行 **1:1 Reflex `rx.NoSSRComponent` 封装**，在保留原版全部属性与事件语义的同时，通过轻量 React Adapter 桥接了 Reflex 的二进制加载、原生 `DocumentStorage` 保存、`setMode()` 放映控制以及简体中文国际化。

## 特性

- **1:1 对照原版参数与回调**：完整映射 `PowerPointViewerProps`（`can_edit`、`read_only`、`show_toolbar`、`show_thumbnails`、`ribbon_display`、`initial_slide`、`theme`、`autosave`、`google_fonts` 等）与原生 `rx.EventHandler` 回调。
- **Reflex 友好的文件加载**：通过 `file_url` 支持 HTTP URL、`data:...;base64,` 与 `blob:` 本地直开，避免大二进制文件阻塞 Reflex WebSocket `State`；同时支持原版菜单 **文件 → 打开 → 这台设备** 直接导入本地 PPT。
- **原生保存接管**：通过 `DocumentStorage.save()` 接管原版工具栏的“保存 / 另存为”按钮——传入 `save_endpoint` 自动 `POST` 二进制流到后端，传入 `on_save` 则回传 Base64 载荷给 Python 事件；均不传时保留原版浏览器下载。
- **全屏幻灯片放映**：支持 `viewer_mode="present"` 或工具栏“从头开始放映”，自动铺满整个视口并请求浏览器全屏，支持鼠标点击翻页/动画推进、演讲者视图、激光笔与画笔批注，`Esc` 退出并自动恢复原布局。
- **内置简体中文汉化（`zh-CN`）**：集成 `PptxI18nProvider` 与 `pptx-react-viewer/i18n/zh-CN` 词典，默认中文界面，也可通过 `locale="en"` 切换英文。
- **适配 Reflex 0.11.0 + Vite 8**：自动将 React Adapter 同步至宿主项目的 `.web/components/pptx_panel.jsx` 并通过 `$/components/pptx_panel.jsx` 引入，避免 `$/public` 在 Vite dev 模式下的动态导入报错。

## 安装

### 作为组件库安装（推荐）

```bash
pip install reflex-pptx-react-viewer
# 或
uv add reflex-pptx-react-viewer
```

### 本地源码运行示例工程

```powershell
git clone https://github.com/JiaLiangChen99/reflex-pptx-react-viewer.git
cd reflex_pptx_react_viewer
uv sync
python make_sample_pptx.py
reflex run
```

> **国内网络镜像提示**：若初始化 `.web` 时 `bun add` 提示 `ooxml-core@^2.18.0 failed to resolve`，可将 `.web/bunfig.toml` 与 `.web/.npmrc` 中的 registry 改为 `https://registry.npmjs.org` 后重新执行 `reflex run`。

## 使用示例

```python
import reflex as rx
from reflex_pptx_react_viewer.components import pptx_viewer


class DocState(rx.State):
    file_url: str = "/sample.pptx"
    file_name: str = "sample.pptx"
    can_edit: bool = False
    read_only: bool = True
    show_toolbar: bool = False
    viewer_mode: str = "preview"

    @rx.event
    def set_edit_mode(self):
        self.can_edit = True
        self.read_only = False
        self.show_toolbar = True
        self.viewer_mode = "edit"

    @rx.event
    def start_presentation(self):
        self.viewer_mode = "present"

    @rx.event
    def handle_load(self, detail: dict):
        print("Loaded slides:", detail.get("slideCount"))

    @rx.event
    def handle_save_success(self, data: dict):
        print("Saved to server:", data)


def page() -> rx.Component:
    return rx.box(
        pptx_viewer(
            file_url=DocState.file_url,
            file_name=DocState.file_name,
            can_edit=DocState.can_edit,
            read_only=DocState.read_only,
            show_toolbar=DocState.show_toolbar,
            show_thumbnails=True,
            viewer_mode=DocState.viewer_mode,
            locale="zh-CN",
            save_endpoint="/api/save-pptx",
            on_load=DocState.handle_load,
            on_save_success=DocState.handle_save_success,
        ),
        width="100%",
        height="85vh",
    )
```

## API 参考

### Props

| 参数 | 类型 | 默认值 | 说明 |
| :--- | :--- | :--- | :--- |
| `file_url` | `str` | `""` | PPTX 文件地址（支持 HTTP URL、`data:...;base64,`、`blob:`） |
| `content_base64` | `str` | `""` | 可选，直接传入 Base64 编码的 PPTX 内容 |
| `file_name` | `str` | - | 标题栏显示的文件名 |
| `file_path` | `str` | - | 用于 IndexedDB 崩溃恢复缓存的标识路径 |
| `can_edit` | `bool` | - | 是否允许编辑 |
| `read_only` | `bool` | - | 强制只读（优先级高于 `can_edit`） |
| `show_toolbar` | `bool` | - | 是否显示顶部工具栏 |
| `show_thumbnails` | `bool` | - | 是否显示左侧缩略图栏 |
| `initial_slide` | `int` | - | 初始显示的幻灯片索引（从 `0` 开始） |
| `ribbon_display` | `'always' \| 'tabs' \| 'fullScreen'` | - | Ribbon 工具栏展示方式 |
| `viewer_mode` | `'preview' \| 'edit' \| 'present' \| 'master'` | - | 受控切换视图模式（桥接 `ref.setMode()`） |
| `locale` | `str` | `"zh-CN"` | 界面语言（`"zh"` 开头自动启用内置简体中文翻译） |
| `save_endpoint` | `str` | `""` | 接管原生“保存/另存为”的后端 POST 地址 |
| `autosave` | `bool` | - | 是否启用浏览器端恢复快照 |
| `autosave_interval_ms` | `int` | - | 恢复快照间隔（毫秒） |
| `author_name` | `str` | - | 批注作者名 |
| `google_fonts` | `bool` | `False` | 是否从 Google Fonts 拉取缺失字体 |
| `allow_external_content` | `bool` | `False` | 是否允许加载外链图片与媒体 |
| `fit_padding` | `int` | - | 画布自适应内边距 |
| `max_fit_scale` | `float` | - | 画布最大缩放比例 |
| `theme` | `dict` | - | 覆盖原版 `ViewerTheme` 颜色与圆角配置 |
| `default_theme_key` | `str` | - | 默认内置主题 key |

### Events（`rx.EventHandler`）

| 事件 | 回调参数 | 说明 |
| :--- | :--- | :--- |
| `on_load` | `detail: dict` | 文档加载完成（含 `slideCount` 等信息） |
| `on_error` | `message: str` | 加载或保存出错 |
| `on_dirty_change` | `is_dirty: bool` | 未保存修改状态变化 |
| `on_active_slide_change` | `slide_index: int` | 当前幻灯片索引变化 |
| `on_slide_count_change` | `count: int` | 幻灯片总数变化 |
| `on_mode_change` | `mode: str` | 视图模式变化 |
| `on_presentation_change` | `presenting: bool` | 进入/退出放映模式 |
| `on_zoom_change` | `zoom: float` | 缩放比例变化 |
| `on_selection_change` | `element_ids: list[str]` | 选中元素变化 |
| `on_ribbon_display_change` | `mode: str` | Ribbon 展示方式变化 |
| `on_change` | - | 任意编辑提交后触发 |
| `on_notes_update` | `notes: str` | 演讲者备注修改 |
| `on_open_file` | - | 接管“文件 → 打开”动作 |
| `on_theme_change` | `key: str` | 主题切换 |
| `on_locale_change` | `code: str` | 语言切换 |
| `on_save` | `payload: dict` | 未传 `save_endpoint` 时，原生保存回传 `{ fileName, mimeType, reason, size, contentBase64 }` |
| `on_save_success` | `data: dict` | `save_endpoint` 保存成功后的 JSON 响应 |
| `on_save_error` | `message: str` | `save_endpoint` 保存失败错误信息 |

## 致谢

- 感谢 [`pptx-react-viewer`](https://www.npmjs.com/package/pptx-react-viewer)（[`ChristopherVR/ooxml`](https://github.com/ChristopherVR/ooxml)）提供强大的纯前端 PowerPoint 解析、渲染、编辑、放映与多语言引擎。
- 感谢 [Reflex](https://github.com/reflex-dev/reflex) 提供纯 Python 全栈 Web 框架与组件封装能力。
