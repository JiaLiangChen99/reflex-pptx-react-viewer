import reflex as rx

config = rx.Config(
    app_name="reflex_pptx_react_viewer",
    plugins=[
        rx.plugins.TailwindV4Plugin(),
        rx.plugins.RadixThemesPlugin(),
    ],
    disable_plugins=[rx.plugins.SitemapPlugin()],
    vite_allowed_hosts=True,
    cors_allowed_origins=["*"],
)
