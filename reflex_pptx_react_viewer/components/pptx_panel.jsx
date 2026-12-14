import React, { useEffect, useMemo, useRef, useState } from "react";
import { PowerPointViewer, PptxI18nProvider } from "pptx-react-viewer";
import { translationsZhCN } from "pptx-react-viewer/i18n/zh-CN";
import "pptx-react-viewer/styles";

function translateZhCN(key, params) {
  let text = translationsZhCN[key] ?? key;
  if (params) {
    for (const [k, v] of Object.entries(params)) {
      text = text.replaceAll(`{{${k}}}`, String(v));
    }
  }
  return text;
}

function decodeBase64ToBytes(b64) {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function encodeBytesToBase64(bytes) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

/**
 * Thin React adapter for PowerPointViewer exposing 1:1 native props/events
 * while bridging Uint8Array content loading, DocumentStorage saving,
 * Ref setMode(), and full-viewport presentation mode for Reflex.
 */
export function PptxViewer({
  fileUrl = "",
  contentBase64 = "",
  fileName,
  filePath,
  canEdit,
  readOnly,
  showToolbar,
  showThumbnails,
  initialSlide,
  ribbonDisplay,
  viewerMode,
  autosave,
  autosaveIntervalMs,
  authorName,
  googleFonts = false,
  allowExternalContent = false,
  fitPadding,
  maxFitScale,
  theme,
  defaultThemeKey,
  locale = "zh-CN",
  saveEndpoint = "",
  className = "",
  style,
  onLoad,
  onError,
  onDirtyChange,
  onActiveSlideChange,
  onSlideCountChange,
  onModeChange,
  onPresentationChange,
  onZoomChange,
  onSelectionChange,
  onRibbonDisplayChange,
  onChange,
  onNotesUpdate,
  onOpenFile,
  onThemeChange,
  onLocaleChange,
  onSave,
  onSaveSuccess,
  onSaveError,
}) {
  const viewerRef = useRef(null);
  const containerRef = useRef(null);
  const prevViewerModeRef = useRef(viewerMode);
  const [content, setContent] = useState(null);
  const [loading, setLoading] = useState(false);
  const [loadError, setLoadError] = useState("");
  const [isPresenting, setIsPresenting] = useState(false);

  useEffect(() => {
    if (contentBase64) {
      try {
        setContent(decodeBase64ToBytes(contentBase64));
        setLoadError("");
      } catch (err) {
        const msg = err?.message || "Invalid base64 PPTX content";
        setLoadError(msg);
        onError?.(msg);
      }
      setLoading(false);
      return;
    }

    if (!fileUrl) {
      setContent(null);
      setLoadError("");
      setLoading(false);
      return;
    }

    if (fileUrl.startsWith("data:")) {
      try {
        const commaIdx = fileUrl.indexOf(",");
        const b64 = commaIdx >= 0 ? fileUrl.slice(commaIdx + 1) : fileUrl;
        setContent(decodeBase64ToBytes(b64));
        setLoadError("");
      } catch (err) {
        const msg = err?.message || "Invalid data URL PPTX content";
        setLoadError(msg);
        onError?.(msg);
      }
      setLoading(false);
      return;
    }

    let cancelled = false;
    setLoading(true);
    setLoadError("");

    fetch(fileUrl)
      .then((res) => {
        if (!res.ok) {
          throw new Error(`HTTP ${res.status} ${res.statusText}`);
        }
        return res.arrayBuffer();
      })
      .then((buf) => {
        if (!cancelled) {
          setContent(new Uint8Array(buf));
          setLoading(false);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          const msg = err?.message || "Failed to load PPTX";
          setLoadError(msg);
          setLoading(false);
          onError?.(msg);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [fileUrl, contentBase64]);

  useEffect(() => {
    const prev = prevViewerModeRef.current;
    prevViewerModeRef.current = viewerMode;
    if (!content || !viewerMode || prev === viewerMode) {
      return;
    }
    if (
      (viewerMode === "present" || viewerMode === "master") &&
      typeof viewerRef.current?.setMode === "function"
    ) {
      viewerRef.current.setMode(viewerMode);
      if (
        viewerMode === "present" &&
        containerRef.current?.requestFullscreen &&
        !document.fullscreenElement
      ) {
        containerRef.current.requestFullscreen().catch(() => {});
      }
    }
  }, [viewerMode, content]);

  const storage = useMemo(() => {
    if (!saveEndpoint && !onSave) {
      return undefined;
    }
    return {
      async save(bytes, meta) {
        const targetName = meta?.fileName || fileName || "presentation.pptx";
        if (saveEndpoint) {
          try {
            const blob = new Blob([bytes], {
              type:
                meta?.mimeType ||
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            });
            const res = await fetch(saveEndpoint, {
              method: "POST",
              headers: {
                "Content-Type": "application/octet-stream",
                "X-Filename": encodeURIComponent(targetName),
                "X-Save-Reason": meta?.reason || "save",
              },
              body: blob,
            });
            if (!res.ok) {
              const text = await res.text();
              throw new Error(text || `HTTP ${res.status}`);
            }
            const data = await res.json();
            onSaveSuccess?.(data);
            return data?.filename ? { fileName: data.filename } : undefined;
          } catch (err) {
            const msg = err?.message || "Save failed";
            onSaveError?.(msg);
            throw err;
          }
        }

        if (onSave) {
          const payload = {
            fileName: targetName,
            mimeType: meta?.mimeType || "",
            reason: meta?.reason || "save",
            size: bytes.byteLength,
            contentBase64: encodeBytesToBase64(bytes),
          };
          onSave(payload);
        }
        return undefined;
      },
    };
  }, [saveEndpoint, fileName, onSave, onSaveSuccess, onSaveError]);

  const handlePresentationChange = (presenting) => {
    const active = Boolean(presenting);
    setIsPresenting(active);
    if (active && containerRef.current?.requestFullscreen && !document.fullscreenElement) {
      containerRef.current.requestFullscreen().catch(() => {});
    } else if (!active && document.fullscreenElement && document.exitFullscreen) {
      document.exitFullscreen().catch(() => {});
    }
    onPresentationChange?.(active);
  };

  const viewerNode = content ? (
    <PowerPointViewer
      ref={viewerRef}
      content={content}
      fileName={fileName}
      filePath={filePath}
      canEdit={canEdit}
      readOnly={readOnly}
      showToolbar={showToolbar}
      showThumbnails={showThumbnails}
      initialSlide={initialSlide}
      ribbonDisplay={ribbonDisplay}
      autosave={autosave}
      autosaveIntervalMs={autosaveIntervalMs}
      authorName={authorName}
      googleFonts={googleFonts}
      allowExternalContent={allowExternalContent}
      fitPadding={fitPadding}
      maxFitScale={maxFitScale}
      theme={theme}
      defaultThemeKey={defaultThemeKey}
      storage={storage}
      onLoad={onLoad}
      onError={onError}
      onDirtyChange={onDirtyChange}
      onActiveSlideChange={onActiveSlideChange}
      onSlideCountChange={onSlideCountChange}
      onModeChange={onModeChange}
      onPresentationChange={handlePresentationChange}
      onZoomChange={onZoomChange}
      onSelectionChange={onSelectionChange}
      onRibbonDisplayChange={onRibbonDisplayChange}
      onChange={onChange}
      onNotesUpdate={onNotesUpdate}
      onOpenFile={onOpenFile}
      onThemeChange={onThemeChange}
      onLocaleChange={onLocaleChange}
    />
  ) : null;

  const localizedViewer =
    locale && locale.toLowerCase().startsWith("zh") ? (
      <PptxI18nProvider locale="zh-CN" translate={translateZhCN}>
        {viewerNode}
      </PptxI18nProvider>
    ) : (
      viewerNode
    );

  const containerStyle = isPresenting
    ? {
        position: "fixed",
        inset: 0,
        zIndex: 9999,
        width: "100vw",
        height: "100vh",
        backgroundColor: "#000000",
        overflow: "hidden",
      }
    : {
        width: "100%",
        height: "100%",
        minHeight: 0,
        position: "relative",
        overflow: "hidden",
        ...style,
      };

  return (
    <div ref={containerRef} className={className} style={containerStyle}>
      {loading && (
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            width: "100%",
            height: "100%",
            color: "#64748b",
            fontSize: "14px",
          }}
        >
          正在加载 PPTX...
        </div>
      )}
      {!loading && loadError && (
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            width: "100%",
            height: "100%",
            color: "#dc2626",
            fontSize: "14px",
          }}
        >
          加载失败: {loadError}
        </div>
      )}
      {!loading && !loadError && localizedViewer}
    </div>
  );
}
