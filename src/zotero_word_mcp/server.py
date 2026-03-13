from __future__ import annotations

from typing import Any, Dict, List, Optional

try:
    from mcp.server.fastmcp import FastMCP
except ImportError:  # pragma: no cover
    FastMCP = None

from .native_bridge import NativeWordBridge, WinWordIntegrationProbe, run_refresh_cycle
from .word_bridge import BridgeError, normalize_path


def _require_fastmcp():
    if FastMCP is None:  # pragma: no cover
        raise RuntimeError(
            "未安装 mcp Python SDK。请先执行 `pip install \"mcp[cli]\"`。"
        )
    return FastMCP


def _open_doc(bridge: NativeWordBridge, doc_path: str, make_visible: bool = False):
    doc = bridge.get_document(normalize_path(doc_path))
    bridge.activate_document(doc, make_visible=make_visible)
    return doc


def create_server():
    fast_mcp = _require_fastmcp()
    mcp = fast_mcp("zotero-word-mcp")

    @mcp.tool()
    def insert_citation(
        doc: str,
        keys: List[str],
        find_text: Optional[str] = None,
        placement: str = "current",
        style_id: Optional[str] = None,
        library_id: int = 1,
        prefix: Optional[str] = None,
        suffix: Optional[str] = None,
        refresh_after: bool = True,
        wait_seconds: float = 90.0,
    ) -> Dict[str, Any]:
        """向 Word 文档插入 Zotero 原生引文字段，并可选自动刷新。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=(placement == "current" and not find_text))
            if style_id:
                bridge.update_native_document_style(doc_obj, style_id)
            else:
                bridge.ensure_native_document_data(doc_obj)
            inserted = bridge.insert_native_citation(
                doc_obj,
                keys=keys,
                library_id=library_id,
                find_text=find_text,
                placement=placement,
                prefix=prefix,
                suffix=suffix,
            )
            refresh_result = None
            if refresh_after:
                refresh_result = run_refresh_cycle(bridge, doc_obj, wait_seconds)
            return {
                "doc": normalize_path(doc),
                "inserted": inserted,
                "refresh": refresh_result,
                "fields": bridge.list_native_fields(doc_obj),
            }

    @mcp.tool()
    def insert_bibliography(
        doc: str,
        find_text: Optional[str] = None,
        placement: str = "end",
        style_id: Optional[str] = None,
        refresh_after: bool = True,
        wait_seconds: float = 90.0,
    ) -> Dict[str, Any]:
        """向 Word 文档插入 Zotero 原生参考文献字段。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=(placement == "current" and not find_text))
            if style_id:
                bridge.update_native_document_style(doc_obj, style_id)
            else:
                bridge.ensure_native_document_data(doc_obj)
            inserted = bridge.insert_native_bibliography(
                doc_obj,
                find_text=find_text,
                placement=placement,
            )
            refresh_result = None
            if refresh_after:
                refresh_result = run_refresh_cycle(bridge, doc_obj, wait_seconds)
            return {
                "doc": normalize_path(doc),
                "inserted": inserted,
                "refresh": refresh_result,
                "fields": bridge.list_native_fields(doc_obj),
            }

    @mcp.tool()
    def refresh_document(doc: str, wait_seconds: float = 90.0) -> Dict[str, Any]:
        """触发 Zotero 官方 Word Refresh，并等待占位字段解析完成。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=True)
            return {
                "doc": normalize_path(doc),
                **run_refresh_cycle(bridge, doc_obj, wait_seconds),
            }

    @mcp.tool()
    def list_fields(doc: str) -> Dict[str, Any]:
        """列出文档中的 Zotero 原生字段及文档首选项。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=False)
            bridge.ensure_native_document_data(doc_obj)
            return {
                "doc": normalize_path(doc),
                "fields": bridge.list_native_fields(doc_obj),
                "documentData": bridge.load_native_document_data(doc_obj),
            }

    @mcp.tool()
    def set_document_style(doc: str, style_id: str, locale: str = "zh-CN") -> Dict[str, Any]:
        """设置文档的 Zotero CSL 样式，不立即刷新。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=False)
            data = bridge.update_native_document_style(doc_obj, style_id=style_id, locale=locale)
            bridge.save_document(doc_obj)
            return {
                "doc": normalize_path(doc),
                "documentData": data,
            }

    @mcp.tool()
    def probe_document(doc: str) -> Dict[str, Any]:
        """使用 Zotero 官方 Word 集成 DLL 验证文档原生字段是否可识别。"""
        with NativeWordBridge() as bridge:
            doc_obj = _open_doc(bridge, doc, make_visible=False)
            del doc_obj
            result = WinWordIntegrationProbe().probe(normalize_path(doc))
            return {
                "doc": normalize_path(doc),
                "docData": result.doc_data,
                "recognizedFields": result.fields,
                "recognizedFieldCount": len(result.fields),
            }

    return mcp


def main() -> int:
    try:
        server = create_server()
        server.run()
    except BridgeError as exc:
        raise SystemExit(str(exc))
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
