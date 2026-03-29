# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
from typing import Optional

from mcp.server.fastmcp import FastMCP

from paper_mcp_server.word_service import PaperWordMCPService


def build_word_mcp_server(default_format_profile_path: Optional[str] = None) -> FastMCP:
    service = PaperWordMCPService(default_format_profile_path=default_format_profile_path)
    server = FastMCP(
        name="word-mathtype-mcp",
        instructions="提供面向 Word 论文文档的检查、格式化、参考文献整理、公式编号对齐和版本保存工具。",
    )

    @server.tool(name="word_inspect_document", description="检查一个 Word 文档的结构情况，包括段落、表格、参考文献、公式、交叉引用和嵌入对象。")
    def word_inspect_document(docx_path: str) -> dict[str, object]:
        return service.inspect_document(docx_path)

    @server.tool(name="word_list_open_documents", description="列出当前 Word 里已经打开的文档，适合实时编辑前确认目标文档。")
    def word_list_open_documents() -> dict[str, object]:
        return service.list_open_documents()

    @server.tool(name="word_get_active_document", description="返回当前 Word 活动文档的信息，适合实时编辑模式下作为当前目标。")
    def word_get_active_document() -> dict[str, object]:
        return service.get_active_document()

    @server.tool(name="word_apply_operation_to_active_document", description="把现有任意一个 Word MCP 操作直接应用到当前打开的活动文档，并在需要时自动切回结果文档。")
    def word_apply_operation_to_active_document(
        operation: str,
        operation_args: dict[str, object] | None = None,
        switch_to_result: bool = True,
    ) -> dict[str, object]:
        return service.apply_operation_to_active_document(
            operation=operation,
            operation_args=operation_args,
            switch_to_result=switch_to_result,
        )

    @server.tool(name="word_list_paragraphs", description="列出 Word 文档中的段落索引、样式、类型和简短内容，便于后续按段落范围修改。")
    def word_list_paragraphs(docx_path: str, start: int = 0, limit: int = 50, text_filter: str = "") -> dict[str, object]:
        return service.list_paragraphs(docx_path, start=start, limit=limit, text_filter=text_filter)

    @server.tool(name="word_inspect_mathtype_objects", description="检查文档里的 MathType 或公式对象，返回对象所在段落、ProgID 和是否像公式段。")
    def word_inspect_mathtype_objects(docx_path: str) -> dict[str, object]:
        return service.inspect_mathtype_objects(docx_path)

    @server.tool(name="word_inspect_word_equations", description="检查文档里的 Word 原生公式（OMML），返回公式索引、所在段落和原始 OMML。")
    def word_inspect_word_equations(docx_path: str) -> dict[str, object]:
        return service.inspect_word_equations(docx_path)

    @server.tool(name="word_inspect_cross_references", description="检查文档里的书签和 REF 交叉引用，返回损坏交叉引用数量和明细。")
    def word_inspect_cross_references(docx_path: str) -> dict[str, object]:
        return service.inspect_cross_references(docx_path)

    @server.tool(name="word_inspect_reference_entries", description="检查参考文献区的条目、编号和 ref_bib 书签。")
    def word_inspect_reference_entries(docx_path: str) -> dict[str, object]:
        return service.inspect_reference_entries(docx_path)

    @server.tool(name="word_read_mathtype_content", description="读取 MathType 公式内部内容，可导出为 MathML、serialized_latex 和 plain_tex，并返回可写入的输入格式。")
    def word_read_mathtype_content(
        docx_path: str,
        math_object_index: int | None = None,
        formats: list[str] | None = None,
    ) -> dict[str, object]:
        return service.read_mathtype_content(
            docx_path,
            math_object_index=math_object_index,
            formats=formats,
        )

    @server.tool(name="word_insert_mathtype_object", description="在指定段落前后插入新的 MathType 对象，支持空对象、serialized_latex、mathml 和 latex 创建。")
    def word_insert_mathtype_object(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        paragraph_index: int | None = None,
        insert_position: str = "after",
        source_format: str = "blank",
        content: str = "",
    ) -> dict[str, object]:
        return service.insert_mathtype_object(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            paragraph_index=paragraph_index,
            insert_position=insert_position,
            source_format=source_format,
            content=content,
        )

    @server.tool(name="word_write_mathtype_equation", description="在指定位置直接写入一个真实 MathType 公式，适合明确按段落前后插入公式内容。")
    def word_write_mathtype_equation(
        docx_path: str,
        content: str,
        input_format: str = "latex",
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        paragraph_index: int | None = None,
        insert_position: str = "after",
    ) -> dict[str, object]:
        return service.write_mathtype_equation(
            docx_path,
            content=content,
            input_format=input_format,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            paragraph_index=paragraph_index,
            insert_position=insert_position,
        )

    @server.tool(name="word_replace_mathtype_object_content", description="替换已有 MathType 公式对象内容，支持 serialized_latex、mathml 和 latex。")
    def word_replace_mathtype_object_content(
        docx_path: str,
        math_object_index: int,
        content: str,
        input_format: str = "serialized_latex",
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.replace_mathtype_object_content(
            docx_path,
            math_object_index=math_object_index,
            content=content,
            input_format=input_format,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_delete_mathtype_object", description="删除指定索引的 MathType 公式对象，不再插入新公式。")
    def word_delete_mathtype_object(
        docx_path: str,
        math_object_index: int,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.delete_mathtype_object(
            docx_path,
            math_object_index=math_object_index,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_convert_mathtype_to_word_equation", description="把 MathType 公式对象转换成 Word 原生公式（OMML）。")
    def word_convert_mathtype_to_word_equation(
        docx_path: str,
        math_object_index: int | None = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.convert_mathtype_to_word_equation(
            docx_path,
            math_object_index=math_object_index,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_convert_word_equation_to_mathtype", description="把 Word 原生公式（OMML）转换成真实 MathType 对象，可按索引转换或整篇批量转换。")
    def word_convert_word_equation_to_mathtype(
        docx_path: str,
        word_equation_index: int | None = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.convert_word_equation_to_mathtype(
            docx_path,
            word_equation_index=word_equation_index,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_add_cross_reference", description="新增一个真实 Word REF 交叉引用；可在目标段落自动创建书签。")
    def word_add_cross_reference(
        docx_path: str,
        source_paragraph_index: int,
        target_paragraph_index: int | None = None,
        target_bookmark_name: str = "",
        display_text: str = "",
        prefix_text: str = "",
        suffix_text: str = "",
        insert_position: str = "append",
        create_bookmark_if_missing: bool = True,
        hyperlink: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "璁烘枃鑽夌",
    ) -> dict[str, object]:
        return _word_add_cross_reference_impl(
            docx_path,
            source_paragraph_index=source_paragraph_index,
            target_paragraph_index=target_paragraph_index,
            target_bookmark_name=target_bookmark_name,
            display_text=display_text,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            insert_position=insert_position,
            create_bookmark_if_missing=create_bookmark_if_missing,
            hyperlink=hyperlink,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(
        name="word_convert_word_equation_to_mathtype_official",
        description="Official MathType workflow: convert OMML equations and then format them with New Equation preferences.",
    )
    def word_convert_word_equation_to_mathtype_official(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "璁烘枃鑽夌",
    ) -> dict[str, object]:
        return service.convert_word_equation_to_mathtype_official(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    def _word_add_cross_reference_impl(
        docx_path: str,
        source_paragraph_index: int,
        target_paragraph_index: int | None = None,
        target_bookmark_name: str = "",
        display_text: str = "",
        prefix_text: str = "",
        suffix_text: str = "",
        insert_position: str = "append",
        create_bookmark_if_missing: bool = True,
        hyperlink: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.add_cross_reference(
            docx_path,
            source_paragraph_index=source_paragraph_index,
            target_paragraph_index=target_paragraph_index,
            target_bookmark_name=target_bookmark_name,
            display_text=display_text,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            insert_position=insert_position,
            create_bookmark_if_missing=create_bookmark_if_missing,
            hyperlink=hyperlink,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_insert_reference_entry", description="在参考文献区插入一条新文献，自动编号为 [n]、创建 ref_bib_n 书签，并联动修复已有文献引用。")
    def word_insert_reference_entry(
        docx_path: str,
        reference_text: str,
        reference_index: int | None = None,
        format_profile_path: str = "",
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.insert_reference_entry(
            docx_path,
            reference_text=reference_text,
            reference_index=reference_index,
            format_profile_path=format_profile_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_insert_reference_citation", description="在正文指定段落插入一个真实 Word 文献引用字段，默认生成 [n] 这种交叉引用。")
    def word_insert_reference_citation(
        docx_path: str,
        source_paragraph_index: int,
        reference_index: int | None = None,
        reference_paragraph_index: int | None = None,
        reference_bookmark_name: str = "",
        prefix_text: str = "[",
        suffix_text: str = "]",
        insert_position: str = "append",
        hyperlink: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.insert_reference_citation(
            docx_path,
            source_paragraph_index=source_paragraph_index,
            reference_index=reference_index,
            reference_paragraph_index=reference_paragraph_index,
            reference_bookmark_name=reference_bookmark_name,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            insert_position=insert_position,
            hyperlink=hyperlink,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_replace_reference_token_with_citation", description="把段落中的标记文本原位替换成真实 Word 文献引用字段，适合把 [[CITE:...]] 这类占位符落地为 REF 引用。")
    def word_replace_reference_token_with_citation(
        docx_path: str,
        source_paragraph_index: int,
        token_text: str,
        reference_index: int | None = None,
        reference_paragraph_index: int | None = None,
        reference_bookmark_name: str = "",
        prefix_text: str = "[",
        suffix_text: str = "]",
        hyperlink: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.replace_reference_token_with_citation(
            docx_path,
            source_paragraph_index=source_paragraph_index,
            token_text=token_text,
            reference_index=reference_index,
            reference_paragraph_index=reference_paragraph_index,
            reference_bookmark_name=reference_bookmark_name,
            prefix_text=prefix_text,
            suffix_text=suffix_text,
            hyperlink=hyperlink,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_repair_cross_references", description="修复 Word REF 交叉引用，支持重命名书签、补建缺失书签和刷新显示文字。")
    def word_repair_cross_references(
        docx_path: str,
        bookmark_rename_map: dict[str, str] | None = None,
        bookmark_target_map: dict[str, int] | None = None,
        recreate_missing_bookmarks: bool = True,
        refresh_visible_text: bool = True,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.repair_cross_references(
            docx_path,
            bookmark_rename_map=bookmark_rename_map,
            bookmark_target_map=bookmark_target_map,
            recreate_missing_bookmarks=recreate_missing_bookmarks,
            refresh_visible_text=refresh_visible_text,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_save_as_next_version", description="按“论文草稿_V数字.docx”规则复制出下一个版本文件，不覆盖原稿。")
    def word_save_as_next_version(docx_path: str, output_dir: str = "", base_name: str = "论文草稿") -> dict[str, object]:
        return service.save_as_next_version(docx_path, output_dir=output_dir, base_name=base_name)

    @server.tool(name="word_apply_thesis_format", description="按仓库里的默认论文格式配置统一排版，自动处理字体、字号、缩进、页边距、表格和参考文献。")
    def word_apply_thesis_format(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.apply_thesis_format(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_apply_format_profile", description="按指定 JSON 格式配置文件统一排版。")
    def word_apply_format_profile(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        format_profile_path: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
    ) -> dict[str, object]:
        return service.apply_format_profile(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            format_profile_path=format_profile_path,
            overwrite=overwrite,
            base_name=base_name,
        )

    @server.tool(name="word_audit_format", description="按指定格式配置检查文档是否达标，并返回问题列表。")
    def word_audit_format(docx_path: str, format_profile_path: str = "") -> dict[str, object]:
        return service.audit_document_format(docx_path, format_profile_path=format_profile_path)

    @server.tool(name="word_fix_references", description="把参考文献整理成“[1]\\t正文”形式，并设置悬挂缩进。")
    def word_fix_references(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        left_indent_pt: float = 24.0,
        hanging_indent_pt: float = 24.0,
        line_spacing_pt: float = 20.0,
    ) -> dict[str, object]:
        return service.fix_reference_layout(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            format_profile_path=format_profile_path,
            left_indent_pt=left_indent_pt,
            hanging_indent_pt=hanging_indent_pt,
            line_spacing_pt=line_spacing_pt,
        )

    @server.tool(name="word_fix_formula_layout", description="调用 Word 本身把公式段整理成公式居中、编号右对齐的版式。")
    def word_fix_formula_layout(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        side_cell_width_pt: float = 72.0,
        line_spacing_pt: float = 20.0,
    ) -> dict[str, object]:
        return service.fix_formula_layout(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            format_profile_path=format_profile_path,
            side_cell_width_pt=side_cell_width_pt,
            line_spacing_pt=line_spacing_pt,
        )

    @server.tool(name="word_fix_mathtype_equation_layout", description="显式针对 MathType 公式段做编号右对齐处理，并返回识别到的 MathType 对象信息。")
    def word_fix_mathtype_equation_layout(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        format_profile_path: str = "",
        side_cell_width_pt: float = 72.0,
        line_spacing_pt: float = 20.0,
    ) -> dict[str, object]:
        return service.fix_mathtype_equation_layout(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            format_profile_path=format_profile_path,
            side_cell_width_pt=side_cell_width_pt,
            line_spacing_pt=line_spacing_pt,
        )

    @server.tool(name="word_format_mathtype_paragraphs", description="单独调整含 MathType/公式对象的段落，常用于避免固定行距遮挡公式。")
    def word_format_mathtype_paragraphs(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        alignment: str = "left",
        line_spacing_rule: str = "at_least",
        line_spacing_pt: float = 20.0,
        first_line_indent_pt: float = 0.0,
        left_indent_pt: float = 0.0,
        space_before_pt: float = 0.0,
        space_after_pt: float = 0.0,
        clear_tabs: bool = True,
    ) -> dict[str, object]:
        return service.format_mathtype_paragraphs(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            alignment=alignment,
            line_spacing_rule=line_spacing_rule,
            line_spacing_pt=line_spacing_pt,
            first_line_indent_pt=first_line_indent_pt,
            left_indent_pt=left_indent_pt,
            space_before_pt=space_before_pt,
            space_after_pt=space_after_pt,
            clear_tabs=clear_tabs,
        )

    @server.tool(name="word_format_paragraph_range", description="按段落索引范围设置字体、字号、缩进、对齐和行距。")
    def word_format_paragraph_range(
        docx_path: str,
        start_paragraph: int,
        end_paragraph: int | None = None,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        font_name: str = "",
        east_asia_font_name: str = "",
        symbol_font_name: str = "",
        font_size_pt: float | None = None,
        bold: bool | None = None,
        italic: bool | None = None,
        alignment: str = "",
        first_line_indent_pt: float | None = None,
        first_line_indent_chars: float | None = None,
        hanging_indent_pt: float | None = None,
        left_indent_pt: float | None = None,
        right_indent_pt: float | None = None,
        line_spacing_rule: str = "",
        line_spacing_pt: float | None = None,
        space_before_pt: float | None = None,
        space_after_pt: float | None = None,
        clear_tabs: bool = False,
        tab_stop_pt: float | None = None,
        include_empty: bool = False,
    ) -> dict[str, object]:
        return service.format_paragraph_range(
            docx_path,
            start_paragraph=start_paragraph,
            end_paragraph=end_paragraph,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            font_name=font_name,
            east_asia_font_name=east_asia_font_name,
            symbol_font_name=symbol_font_name,
            font_size_pt=font_size_pt,
            bold=bold,
            italic=italic,
            alignment=alignment,
            first_line_indent_pt=first_line_indent_pt,
            first_line_indent_chars=first_line_indent_chars,
            hanging_indent_pt=hanging_indent_pt,
            left_indent_pt=left_indent_pt,
            right_indent_pt=right_indent_pt,
            line_spacing_rule=line_spacing_rule,
            line_spacing_pt=line_spacing_pt,
            space_before_pt=space_before_pt,
            space_after_pt=space_after_pt,
            clear_tabs=clear_tabs,
            tab_stop_pt=tab_stop_pt,
            include_empty=include_empty,
        )

    @server.tool(name="word_format_all_tables", description="统一处理所有表格中的文字样式和居中方式。")
    def word_format_all_tables(
        docx_path: str,
        output_path: str = "",
        output_dir: str = "",
        overwrite: bool = False,
        base_name: str = "论文草稿",
        font_name: str = "",
        east_asia_font_name: str = "",
        symbol_font_name: str = "",
        font_size_pt: float = 9.0,
        alignment: str = "center",
        line_spacing_rule: str = "single",
        line_spacing_pt: float | None = None,
        clear_tabs: bool = True,
    ) -> dict[str, object]:
        return service.format_all_tables(
            docx_path,
            output_path=output_path,
            output_dir=output_dir,
            overwrite=overwrite,
            base_name=base_name,
            font_name=font_name,
            east_asia_font_name=east_asia_font_name,
            symbol_font_name=symbol_font_name,
            font_size_pt=font_size_pt,
            alignment=alignment,
            line_spacing_rule=line_spacing_rule,
            line_spacing_pt=line_spacing_pt,
            clear_tabs=clear_tabs,
        )

    return server


def main() -> int:
    parser = argparse.ArgumentParser(description="word-mathtype-mcp MCP server")
    parser.add_argument("--transport", default="stdio", choices=["stdio", "sse", "streamable-http"])
    parser.add_argument("--format-profile", default="", help="可选。覆盖默认论文格式配置文件路径。")
    args = parser.parse_args()

    server = build_word_mcp_server(default_format_profile_path=args.format_profile or None)
    server.run(args.transport)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
