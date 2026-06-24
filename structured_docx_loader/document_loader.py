"""Load structured Microsoft Word (.docx) documents with python-docx."""

from __future__ import annotations

import os
import re
import tempfile
from collections.abc import Iterator
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import requests
from langchain_core.document_loaders import BaseLoader
from langchain_core.documents import Document

_VALID_MODES = ("single", "sections", "elements")
_VALID_TABLE_FORMATS = ("markdown", "html", "key_value")
_VALID_TABLE_STRATEGIES = ("table", "row")

_HEADING_LEVEL_RE = re.compile(r"\d+")


class DocxLoader(BaseLoader):
    """Load Microsoft Word `.docx` documents using `python-docx`.

    Unlike `Docx2txtLoader` (which flattens a document into raw text) this
    loader walks the document in its native top-to-bottom order and keeps
    paragraphs, headings, and tables distinguishable from one another:

    - Heading styles (`Heading 1`-`Heading 9`) are rendered as Markdown
      headings (`#`, `##`, ...), preserving the document's hierarchy.
    - Tables can be rendered as Markdown (default), HTML, or as key-value
      pairs per row, which tends to work better for retrieval.
    - Three loading granularities are supported: a single `Document` for
      the whole file, one `Document` per heading section, or one `Document`
      per paragraph/table element.

    Only the document body is read; content inside text boxes, headers,
    and footers is not extracted.

    Setup:
        .. code-block:: bash

            pip install structured-docx-loader

    Examples:
        .. code-block:: python

            from structured_docx_loader import DocxLoader

            loader = DocxLoader("example.docx")
            docs = loader.load()

            loader = DocxLoader(
                "example.docx", mode="sections", table_format="html"
            )
            docs = loader.load()

            loader = DocxLoader(
                "example.docx",
                mode="elements",
                table_format="key_value",
                table_extraction_strategy="row",
            )
            docs = loader.load()
    """

    def __init__(
        self,
        file_path: str | Path,
        *,
        mode: str = "single",
        table_format: str = "markdown",
        table_extraction_strategy: str = "table",
        request_timeout: float = 30.0,
    ) -> None:
        """Initialize with a file path or URL and parsing options.

        Args:
            file_path: Path to a local `.docx` file, or an `http(s)` URL
                pointing to one. URLs are downloaded to a temporary file
                before parsing.
            mode: Loading granularity. One of:
                - `"single"` (default): the entire file as one `Document`.
                - `"sections"`: one `Document` per heading section.
                - `"elements"`: one `Document` per paragraph/table block.
            table_format: How tables are rendered into text. One of:
                - `"markdown"` (default)
                - `"html"`
                - `"key_value"`: each row as `Header: value, ...`, using
                  the first row as column headers.
            table_extraction_strategy: Whether a table is emitted as a
                single block (`"table"`, default) or one block per row
                (`"row"`). Most useful with `table_format="key_value"`.
            request_timeout: Timeout, in seconds, for downloading `file_path`
                when it is a URL.

        Raises:
            ValueError: If `mode`, `table_format`, or
                `table_extraction_strategy` is not one of the supported
                values, or if `file_path` is neither an existing file nor a
                reachable URL.
        """
        self._temp_file_path: str | None = None

        if mode not in _VALID_MODES:
            raise ValueError(f"Invalid mode: {mode!r}. Expected one of {_VALID_MODES}.")
        if table_format not in _VALID_TABLE_FORMATS:
            raise ValueError(
                f"Invalid table_format: {table_format!r}. "
                f"Expected one of {_VALID_TABLE_FORMATS}."
            )
        if table_extraction_strategy not in _VALID_TABLE_STRATEGIES:
            raise ValueError(
                f"Invalid table_extraction_strategy: {table_extraction_strategy!r}. "
                f"Expected one of {_VALID_TABLE_STRATEGIES}."
            )

        self.mode = mode
        self.table_format = table_format
        self.table_extraction_strategy = table_extraction_strategy
        self.request_timeout = request_timeout

        self.original_file_path = str(file_path)
        expanded_path = os.path.expanduser(self.original_file_path)
        self.file_path = self._resolve_file_path(expanded_path)

    def __del__(self) -> None:
        if self._temp_file_path is not None:
            try:
                os.unlink(self._temp_file_path)
            except OSError:
                pass

    def _resolve_file_path(self, file_path: str) -> str:
        if os.path.isfile(file_path):
            return file_path

        if not self._is_valid_url(file_path):
            raise ValueError(f"File path {file_path} is not a valid file or URL.")

        response = requests.get(file_path, timeout=self.request_timeout)
        if response.status_code != 200:
            raise ValueError(
                f"Check the url of your file; returned status code "
                f"{response.status_code}"
            )

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as temp_file:
            temp_file.write(response.content)
            self._temp_file_path = temp_file.name
        return self._temp_file_path

    @staticmethod
    def _is_valid_url(url: str) -> bool:
        parsed = urlparse(url)
        return bool(parsed.netloc) and bool(parsed.scheme)

    def lazy_load(self) -> Iterator[Document]:
        try:
            import docx
        except ImportError as e:
            raise ImportError(
                "Could not import python-docx, "
                "please install it with `pip install python-docx`."
            ) from e

        doc = docx.Document(self.file_path)

        if self.mode == "single":
            yield from self._load_single(doc)
        elif self.mode == "sections":
            yield from self._load_sections(doc)
        else:
            yield from self._load_elements(doc)

    def _iter_blocks(self, doc: Any) -> Iterator[Any]:
        """Yield each top-level paragraph and table in document order."""
        from docx.table import Table as DocxTable
        from docx.text.paragraph import Paragraph as DocxParagraph

        for child in doc.element.body.iterchildren():
            if child.tag.endswith("}p"):
                yield DocxParagraph(child, doc)
            elif child.tag.endswith("}tbl"):
                yield DocxTable(child, doc)

    @staticmethod
    def _heading_level(style_name: str) -> int:
        match = _HEADING_LEVEL_RE.search(style_name)
        return int(match.group()) if match else 1

    @staticmethod
    def _is_heading(block: Any, paragraph_cls: type[Any]) -> bool:
        return (
            isinstance(block, paragraph_cls)
            and bool(block.style)
            and bool(block.style.name)
            and block.style.name.startswith("Heading")
        )

    def _table_to_markdown(self, table: Any) -> str:
        rows = []
        for i, row in enumerate(table.rows):
            cells = [
                self._cell_text(cell, sep=" ").replace("|", "\\|") for cell in row.cells
            ]
            rows.append("| " + " | ".join(cells) + " |")
            if i == 0:
                rows.append("| " + " | ".join("---" for _ in cells) + " |")
        return "\n".join(rows)

    def _table_to_html(self, table: Any) -> str:
        html = ["<table>"]
        for row in table.rows:
            html.append("  <tr>")
            for cell in row.cells:
                html.append(f"    <td>{self._cell_text(cell, sep=chr(10))}</td>")
            html.append("  </tr>")
        html.append("</table>")
        return "\n".join(html)

    def _table_to_key_value(self, table: Any) -> list[str]:
        if len(table.rows) < 2:
            return []

        headers = [self._cell_text(cell, sep=" ") for cell in table.rows[0].cells]
        rows_str = []
        for row in table.rows[1:]:
            row_cells = [self._cell_text(cell, sep=" ") for cell in row.cells]
            pairs = []
            for i, value in enumerate(row_cells):
                header = headers[i] if i < len(headers) else ""
                header = header or f"Col {i + 1}"
                pairs.append(f"{header}: {value}")
            rows_str.append(", ".join(pairs))
        return rows_str

    @staticmethod
    def _cell_text(cell: Any, *, sep: str) -> str:
        return sep.join(p.text.strip() for p in cell.paragraphs if p.text.strip())

    def _get_table_blocks(self, table: Any) -> list[str]:
        if self.table_format == "key_value":
            kv_rows = self._table_to_key_value(table)
            if self.table_extraction_strategy == "row":
                return kv_rows
            return ["\n".join(kv_rows)] if kv_rows else []
        if self.table_format == "markdown":
            md_table = self._table_to_markdown(table)
            if self.table_extraction_strategy == "row":
                return [line for line in md_table.split("\n") if line.strip()]
            return [md_table]
        # table_format == "html"
        html_table = self._table_to_html(table)
        if self.table_extraction_strategy == "row":
            tr_blocks = re.findall(r"<tr>.*?</tr>", html_table, re.DOTALL)
            wrapped = [f"<table>\n  {tr.strip()}\n</table>" for tr in tr_blocks]
            return wrapped or [html_table]
        return [html_table]

    def _load_single(self, doc: Any) -> Iterator[Document]:
        from docx.table import Table as DocxTable
        from docx.text.paragraph import Paragraph as DocxParagraph

        blocks = []
        for block in self._iter_blocks(doc):
            if self._is_heading(block, DocxParagraph):
                level = self._heading_level(block.style.name)
                blocks.append(f"{'#' * level} {block.text.strip()}")
            elif isinstance(block, DocxParagraph):
                text = block.text.strip()
                if text:
                    blocks.append(text)
            elif isinstance(block, DocxTable):
                blocks.extend(self._get_table_blocks(block))

        yield Document(
            page_content="\n\n".join(blocks),
            metadata={"source": self.original_file_path},
        )

    def _load_sections(self, doc: Any) -> Iterator[Document]:
        from docx.table import Table as DocxTable
        from docx.text.paragraph import Paragraph as DocxParagraph

        heading = ""
        heading_level: int | None = None
        content: list[str] = []

        def build_section() -> Document | None:
            page_content = "\n\n".join(content)
            if heading:
                prefix = "#" * (heading_level or 1)
                page_content = f"{prefix} {heading}\n\n{page_content}"
            if not page_content.strip():
                return None
            return Document(
                page_content=page_content,
                metadata={
                    "source": self.original_file_path,
                    "heading": heading,
                    "heading_level": heading_level,
                },
            )

        for block in self._iter_blocks(doc):
            if self._is_heading(block, DocxParagraph):
                if content or heading:
                    section = build_section()
                    if section is not None:
                        yield section
                heading = block.text.strip()
                heading_level = self._heading_level(block.style.name)
                content = []
            elif isinstance(block, DocxParagraph):
                text = block.text.strip()
                if text:
                    content.append(text)
            elif isinstance(block, DocxTable):
                content.extend(self._get_table_blocks(block))

        if content or heading:
            section = build_section()
            if section is not None:
                yield section

    def _load_elements(self, doc: Any) -> Iterator[Document]:
        from docx.table import Table as DocxTable
        from docx.text.paragraph import Paragraph as DocxParagraph

        for block in self._iter_blocks(doc):
            if isinstance(block, DocxParagraph):
                text = block.text.strip()
                if not text:
                    continue
                metadata = {
                    "source": self.original_file_path,
                    "element_type": "paragraph",
                }
                if block.style and block.style.name:
                    metadata["style"] = block.style.name
                yield Document(page_content=text, metadata=metadata)
            elif isinstance(block, DocxTable):
                for table_block in self._get_table_blocks(block):
                    yield Document(
                        page_content=table_block,
                        metadata={
                            "source": self.original_file_path,
                            "element_type": "table",
                        },
                    )
