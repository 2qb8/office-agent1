"""Read a PDF assignment: its text, its pages and the pictures inside it.

A methodical PDF is not only prose. The code of the changed variant and the
console output are often screenshots, so the pictures are saved beside the
job as evidence and named by page, and the text keeps page markers. That is
what lets a later step say "the code is in a picture on page 4" instead of
inventing it.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from agent.models import ToolResult
from tools.base import Tool


class PdfTool(Tool):
    name = "pdf"

    actions = (
        "read",
        "images",
        "inspect",
    )

    def run(
        self,
        action: str,
        arguments: dict[str, Any],
    ) -> ToolResult:

        if action == "read":
            return self._read(arguments)

        if action == "images":
            return self._images(arguments)

        if action == "inspect":
            return self._inspect(arguments)

        return ToolResult(
            success=False,
            error=f"Unknown pdf action: {action}",
        )

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _reader(path: Path):
        try:
            from pypdf import PdfReader
        except ImportError as exc:  # pragma: no cover - install problem
            raise RuntimeError(
                "Reading a PDF needs the 'pypdf' package: "
                "pip install pypdf"
            ) from exc

        return PdfReader(str(path))

    def _target(
        self,
        arguments: dict[str, Any],
    ) -> tuple[Path | None, ToolResult | None]:

        raw_path = arguments.get("path")

        if not raw_path:
            return None, ToolResult(
                success=False,
                error="pdf action requires 'path'.",
            )

        path = Path(str(raw_path)).resolve()

        if not path.is_file():
            return None, ToolResult(
                success=False,
                error=f"PDF not found: {path}",
            )

        if path.suffix.lower() != ".pdf":
            return None, ToolResult(
                success=False,
                error=f"Expected a PDF file: {path}",
            )

        return path, None

    # ------------------------------------------------------------------
    # Read
    # ------------------------------------------------------------------

    def _read(self, arguments: dict[str, Any]) -> ToolResult:

        path, failure = self._target(arguments)

        if failure is not None:
            return failure

        try:
            reader = self._reader(path)
            pages = [
                {
                    "page": number,
                    "text": (page.extract_text() or "").strip(),
                }
                for number, page in enumerate(reader.pages, start=1)
            ]
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Failed to read PDF: {exc}",
            )

        text = "\n".join(
            f"--- страница {item['page']} ---\n{item['text']}"
            for item in pages
        )

        return ToolResult(
            success=True,
            message=(
                f"Read {len(pages)} page(s) from {path.name}, "
                f"{len(text)} characters"
            ),
            data={
                "path": str(path),
                "page_count": len(pages),
                "pages": pages,
                "text": text,
                "character_count": len(text),
            },
            evidence=[str(path)],
        )

    # ------------------------------------------------------------------
    # Images
    # ------------------------------------------------------------------

    def _images(self, arguments: dict[str, Any]) -> ToolResult:

        path, failure = self._target(arguments)

        if failure is not None:
            return failure

        raw_directory = arguments.get("output_dir")

        directory = (
            Path(str(raw_directory)).resolve()
            if raw_directory
            else path.parent / "evidence" / "pdf-images"
        )

        try:
            reader = self._reader(path)
            directory.mkdir(parents=True, exist_ok=True)

            saved: list[dict[str, Any]] = []

            for number, page in enumerate(reader.pages, start=1):
                for index, image in enumerate(page.images, start=1):
                    suffix = Path(image.name).suffix or ".png"
                    name = f"page{number:02d}_{index}{suffix}"
                    target = directory / name
                    target.write_bytes(image.data)

                    saved.append(
                        {
                            "page": number,
                            "path": str(target),
                            "bytes": len(image.data),
                        }
                    )
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Failed to extract PDF images: {exc}",
            )

        return ToolResult(
            success=True,
            message=(
                f"Saved {len(saved)} image(s) from {path.name} "
                f"to {directory.name}"
            ),
            data={
                "path": str(path),
                "output_dir": str(directory),
                "images": saved,
                "count": len(saved),
            },
            evidence=[item["path"] for item in saved],
        )

    # ------------------------------------------------------------------
    # Inspect
    # ------------------------------------------------------------------

    def _inspect(self, arguments: dict[str, Any]) -> ToolResult:

        path, failure = self._target(arguments)

        if failure is not None:
            return failure

        try:
            reader = self._reader(path)
            page_count = len(reader.pages)
            characters = sum(
                len(page.extract_text() or "")
                for page in reader.pages
            )
            images = sum(len(page.images) for page in reader.pages)
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Failed to inspect PDF: {exc}",
            )

        return ToolResult(
            success=True,
            message=(
                f"{path.name}: {page_count} page(s), "
                f"{characters} characters, {images} image(s)"
            ),
            data={
                "path": str(path),
                "page_count": page_count,
                "character_count": characters,
                "image_count": images,
            },
            evidence=[str(path)],
        )
