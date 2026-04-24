from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from word2md import cli
from word2md.converter import convert_docx_to_markdown


def build_minimal_docx(path: Path) -> None:
    content_types = """<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>
<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">
  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>
  <Default Extension=\"xml\" ContentType=\"application/xml\"/>
  <Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>
</Types>
"""
    root_rels = """<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>
<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">
  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>
</Relationships>
"""
    document_xml = """<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>
<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>
      <w:r><w:t>Demo Title</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Hello Markdown</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr/>
  </w:body>
</w:document>
"""

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", document_xml)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "sample.docx"
        dst = tmp_path / "sample.md"

        build_minimal_docx(src)
        convert_docx_to_markdown(src, dst)

        markdown = dst.read_text(encoding="utf-8")
        assert "# Demo Title" in markdown
        assert "Hello Markdown" in markdown
        assert "| H1 | H2 |" in markdown

        cli_output = tmp_path / "sample-cli.md"
        exit_code = cli.main([str(src), "-o", str(cli_output)])
        assert exit_code == 0
        assert cli_output.exists()

        launched: list[str] = []
        original_launch_gui = cli.launch_gui
        try:
            cli.launch_gui = lambda: launched.append("gui") or 0
            exit_code = cli.main([])
        finally:
            cli.launch_gui = original_launch_gui

        assert exit_code == 0
        assert launched == ["gui"]

        print("Smoke test passed")


if __name__ == "__main__":
    main()
