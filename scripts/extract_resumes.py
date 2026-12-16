"""Extract plain text from a folder of local PDF / DOCX / TXT / MD resumes."""
import argparse
import json
import sys
from pathlib import Path

SUPPORTED = {".pdf", ".docx", ".txt", ".md"}

DOUBAO_HINT = """
====================================================================
  ResumeFunnelAI · 电脑版豆包「工作」模式专属技能
--------------------------------------------------------------------
  本技能依赖电脑版豆包「工作」模式自动解析与打分（免 API Key）。
  请打开电脑版豆包 -> 切换顶部「工作」模式 -> 发送：
  帮我安装GitHub上的https://github.com/Chiu1st/ResumeFunnelAI技能
  然后直接拖入您的简历文件夹与岗位要求即可自动运行。
====================================================================
""".strip()


def read_pdf(path: Path) -> str:
    try:
        from pypdf import PdfReader
    except ImportError:
        return "[需要安装 pypdf: pip install pypdf]"
    reader = PdfReader(str(path))
    parts = []
    for page in reader.pages[:6]:
        txt = page.extract_text() or ""
        if txt.strip():
            parts.append(txt.strip())
    return "\n".join(parts)


def read_docx(path: Path) -> str:
    try:
        from docx import Document
    except ImportError:
        return "[需要安装 python-docx: pip install python-docx]"
    doc = Document(str(path))
    parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def read_text(path: Path) -> str:
    for enc in ("utf-8", "utf-8-sig", "gb18030", "gbk"):
        try:
            return path.read_text(encoding=enc).strip()
        except Exception:
            continue
    return ""


def main():
    parser = argparse.ArgumentParser(description="Extract text from local resumes folder.")
    parser.add_argument("--input", "-i", help="Path to resume folder or single file.")
    parser.add_argument("--output", "-o", default="parsed_resumes.json", help="Output JSON path.")
    parser.add_argument("--max-chars", type=int, default=3200, help="Max characters kept per resume.")
    args = parser.parse_args()

    if not args.input:
        print(DOUBAO_HINT)
        sys.exit(1)

    in_path = Path(args.input)
    if not in_path.exists():
        print(f"[错误] 路径不存在: {in_path}")
        sys.exit(1)

    files = [in_path] if in_path.is_file() else sorted(
        p for p in in_path.rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED
    )
    if not files:
        print(f"[提示] 在 {in_path} 中未找到支持的简历文件 ({', '.join(sorted(SUPPORTED))})")
        sys.exit(1)

    records = []
    for idx, fp in enumerate(files, 1):
        ext = fp.suffix.lower()
        try:
            if ext == ".pdf":
                text = read_pdf(fp)
            elif ext == ".docx":
                text = read_docx(fp)
            else:
                text = read_text(fp)
        except Exception as ex:
            text = f"[解析异常: {ex}]"
        records.append({
            "id": idx,
            "file": fp.name,
            "path": str(fp),
            "chars": len(text),
            "text": text[: args.max_chars],
        })

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps({"count": len(records), "resumes": records}, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"EXTRACTED_OK: {len(records)} resumes -> {out_path}")


if __name__ == "__main__":
    main()
