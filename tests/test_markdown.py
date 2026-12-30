from email_agent.markdown import render_summaries


def test_page_includes_coverage_but_no_raw_records_or_mail_identifiers():
    page = render_summaries(
        {
            "message_id": "private-id",
            "attachments": [
                {
                    "index": 6,
                    "filename": r"C:\private-folder\sales.xlsx",
                    "status": "partial",
                    "engine": "Rust",
                    "summary": "Orders (15 rows)\nPending (4)",
                    "warning": "Hidden sheet skipped.",
                    "text": "private-row",
                    "sheets": [{"name": "private-sheet"}],
                },
                {
                    "index": 7,
                    "filename": "메모.png",
                    "status": "read",
                    "engine": "C++",
                    "summary": "Due Friday",
                    "image": {"width": 600, "height": 400, "ocr": "read"},
                },
            ],
            "next_offset": 10,
        }
    )
    assert "## 6. `sales.xlsx`" in page and "## 7. `메모.png`" in page
    assert "**Partial** · `Rust`" in page
    assert "Orders (15 rows)" in page and "Pending (4)" in page
    assert "Hidden sheet skipped." in page
    assert "**Read** · `C++` · 600 × 400 px" in page and "OCR" in page
    assert "Due Friday" in page and "offset 10" in page
    assert "private" not in page


def test_untrusted_content_cannot_close_markdown_spans():
    page = render_summaries(
        {
            "attachments": [
                {
                    "index": 1,
                    "filename": "../`one\n# Heading.md",
                    "status": "read",
                    "summary": (
                        "```\n![image](data:text/plain,x)\n<img src=x> https://example.com\n"
                        "first `` second"
                    ),
                }
            ]
        }
    )
    assert "## 1. `` `one # Heading.md ``" in page
    assert "\n```` ``` ````\n" in page
    assert "\n`![image](data:text/plain,x)`\n" in page
    assert "\n`<img src=x> https://example.com`\n" in page
    assert "\n```first `` second```\n" in page


def test_do_not_invent_results_for_skipped_or_unavailable_files():
    page = render_summaries(
        {
            "attachments": [
                {"index": 1, "status": "skipped", "reason": "Unsupported format."},
                {"index": 2, "status": "unavailable", "summary": "private", "error": "private"},
                {"index": 3, "status": "unknown", "text": "private"},
                {
                    "index": 4,
                    "status": "partial",
                    "image": {"ocr": "no_text"},
                    "warning": "No text detected.",
                },
            ]
        }
    )
    assert "Unnamed attachment" in page
    assert "**Skipped**" in page and "Unsupported format." in page
    assert page.count("**Unavailable**") == 2 and "private" not in page
    assert "No text detected." in page and "Text recognized" not in page
    assert "offset" not in page
    assert "No attachments" in render_summaries({"attachments": [], "next_offset": None})
