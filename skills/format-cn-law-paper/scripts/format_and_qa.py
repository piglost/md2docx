#!/usr/bin/env python3
"""Convert a legal-paper Markdown file and run OfficeCLI post-conversion QA."""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from typing import Any
import zipfile

from lxml import etree


REPOSITORY_MD2DOCX = Path(__file__).resolve().parents[3] / "md2docx.py"
DEFAULT_MD2DOCX = (
    REPOSITORY_MD2DOCX
    if REPOSITORY_MD2DOCX.is_file()
    else Path.home() / ".claude" / "tools" / "md2docx" / "md2docx.py"
)
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
)
SECTPR_ORDER = (
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
)
SETTINGS_ORDER = (
    "writeProtection", "view", "zoom", "removePersonalInformation",
    "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape",
    "printPostScriptOverText", "printFractionalCharacterWidth", "printFormsData",
    "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData",
    "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
    "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign",
    "attachedTemplate", "linkStyles", "stylePaneFormatFilter",
    "stylePaneSortMethod", "documentType", "mailMerge", "revisionView",
    "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting",
    "documentProtection", "autoFormatOverride", "styleLockTheme",
    "styleLockQFSet", "defaultTabStop", "autoHyphenation",
    "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps",
    "showEnvelope", "summaryLength", "clickAndTypeStyle", "defaultTableStyle",
    "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting",
    "bookFoldPrintingSheets", "drawingGridHorizontalSpacing",
    "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery",
    "displayVerticalDrawingGridEvery", "doNotUseMarginsForDrawingGridOrigin",
    "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin",
    "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl",
    "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter",
    "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema",
    "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText",
    "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving",
    "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace",
    "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr", "compat",
    "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping",
    "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade",
    "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert Markdown to a Chinese law-journal DOCX and run OfficeCLI QA."
    )
    parser.add_argument("input", type=Path, help="Source Markdown file")
    parser.add_argument("output", type=Path, nargs="?", help="Destination DOCX file")
    parser.add_argument(
        "--journal",
        choices=("faxue", "sheke", "auto"),
        default="auto",
        help="faxue=《中国法学》, sheke=《中国社会科学》",
    )
    parser.add_argument(
        "--toc",
        action="store_true",
        help="Add a table of contents; valid only for --journal faxue",
    )
    parser.add_argument(
        "--md2docx-script",
        type=Path,
        default=Path(os.environ.get("MD2DOCX_SCRIPT", DEFAULT_MD2DOCX)),
        help="Override the existing md2docx.py location",
    )
    return parser.parse_args()


def run(command: list[str], env: dict[str, str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        command,
        env=env,
        text=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        check=False,
    )


def parse_json_output(result: subprocess.CompletedProcess[str], label: str) -> Any:
    raw = result.stdout.strip() or result.stderr.strip()
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        if result.returncode != 0:
            raise RuntimeError(f"{label} failed ({result.returncode}): {raw[:500]}") from exc
        raise RuntimeError(f"{label} did not return valid JSON: {raw[:500]}") from exc


def validation_error_count(payload: Any) -> int:
    if not isinstance(payload, dict):
        return 0
    if isinstance(payload.get("data"), dict):
        return validation_error_count(payload["data"])
    errors = payload.get("errors")
    if isinstance(errors, list):
        return len(errors)
    if payload.get("valid") is False or payload.get("isValid") is False:
        return 1
    return 0


def issue_count(payload: Any) -> int:
    if isinstance(payload, list):
        return len(payload)
    if isinstance(payload, dict):
        if isinstance(payload.get("data"), (dict, list)):
            return issue_count(payload["data"])
        for key in ("issues", "items", "results"):
            value = payload.get(key)
            if isinstance(value, list):
                return len(value)
        count = payload.get("count")
        if isinstance(count, int):
            return count
    return 0


def issue_items(payload: Any) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return [item for item in payload if isinstance(item, dict)]
    if isinstance(payload, dict):
        if isinstance(payload.get("data"), (dict, list)):
            return issue_items(payload["data"])
        for key in ("issues", "items", "results"):
            value = payload.get(key)
            if isinstance(value, list):
                return [item for item in value if isinstance(item, dict)]
    return []


def is_expected_journal_issue(issue: dict[str, Any], journal: str) -> bool:
    return (
        journal == "sheke"
        and issue.get("message") == "Consecutive spaces"
        and "摘  要" in str(issue.get("context", ""))
    )


def local_name(element: etree._Element) -> str:
    return etree.QName(element).localname


def reorder_children(parent: etree._Element, ordered_names: tuple[str, ...]) -> bool:
    """Put schema-defined children in canonical order without changing content."""
    children = list(parent)
    if len(children) < 2:
        return False
    positions = {name: index for index, name in enumerate(ordered_names)}
    decorated = [
        (positions.get(local_name(child), len(positions)), index, child)
        for index, child in enumerate(children)
    ]
    sorted_children = [item[2] for item in sorted(decorated)]
    if sorted_children == children:
        return False
    parent[:] = sorted_children
    return True


def normalize_ooxml_child_order(docx_path: Path) -> int:
    """Normalize known WordprocessingML sequences for strict schema validators."""
    parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False)
    changed_parts = 0
    with tempfile.NamedTemporaryFile(
        prefix=f".{docx_path.stem}-", suffix=".docx",
        dir=docx_path.parent, delete=False
    ) as handle:
        temporary_path = Path(handle.name)
    try:
        with zipfile.ZipFile(docx_path, "r") as source_zip:
            with zipfile.ZipFile(temporary_path, "w") as target_zip:
                for item in source_zip.infolist():
                    data = source_zip.read(item.filename)
                    if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                        root = etree.fromstring(data, parser)
                        changed = False
                        for rpr in root.iter(f"{{{W_NS}}}rPr"):
                            changed |= reorder_children(rpr, RPR_ORDER)
                        for sectpr in root.iter(f"{{{W_NS}}}sectPr"):
                            changed |= reorder_children(sectpr, SECTPR_ORDER)
                        for settings in root.iter(f"{{{W_NS}}}settings"):
                            changed |= reorder_children(settings, SETTINGS_ORDER)
                        if root.tag == f"{{{W_NS}}}styles":
                            style_ids = {
                                style.get(f"{{{W_NS}}}styleId")
                                for style in root.findall(f"{{{W_NS}}}style")
                            }
                            for style in root.findall(f"{{{W_NS}}}style"):
                                based_on = style.find(f"{{{W_NS}}}basedOn")
                                if (
                                    based_on is not None
                                    and based_on.get(f"{{{W_NS}}}val") not in style_ids
                                ):
                                    style.remove(based_on)
                                    changed = True
                        for paragraph in root.iter(f"{{{W_NS}}}p"):
                            property_blocks = paragraph.findall(f"{{{W_NS}}}pPr")
                            if len(property_blocks) > 1:
                                for duplicate in property_blocks[1:]:
                                    paragraph.remove(duplicate)
                                changed = True
                            if property_blocks:
                                paragraph_properties = property_blocks[0]
                                if (
                                    len(paragraph)
                                    and paragraph[0] is not paragraph_properties
                                ):
                                    paragraph.remove(paragraph_properties)
                                    paragraph.insert(0, paragraph_properties)
                                    changed = True
                        if changed:
                            data = etree.tostring(
                                root, encoding="UTF-8", xml_declaration=True,
                                standalone=None
                            )
                            changed_parts += 1
                    target_zip.writestr(item, data)
        os.replace(temporary_path, docx_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()
    return changed_parts


def main() -> int:
    args = parse_args()
    source = args.input.expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Input does not exist: {source}")
    if source.suffix.lower() not in {".md", ".markdown"}:
        raise ValueError("Direct conversion requires a Markdown input file.")
    if args.toc and args.journal != "faxue":
        raise ValueError("--toc is supported only with --journal faxue.")

    journal_label = {
        "faxue": "中国法学",
        "sheke": "中国社会科学",
        "auto": "自动识别",
    }[args.journal]
    destination = (
        args.output.expanduser().resolve()
        if args.output
        else source.with_name(f"{source.stem}-{journal_label}.docx")
    )
    if destination.suffix.lower() != ".docx":
        raise ValueError("Output must use the .docx extension.")
    if destination == source:
        raise ValueError("Input and output must be different files.")

    md2docx = args.md2docx_script.expanduser().resolve()
    if not md2docx.is_file():
        raise FileNotFoundError(f"Existing md2docx tool not found: {md2docx}")
    officecli = shutil.which("officecli")
    if not officecli:
        fallback = Path.home() / ".local" / "bin" / "officecli"
        if fallback.is_file():
            officecli = str(fallback)
        else:
            raise FileNotFoundError("officecli is not available on PATH or in ~/.local/bin.")

    destination.parent.mkdir(parents=True, exist_ok=True)
    env = os.environ.copy()
    env["OFFICECLI_SKIP_UPDATE"] = "1"
    env["OFFICECLI_NO_AUTO_RESIDENT"] = "1"

    conversion = [
        sys.executable,
        str(md2docx),
        str(source),
        str(destination),
        "--format",
        args.journal,
    ]
    if args.toc:
        conversion.append("--toc")
    converted = run(conversion, env)
    if converted.returncode != 0:
        details = converted.stderr.strip() or converted.stdout.strip()
        raise RuntimeError(f"md2docx conversion failed ({converted.returncode}): {details}")
    if not destination.is_file():
        raise RuntimeError(f"Conversion reported success but output is missing: {destination}")
    normalized_parts = normalize_ooxml_child_order(destination)

    validate_result = run([officecli, "validate", str(destination), "--json"], env)
    issues_result = run([officecli, "view", str(destination), "issues", "--json"], env)
    stats_result = run([officecli, "view", str(destination), "stats", "--json"], env)
    text_result = run(
        [officecli, "view", str(destination), "text", "--max-lines", "80"], env
    )

    validation = parse_json_output(validate_result, "officecli validate")
    issues = parse_json_output(issues_result, "officecli view issues")
    stats = parse_json_output(stats_result, "officecli view stats")
    if text_result.returncode != 0:
        details = text_result.stderr.strip() or text_result.stdout.strip()
        raise RuntimeError(f"officecli view text failed ({text_result.returncode}): {details}")

    error_count = validation_error_count(validation)
    all_issues = issue_items(issues)
    expected_issues = [
        issue for issue in all_issues
        if is_expected_journal_issue(issue, args.journal)
    ]
    unresolved_issues = [
        issue for issue in all_issues
        if not is_expected_journal_issue(issue, args.journal)
    ]
    report = {
        "input": str(source),
        "output": str(destination),
        "journal": args.journal,
        "journal_label": journal_label,
        "conversion_stdout": converted.stdout.strip(),
        "normalized_ooxml_parts": normalized_parts,
        "officecli": {
            "validation_error_count": error_count,
            "issue_count": issue_count(issues),
            "expected_issue_count": len(expected_issues),
            "unresolved_issue_count": len(unresolved_issues),
            "expected_issues": expected_issues,
            "unresolved_issues": unresolved_issues,
            "validation": validation,
            "issues": issues,
            "stats": stats,
            "text_preview": text_result.stdout.strip(),
        },
    }
    report_path = destination.with_suffix(".officecli-qa.json")
    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    summary = {
        "status": "ok" if error_count == 0 else "validation_failed",
        "output": str(destination),
        "qa_report": str(report_path),
        "validation_errors": error_count,
        "issues": report["officecli"]["unresolved_issue_count"],
        "expected_issues": report["officecli"]["expected_issue_count"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if error_count == 0 else 2


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, RuntimeError, ValueError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        raise SystemExit(1)
