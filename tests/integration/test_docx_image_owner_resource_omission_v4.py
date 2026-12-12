"""Cross-plugin gates for resource-less DOCX image-owner recovery."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

from docwen_application.bundle_mapping import build_bundle_draft
from docwen_core.docx_semantics_v3 import DocxSemanticsV3Recovery, resource_less_image_marker
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_core.paths import filesystem_path
from docwen_plugin_markdown.document_semantics_v3 import analyze_markdown_semantics_v3
from tests.integration._round_trip_helper import _primary_path, _run

pytestmark = pytest.mark.integration


@pytest.fixture(scope="module")
def authenticated_owner_docx(tmp_path_factory: pytest.TempPathFactory, round_trip_runtime: Any) -> dict[str, Path]:
    root = tmp_path_factory.mktemp("docx-image-owner-v4")
    result: dict[str, Path] = {}
    for owner_kind in ("figure", "equation", "ordinary"):
        image_path = root / f"{owner_kind}.png"
        with Image.new("RGB", (2, 2), (32, 96, 160)) as image:
            image.save(image_path, format="PNG")
        source = (
            f"{owner_kind.title()}: Recovered illustration ^{owner_kind}-owner\n\n![pixel]({image_path.name})\n"
            if owner_kind != "ordinary"
            else f"![pixel]({image_path.name}) ^ordinary-owner\n"
        )
        source_path = root / f"{owner_kind}.md"
        source_path.write_text(source, encoding="utf-8")
        forward = _run(
            round_trip_runtime,
            f"docx-image-owner-{owner_kind}-forward",
            source_path,
            source_format="markdown",
            target_format="docx",
            output_dir=root / f"forward-{owner_kind}",
        )
        result[owner_kind] = _primary_path(forward)
    return result


@pytest.mark.parametrize("owner_kind", ["figure", "ordinary"])
@pytest.mark.parametrize(
    ("recognize_text", "preserve_resources", "ocr_placement"),
    [
        (False, False, "main_md"),
        (False, True, "main_md"),
        (True, False, "main_md"),
        (True, True, "main_md"),
        (True, False, "image_md"),
        (True, True, "image_md"),
    ],
)
def test_authenticated_owner_survives_six_bundle_combinations(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    round_trip_runtime: Any,
    authenticated_owner_docx: dict[str, Path],
    owner_kind: str,
    recognize_text: bool,
    preserve_resources: bool,
    ocr_placement: str,
) -> None:
    import docwen_core.text.ocr as ocr

    observed_ocr_inputs: list[Path] = []

    def _run_ocr(path: str, **_kwargs: Any) -> ocr.OcrOutcome:
        observed = Path(path)
        assert observed.is_file()
        observed_ocr_inputs.append(observed)
        return ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="authenticated owner OCR")

    monkeypatch.setattr(ocr, "run_ocr_outcome", _run_ocr)
    result = _run(
        round_trip_runtime,
        f"owner-{owner_kind}-{recognize_text}-{preserve_resources}-{ocr_placement}",
        authenticated_owner_docx[owner_kind],
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "reverse",
        options={
            "to_md_enable_ocr": recognize_text,
            "to_md_keep_images": preserve_resources,
            "image_mode": "file",
            "ocr_placement": ocr_placement,
        },
    )

    assert result.success, result.error
    primary = next(artifact for artifact in result.artifacts if artifact.is_primary)
    primary_text = filesystem_path(primary.staging_path).read_text(encoding="utf-8")
    images = [artifact for artifact in result.artifacts if artifact.kind == "image"]
    fragments = [artifact for artifact in result.artifacts if artifact.metadata.get("ocr") is True]
    analysis = analyze_markdown_semantics_v3(primary_text, input_id=primary.suggested_name)

    assert not analysis.has_errors, analysis.diagnostics
    if owner_kind == "figure":
        [owner] = [target for target in analysis.projection["targets"] if target["kind"] == "figure"]
        assert (owner["id"], owner["title"]) == ("figure-owner", "Recovered illustration")
    else:
        [owner] = analysis.projection["anchors"]
        assert (owner["id"], owner["block_kind"], owner["placement"]) == (
            "ordinary-owner",
            "image",
            "inline",
        )

    assert ("![image omitted]()" in primary_text) is (not preserve_resources)
    assert len(images) == int(preserve_resources)
    assert len(observed_ocr_inputs) == int(recognize_text)
    assert len(fragments) == int(recognize_text and ocr_placement == "image_md")
    assert ("authenticated owner OCR" in primary_text) is (recognize_text and ocr_placement == "main_md")
    assert primary.metadata["image_count"] == int(preserve_resources)

    warning_payloads = [
        diagnostic.to_dict()
        for diagnostic in result.diagnostics
        if diagnostic.code == "DOCX2MD-IMAGE-OWNER-RESOURCE-OMITTED"
    ]
    assert len(warning_payloads) == int(not preserve_resources)
    if warning_payloads:
        [warning] = warning_payloads
        assert warning["artifact_id"] == primary.artifact_id
        assert not {"evidence_schema", "source", "range", "related_ranges", "fixes"}.intersection(warning)
        assert primary.metadata["image_owner_resource_omitted_count"] == 1

    if owner_kind == "ordinary" and not preserve_resources:
        assert "![image omitted]() ^ordinary-owner" in primary_text
    if recognize_text and ocr_placement == "main_md":
        assert primary_text.index("![") < primary_text.index("authenticated owner OCR")
    if fragments:
        fragment_text = filesystem_path(fragments[0].staging_path).read_text(encoding="utf-8")
        assert "authenticated owner OCR" in fragment_text
        assert "![" not in fragment_text
        assert "Figure:" not in fragment_text
        assert "^figure-owner" not in fragment_text
        assert "^ordinary-owner" not in fragment_text
        assert "__img_" not in primary_text

    bundle = build_bundle_draft(
        profile="document_with_resources",
        output_media_type="text/markdown",
        artifacts=tuple(result.artifacts),
    )
    assert len(bundle.entries) == 1
    assert (bundle.entries[0].artifact_id, bundle.entries[0].role) == (primary.artifact_id, "primary")
    assert sum(artifact.kind == "document" for artifact in bundle.artifacts) == 1
    assert sum(artifact.kind == "resource" for artifact in bundle.artifacts) == int(preserve_resources)
    assert sum(artifact.kind == "fragment" for artifact in bundle.artifacts) == int(
        recognize_text and ocr_placement == "image_md"
    )
    assert sum(relation.type == "resource_of" and relation.role == "image" for relation in bundle.relations) == int(
        preserve_resources
    )
    assert sum(relation.type == "resource_of" and relation.role == "manifest" for relation in bundle.relations) == 0
    assert sum(relation.type == "fragment_of" and relation.role == "ocr_text" for relation in bundle.relations) == int(
        recognize_text and ocr_placement == "image_md"
    )


@pytest.mark.parametrize("owner_kind", ["figure", "ordinary"])
def test_authenticated_owner_omit_fails_closed_without_partial_bundle(
    tmp_path: Path,
    round_trip_runtime: Any,
    authenticated_owner_docx: dict[str, Path],
    owner_kind: str,
) -> None:
    output_dir = tmp_path / "reverse"
    result = _run(
        round_trip_runtime,
        f"owner-{owner_kind}-omit-fail-closed",
        authenticated_owner_docx[owner_kind],
        source_format="docx",
        target_format="md",
        output_dir=output_dir,
        options={
            "to_md_enable_ocr": True,
            "to_md_keep_images": True,
            "image_mode": "omit",
        },
    )

    assert not result.success
    assert result.error is not None
    assert result.error.diagnostic_code == "DOCX2MD-PARSE-ERROR"
    assert result.error.message == "image_mode=omit cannot preserve an authenticated DOCX image owner"
    assert result.artifacts == []
    assert not output_dir.exists() or not any(path.is_file() for path in output_dir.rglob("*"))


@pytest.mark.parametrize("owner_kind", ["figure", "equation", "ordinary"])
def test_recovered_resource_less_owner_can_return_to_word_and_markdown(
    tmp_path: Path,
    round_trip_runtime: Any,
    authenticated_owner_docx: dict[str, Path],
    owner_kind: str,
) -> None:
    first = _run(
        round_trip_runtime,
        "first-image-omission",
        authenticated_owner_docx[owner_kind],
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "first",
        options={"to_md_keep_images": False, "to_md_enable_ocr": False, "image_mode": "file"},
    )
    markdown = _primary_path(first)
    request = ConversionRequest(
        request_id="resource-less-declared-input",
        input_refs=[
            FileRef(
                path=str(markdown),
                format="markdown",
                category="document",
                input_kind="document",
                input_role="source",
                logical_path="source.md",
                media_type="text/markdown",
            )
        ],
        target_format="docx",
        output_policy=OutputPolicy(output_dir=str(tmp_path / "word")),
        options={"markdown_extensions": {"input": MarkdownExtensions.obsidian().to_dict()}},
    )
    word = _primary_path(round_trip_runtime.execute(request))
    document = Document(str(word))
    assert not document.element.xpath("//w:drawing")
    second = _run(
        round_trip_runtime,
        "second-image-omission",
        word,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "second",
        options={"to_md_keep_images": True, "to_md_enable_ocr": False, "image_mode": "file"},
    )
    result = _primary_path(second).read_text(encoding="utf-8")
    assert not [artifact for artifact in second.artifacts if artifact.kind == "image"]
    if owner_kind != "ordinary":
        assert f"{owner_kind.title()}: Recovered illustration ^{owner_kind}-owner\n\n![image omitted]()" in result
    else:
        assert "![image omitted]() ^ordinary-owner" in result


@pytest.mark.parametrize(
    ("linked", "keep_images", "label"),
    [(False, False, ""), (True, False, ""), (True, False, "Open chart"), (True, True, "")],
    ids=["unlinked-omitted", "linked-omitted", "label-retained", "linked-retained"],
)
def test_linked_figure_omission_recovers_an_exact_standalone_carrier(
    tmp_path: Path, round_trip_runtime: Any, linked: bool, keep_images: bool, label: str
) -> None:
    target = "https://example.invalid/chart"
    image = tmp_path / "plot.png"
    with Image.new("RGB", (4, 3), (32, 96, 160)) as picture:
        picture.save(image)
    markdown = tmp_path / "figure.md"
    reference = "![Plot](plot.png)"
    block = f"[{reference}]({target})" if linked else reference
    markdown.write_bytes(f"Figure: March ^chart\n\n{block}\n".encode())
    source_ref = FileRef(
        path=str(markdown),
        format="markdown",
        category="document",
        input_kind="document",
        input_role="source",
        logical_path="source.md",
        media_type="text/markdown",
    )
    image_ref = FileRef(
        path=str(image),
        format="png",
        category="image",
        input_kind="resource",
        input_role="linked_resource",
        logical_path="plot.png",
        media_type="image/png",
    )
    options = {"markdown_extensions": {"input": MarkdownExtensions.obsidian().to_dict()}}
    source_word = _primary_path(
        round_trip_runtime.execute(
            ConversionRequest(
                request_id="declared-picture-with-caption",
                input_refs=[source_ref, image_ref],
                target_format="docx",
                output_policy=OutputPolicy(output_dir=str(tmp_path / "source-word")),
                options=options,
            )
        )
    )
    if label:
        document = Document(str(source_word))
        [hyperlink] = document.element.xpath("//w:hyperlink[w:r/w:drawing]")
        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = label
        run.append(text)
        hyperlink.append(run)
        source_word = tmp_path / "word-with-label.docx"
        document.save(str(source_word))

    reverse = _run(
        round_trip_runtime,
        "linked-figure-image-omission",
        source_word,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "markdown",
        options={"to_md_keep_images": keep_images, "to_md_enable_ocr": False, "image_mode": "file"},
    )
    recovered = _primary_path(reverse)
    output = recovered.read_text(encoding="utf-8")
    warnings = [item for item in reverse.diagnostics if item.code == "DOCX2MD-IMAGE-OWNER-RESOURCE-OMITTED"]
    resources = [item for item in reverse.artifacts if item.kind == "image"]
    if keep_images:
        assert not warnings
        [resource] = resources
        assert f"[![Plot]({resource.suggested_name})]({target})" in output
        assert filesystem_path(resource.staging_path).read_bytes() == image.read_bytes()
        return

    assert [warning.artifact_id for warning in warnings] == [
        next(item.artifact_id for item in reverse.artifacts if item.is_primary)
    ]
    assert not resources
    assert "Figure: March ^chart\n\n![image omitted]()\n" in output
    assert "[![image omitted]()](" not in output
    if label:
        assert f"![image omitted]()\n\n[{label}]({target})" in output
    [figure] = analyze_markdown_semantics_v3(output, input_id="recovered").projection["targets"]
    span = figure["object_range"]
    assert output[span["start"] : span["end"]].strip() == "![image omitted]()"

    restored = _primary_path(
        round_trip_runtime.execute(
            ConversionRequest(
                request_id="declared-resource-less-caption",
                input_refs=[
                    FileRef(
                        path=str(recovered),
                        format="markdown",
                        category="document",
                        input_kind="document",
                        input_role="source",
                        logical_path="recovered.md",
                        media_type="text/markdown",
                    )
                ],
                target_format="docx",
                output_policy=OutputPolicy(output_dir=str(tmp_path / "restored-word")),
                options=options,
            )
        )
    )
    document = Document(str(restored))
    [carrier] = [node for node in document.element.xpath("//w:p") if resource_less_image_marker(node) is not None]
    caption = DocxSemanticsV3Recovery.load(restored, document).caption_for_object(carrier)
    assert caption is not None and (caption.kind, caption.source_id) == ("figure", "chart")
    assert not document.element.xpath("//w:drawing")
    if label:
        [link] = document.element.xpath("//w:hyperlink")
        assert document.part.rels[link.get(qn("r:id"))].target_ref == target
        assert "".join(link.xpath(".//w:t/text()")) == label


@pytest.mark.parametrize(
    ("source_object", "recovered_object"),
    [("$$x + 1 = 2$$", "$$"), ("| Name | Value |\n| --- | --- |\n| A | B |", "| Name | Value |")],
    ids=["equation", "table"],
)
@pytest.mark.parametrize("image_mode", ["file", "omit"])
def test_non_image_figure_ignores_image_export_mode(
    tmp_path: Path, round_trip_runtime: Any, source_object: str, recovered_object: str, image_mode: str
) -> None:
    source = tmp_path / "figure.md"
    source.write_text(f"Figure: Recovered object ^figure-owner\n\n{source_object}\n", encoding="utf-8")
    word = _primary_path(
        _run(
            round_trip_runtime,
            "non-image-figure-forward",
            source,
            source_format="markdown",
            target_format="docx",
            output_dir=tmp_path / "word",
        )
    )
    reverse = _run(
        round_trip_runtime,
        "non-image-figure-reverse",
        word,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "reverse",
        options={"image_mode": image_mode},
    )
    result = _primary_path(reverse).read_text(encoding="utf-8")
    assert f"Figure: Recovered object ^figure-owner\n\n{recovered_object}" in result
    assert "![image omitted]()" not in result
    assert all(artifact.kind != "image" for artifact in reverse.artifacts)


@pytest.mark.parametrize("owner_kind", ["figure", "ordinary"])
def test_authenticated_owner_base64_remains_a_semantic_image_owner(
    tmp_path: Path,
    round_trip_runtime: Any,
    authenticated_owner_docx: dict[str, Path],
    owner_kind: str,
) -> None:
    result = _run(
        round_trip_runtime,
        f"owner-{owner_kind}-base64",
        authenticated_owner_docx[owner_kind],
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "reverse",
        options={
            "to_md_enable_ocr": False,
            "to_md_keep_images": True,
            "image_mode": "base64",
        },
    )

    assert result.success, result.error
    primary = next(artifact for artifact in result.artifacts if artifact.is_primary)
    primary_text = filesystem_path(primary.staging_path).read_text(encoding="utf-8")
    analysis = analyze_markdown_semantics_v3(primary_text, input_id=primary.suggested_name)

    assert not analysis.has_errors, analysis.diagnostics
    assert "data:image/png;base64," in primary_text
    assert "<!-- image omitted:" not in primary_text
    assert sum(artifact.kind == "image" for artifact in result.artifacts) == 1
    if owner_kind == "figure":
        [owner] = [target for target in analysis.projection["targets"] if target["kind"] == "figure"]
        assert (owner["id"], owner["title"]) == ("figure-owner", "Recovered illustration")
    else:
        [owner] = analysis.projection["anchors"]
        assert (owner["id"], owner["block_kind"], owner["placement"]) == (
            "ordinary-owner",
            "image",
            "inline",
        )
