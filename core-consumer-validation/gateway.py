"""Run the frozen OpenClaw verifier with extra fixtures on its actual loopback Gateway."""

import argparse
import importlib.util
import json
import os
from pathlib import Path
import shutil
import sys

from fixtures import inspect, sha256


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("checkout", type=Path)
    parser.add_argument("package", type=Path)
    parser.add_argument("core", type=Path)
    parser.add_argument("version")
    parser.add_argument("fixtures", type=Path)
    parser.add_argument("evidence", type=Path)
    args = parser.parse_args()
    spec = importlib.util.spec_from_file_location(
        "stock_gateway", args.checkout / "scripts/verify-gateway-roundtrip.py"
    )
    stock = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(stock)
    original_checks = stock.observe_round_trip
    failures = {}

    def with_regressions(url, token, work, core_version, *, evidence_dir):
        outputs = original_checks(url, token, work, core_version, evidence_dir=evidence_dir)
        evidence = {"cases": {}, "failures": failures}
        inputs_dir = work / "core-consumer-fixtures"
        shutil.copytree(args.fixtures, inputs_dir)
        image = inputs_dir / "probe.png"
        image_hash = sha256(image.read_bytes())
        for case in ("inline", "quoted", "quoted-with-definition", "linked", "linked-sized", "navigation"):
            authored = inputs_dir / f"{case}.md"
            authored_hash = sha256(authored.read_bytes())
            files = [{"file": str(authored), "kind": "document", "role": "source", "logicalPath": authored.name}]
            if case not in {"inline", "navigation"}:
                files.append({"file": str(image), "kind": "resource", "role": "linked_resource", "logicalPath": image.name})
            destination = work / ("core-" + case)
            try:
                result = stock.invoke(url, token, "docwen_convert", {
                    "inputs": files, "to": "docx", "outputDir": str(destination),
                })
                document = Path(result["output"]["preferred_artifact"]).resolve(strict=True)
                assert document.is_relative_to(destination)
                output = evidence_dir / f"core-{case}.docx"
                shutil.copyfile(document, output)
                evidence["cases"][case] = inspect(output, case)
                assert sha256(authored.read_bytes()) == authored_hash
                assert sha256(image.read_bytes()) == image_hash
            except Exception as error:
                failures[case] = f"{type(error).__name__}: {error}"
        (evidence_dir / "core-consumer-cases.json").write_text(json.dumps(evidence, indent=2), encoding="utf-8")
        outputs["coreConsumerCases"] = evidence
        return outputs

    stock.observe_round_trip = with_regressions
    os.chdir(args.checkout)
    stock.verify(args.package, args.core, args.version, source_integration=True, evidence_dir=args.evidence)
    if failures:
        sys.exit("Failed targeted Gateway cases: " + ", ".join(failures))


if __name__ == "__main__":
    main()
