from __future__ import annotations

import argparse
from pathlib import Path
import sys

PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT / "src"))

import temporal_z_mabac_pipeline as pipeline


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the temporal Z-number MABAC pipeline on an anonymized workbook.")
    parser.add_argument("--dataset", type=Path, default=PROJECT / "data" / "anonymized_assessment_stream.xlsx")
    parser.add_argument("--output-dir", type=Path, default=PROJECT / "results")
    args = parser.parse_args()

    dataset = pipeline.read_dataset(args.dataset)
    result = pipeline.run_analysis(dataset)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    pipeline.write_report(args.output_dir / pipeline.REPORT_NAME, result.final_report)
    pipeline.write_analysis(args.output_dir / pipeline.ANALYSIS_NAME, result)
    pipeline.write_method_consistency_package(args.output_dir / pipeline.METHOD_CONSISTENCY_NAME, dataset, result)
    print(args.output_dir)


if __name__ == "__main__":
    main()
