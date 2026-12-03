from __future__ import annotations

import argparse
from pathlib import Path

from report_engine import (
    analyze,
    build_template,
    discover_excel_files,
    generate_excel_report,
    generate_word_report,
    load_sources,
    unique_output_path,
)


def run_batch(input_dir: Path, output_dir: Path, template_path: Path, attainment_target: float, defect_limit: float) -> int:
    try:
        paths = discover_excel_files(input_dir)
    except (OSError, ValueError) as exc:
        print(f"[오류] 입력 폴더 확인 실패: {exc}")
        return 2
    if not paths:
        print(f"[오류] 처리할 엑셀 파일이 없습니다: {input_dir}")
        return 2

    print(f"엑셀 파일 {len(paths)}개를 확인했습니다.")
    loaded = load_sources((path.name, path) for path in paths)
    for result in loaded.files:
        print(f"- {result['파일']}: {result['상태']} / 유효 데이터 {result['행수']}행")
    if not loaded.issues.empty:
        print(f"[주의] 검증 이슈 {len(loaded.issues)}건")
        for _, issue in loaded.issues.iterrows():
            print(f"  {issue['심각도']}: {issue['파일']} {issue['시트']} 행 {issue['행']} {issue['열']} - {issue['내용']}")
    if loaded.data.empty:
        print("[오류] 분석 가능한 데이터가 없습니다.")
        return 1

    analysis = analyze(loaded.data, attainment_target, defect_limit)
    try:
        if not template_path.exists():
            build_template(template_path)
        word_path = unique_output_path(output_dir, "생산실적_분석보고서", ".docx")
        excel_path = unique_output_path(output_dir, "생산실적_분석자료", ".xlsx")
        generate_word_report(analysis, loaded.issues, word_path, template_path)
        generate_excel_report(analysis, loaded.issues, excel_path, loaded.files)
    except Exception as exc:
        print(f"[오류] 결과물 생성 실패: {exc}")
        return 1

    summary = analysis["summary"]
    print("\n처리 완료")
    print(f"- 계획 생산수량: {summary['계획수량']:,.0f}")
    print(f"- 실제 생산수량: {summary['생산수량']:,.0f}")
    print(f"- 달성률: {summary['달성률(%)']:.2f}%")
    print(f"- 불량률: {summary['불량률(%)']:.2f}%")
    print(f"- Word: {word_path}")
    print(f"- Excel: {excel_path}")
    return 0


def main() -> int:
    root = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="input 폴더의 생산실적 엑셀을 일괄 분석합니다.")
    parser.add_argument("--input", type=Path, default=root / "input", help="분석 대상 폴더")
    parser.add_argument("--output", type=Path, default=root / "output", help="결과 저장 폴더")
    parser.add_argument("--template", type=Path, default=root / "templates" / "report_template.docx", help="Word 템플릿")
    parser.add_argument("--attainment-target", type=float, default=100.0, help="달성률 목표(%%)")
    parser.add_argument("--defect-limit", type=float, default=2.0, help="허용 불량률(%%)")
    args = parser.parse_args()
    return run_batch(args.input, args.output, args.template, args.attainment_target, args.defect_limit)


if __name__ == "__main__":
    raise SystemExit(main())
