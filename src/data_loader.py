"""생산실적 엑셀 파일 탐색, 통합 및 데이터 품질 검증 모듈."""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Any, Sequence

import openpyxl
import pandas as pd

from src.config import (
    NUMERIC_COLUMNS,
    REQUIRED_COLUMNS,
    SUPPORTED_EXCEL_EXTENSIONS,
    TEXT_COLUMNS,
)


@dataclass
class FileLoadStatus:
    """개별 엑셀 파일의 적재 및 검증 요약 상태."""

    file_name: str
    sheet_name: str
    status: str  # "성공", "부분 성공", "오류", "빈 파일"
    total_rows: int = 0
    valid_rows: int = 0
    error_rows: int = 0
    duplicate_rows: int = 0
    message: str = ""


@dataclass
class ValidationIssue:
    """행/파일 단위로 검출된 데이터 이상 및 검증 오류 항목."""

    file_name: str
    row_number: int | None
    issue_type: str
    severity: str  # "오류", "주의"
    detail: str


@dataclass
class LoadedDataset:
    """통합 및 검증이 완료된 생산실적 데이터셋."""

    df: pd.DataFrame
    raw_preview_df: pd.DataFrame
    file_statuses: list[FileLoadStatus] = field(default_factory=list)
    issues: list[ValidationIssue] = field(default_factory=list)
    total_raw_rows: int = 0
    valid_rows: int = 0
    error_rows: int = 0
    duplicate_removed_count: int = 0

    @property
    def has_valid_data(self) -> bool:
        """분석 가능한 정상 행이 1건 이상 존재하는지 여부를 반환합니다."""
        return not self.df.empty

    def issues_to_dataframe(self) -> pd.DataFrame:
        """검증 이슈 목록을 표/엑셀 출력용 DataFrame으로 변환합니다."""
        if not self.issues:
            return pd.DataFrame(
                columns=["파일명", "행번호", "유형", "심각도", "상세 내용"]
            )
        return pd.DataFrame(
            [
                {
                    "파일명": item.file_name,
                    "행번호": item.row_number if item.row_number is not None else "-",
                    "유형": item.issue_type,
                    "심각도": item.severity,
                    "상세 내용": item.detail,
                }
                for item in self.issues
            ]
        )

    def file_statuses_to_dataframe(self) -> pd.DataFrame:
        """파일별 적재 현황을 DataFrame으로 변환합니다."""
        if not self.file_statuses:
            return pd.DataFrame(
                columns=[
                    "파일명",
                    "시트명",
                    "상태",
                    "원본행수",
                    "정상행수",
                    "오류행수",
                    "중복제거수",
                    "안내 메시지",
                ]
            )
        return pd.DataFrame(
            [
                {
                    "파일명": s.file_name,
                    "시트명": s.sheet_name,
                    "상태": s.status,
                    "원본행수": s.total_rows,
                    "정상행수": s.valid_rows,
                    "오류행수": s.error_rows,
                    "중복제거수": s.duplicate_rows,
                    "안내 메시지": s.message,
                }
                for s in self.file_statuses
            ]
        )


def discover_excel_files(folder_path: str | Path) -> list[Path]:
    """지정된 폴더에서 임시 잠금 파일(~$)을 제외한 엑셀 파일 목록을 탐색합니다."""
    folder = Path(folder_path).expanduser()
    if not folder.exists():
        raise FileNotFoundError(f"지정한 폴더를 찾을 수 없습니다: {folder}")
    if not folder.is_dir():
        raise NotADirectoryError(f"지정한 경로가 폴더가 아닙니다: {folder}")

    files = [
        p
        for p in sorted(folder.iterdir(), key=lambda x: x.name.lower())
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_EXCEL_EXTENSIONS
        and not p.name.startswith("~$")
    ]
    return files


def load_from_folder(
    folder_path: str | Path,
    deduplicate: bool = True,
) -> LoadedDataset:
    """지정 폴더 내 모든 엑셀 파일을 탐색하여 검증 및 통합합니다."""
    files = discover_excel_files(folder_path)
    if not files:
        return LoadedDataset(
            df=_empty_clean_df(),
            raw_preview_df=pd.DataFrame(columns=REQUIRED_COLUMNS),
            issues=[
                ValidationIssue(
                    file_name=str(folder_path),
                    row_number=None,
                    issue_type="파일 없음",
                    severity="오류",
                    detail=(
                        f"폴더({folder_path}) 내에 분석 가능한 엑셀 파일"
                        f"({', '.join(SUPPORTED_EXCEL_EXTENSIONS)})이 없습니다."
                    ),
                )
            ],
        )
    sources: list[tuple[str, Path]] = [(p.name, p) for p in files]
    return _process_excel_sources(sources, deduplicate=deduplicate)


def load_from_uploaded_files(
    uploaded_files: Sequence[Any],
    deduplicate: bool = True,
) -> LoadedDataset:
    """Streamlit UploadedFile 목록 또는 (파일명, bytes) 시퀀스를 통합·검증합니다."""
    sources: list[tuple[str, bytes]] = []
    for f in uploaded_files:
        if isinstance(f, tuple) and len(f) == 2:
            name, payload = f
            sources.append((str(name), bytes(payload)))
        else:
            name = getattr(f, "name", "uploaded.xlsx")
            if hasattr(f, "getvalue"):
                payload = f.getvalue()
            else:
                f.seek(0)
                payload = f.read()
            sources.append((str(name), bytes(payload)))

    if not sources:
        return LoadedDataset(
            df=_empty_clean_df(),
            raw_preview_df=pd.DataFrame(columns=REQUIRED_COLUMNS),
        )
    return _process_excel_sources(sources, deduplicate=deduplicate)


def _empty_clean_df() -> pd.DataFrame:
    """빈 정상 데이터프레임의 표준 스키마를 반환합니다."""
    return pd.DataFrame(
        {
            "일자": pd.Series(dtype="datetime64[ns]"),
            "생산라인": pd.Series(dtype="string"),
            "품목": pd.Series(dtype="string"),
            "계획수량": pd.Series(dtype="float64"),
            "생산수량": pd.Series(dtype="float64"),
            "불량수량": pd.Series(dtype="float64"),
            "정지시간(분)": pd.Series(dtype="float64"),
            "양품수량": pd.Series(dtype="float64"),
            "원본파일": pd.Series(dtype="string"),
        }
    )


def _read_excel_payload(file_name: str, source: Path | bytes) -> tuple[pd.DataFrame, str]:
    """엑셀 파일에서 생산실적 시트(없으면 첫 번째 시트)를 DataFrame으로 읽습니다."""
    bio_or_path: Path | BytesIO = (
        BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    )
    wb = openpyxl.load_workbook(bio_or_path, read_only=True, data_only=True)
    try:
        sheet_names = wb.sheetnames
        if not sheet_names:
            raise ValueError("워크시트가 존재하지 않습니다.")
        target_sheet = "생산실적" if "생산실적" in sheet_names else sheet_names[0]
    finally:
        wb.close()

    read_target: Path | BytesIO = (
        BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    )
    df = pd.read_excel(read_target, sheet_name=target_sheet, engine="openpyxl")
    df.columns = [str(col).strip() for col in df.columns]
    return df, target_sheet


def _parse_date_value(val: Any) -> pd.Timestamp:
    """문자열, datetime, Excel 직렬 일자 등 다양한 날짜 표현을 Timestamp로 변환합니다."""
    if pd.isna(val):
        return pd.NaT
    if isinstance(val, pd.Timestamp):
        return val.normalize()
    if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
        return pd.Timestamp(val).normalize()
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        # Excel serial date check (rough plausible range 1900~2100)
        if 20000 <= float(val) <= 80000:
            converted = pd.to_datetime(val, unit="D", origin="1899-12-30", errors="coerce")
            return converted.normalize() if pd.notna(converted) else pd.NaT
        return pd.NaT

    text = str(val).strip()
    if not text:
        return pd.NaT
    normalized = text.replace(".", "-").replace("/", "-")
    parsed = pd.to_datetime(normalized, errors="coerce")
    if pd.isna(parsed):
        return pd.NaT
    return parsed.normalize()


def _is_missing_cell(val: Any) -> bool:
    """결측값(NaN, None, 공백 문자열) 여부를 판별합니다."""
    if pd.isna(val):
        return True
    if isinstance(val, str) and not val.strip():
        return True
    return False


def _process_excel_sources(
    sources: list[tuple[str, Path | bytes]],
    deduplicate: bool = True,
) -> LoadedDataset:
    """여러 엑셀 소스를 순회하며 스키마·행 검증, 통합 및 중복 검출을 수행합니다."""
    valid_frames: list[pd.DataFrame] = []
    preview_frames: list[pd.DataFrame] = []
    file_statuses: list[FileLoadStatus] = []
    issues: list[ValidationIssue] = []

    total_raw_rows = 0
    total_error_rows = 0

    for file_name, source in sources:
        if not file_name.lower().endswith(SUPPORTED_EXCEL_EXTENSIONS):
            msg = (
                f"지원하지 않는 파일 형식입니다({Path(file_name).suffix or '확장자 없음'}). "
                f".xlsx 또는 .xlsm 파일을 사용해 주세요."
            )
            file_statuses.append(
                FileLoadStatus(
                    file_name=file_name,
                    sheet_name="-",
                    status="오류",
                    message=msg,
                )
            )
            issues.append(
                ValidationIssue(
                    file_name=file_name,
                    row_number=None,
                    issue_type="지원하지 않는 파일 형식",
                    severity="오류",
                    detail=msg,
                )
            )
            continue

        try:
            raw_df, sheet_name = _read_excel_payload(file_name, source)
        except Exception as exc:
            msg = f"엑셀 파일을 읽을 수 없습니다. 파일이 손상되었거나 암호화되었을 수 있습니다. ({exc})"
            file_statuses.append(
                FileLoadStatus(
                    file_name=file_name,
                    sheet_name="-",
                    status="오류",
                    message=msg,
                )
            )
            issues.append(
                ValidationIssue(
                    file_name=file_name,
                    row_number=None,
                    issue_type="파일 읽기 오류",
                    severity="오류",
                    detail=msg,
                )
            )
            continue

        missing_cols = [col for col in REQUIRED_COLUMNS if col not in raw_df.columns]
        if missing_cols:
            msg = f"필수 열이 누락되었습니다: {', '.join(missing_cols)}"
            file_statuses.append(
                FileLoadStatus(
                    file_name=file_name,
                    sheet_name=sheet_name,
                    status="오류",
                    total_rows=len(raw_df),
                    message=msg,
                )
            )
            issues.append(
                ValidationIssue(
                    file_name=file_name,
                    row_number=None,
                    issue_type="필수 열 누락",
                    severity="오류",
                    detail=f"{msg} (현재 시트 '{sheet_name}' 열: {', '.join(map(str, raw_df.columns))})",
                )
            )
            continue

        # 완전히 비어 있는 빈 행 제거 전 원본 건수 파악(완전 공백 행은 무시하되 안내)
        sub_df = raw_df[REQUIRED_COLUMNS].copy()
        non_empty_mask = ~sub_df.apply(
            lambda r: all(_is_missing_cell(v) for v in r), axis=1
        )
        sub_df = sub_df.loc[non_empty_mask].copy()

        if sub_df.empty:
            msg = f"시트 '{sheet_name}'에 유효한 데이터 행이 없습니다."
            file_statuses.append(
                FileLoadStatus(
                    file_name=file_name,
                    sheet_name=sheet_name,
                    status="빈 파일",
                    total_rows=0,
                    message=msg,
                )
            )
            issues.append(
                ValidationIssue(
                    file_name=file_name,
                    row_number=None,
                    issue_type="데이터 없음",
                    severity="주의",
                    detail=msg,
                )
            )
            continue

        if sheet_name != "생산실적":
            issues.append(
                ValidationIssue(
                    file_name=file_name,
                    row_number=None,
                    issue_type="시트명 안내",
                    severity="주의",
                    detail=f"'생산실적' 시트가 없어 첫 번째 시트('{sheet_name}')를 기준으로 분석했습니다.",
                )
            )

        preview_copy = sub_df.copy()
        preview_copy.insert(0, "원본파일", file_name)
        preview_frames.append(preview_copy)

        file_raw_count = len(sub_df)
        total_raw_rows += file_raw_count
        file_valid_records: list[dict[str, Any]] = []
        file_error_count = 0

        for df_idx, row in sub_df.iterrows():
            excel_row_num = int(df_idx) + 2  # header is row 1
            row_errors: list[str] = []

            missing_fields = [
                col for col in REQUIRED_COLUMNS if _is_missing_cell(row[col])
            ]
            if missing_fields:
                row_errors.append(f"결측값({', '.join(missing_fields)})")

            parsed_date = _parse_date_value(row["일자"])
            if not _is_missing_cell(row["일자"]) and pd.isna(parsed_date):
                row_errors.append(f"일자 형식 오류('{row['일자']}')")

            parsed_nums: dict[str, float] = {}
            for num_col in NUMERIC_COLUMNS:
                raw_val = row[num_col]
                if _is_missing_cell(raw_val):
                    continue
                if isinstance(raw_val, bool):
                    row_errors.append(f"{num_col} 숫자 형식 오류('{raw_val}')")
                    continue
                converted = pd.to_numeric(raw_val, errors="coerce")
                if pd.isna(converted):
                    row_errors.append(f"{num_col} 숫자 형식 오류('{raw_val}')")
                else:
                    num_float = float(converted)
                    parsed_nums[num_col] = num_float
                    if num_float < 0:
                        row_errors.append(f"{num_col} 음수 값({num_float:g})")

            if (
                "생산수량" in parsed_nums
                and "불량수량" in parsed_nums
                and parsed_nums["불량수량"] > parsed_nums["생산수량"]
            ):
                row_errors.append(
                    f"불량수량({parsed_nums['불량수량']:g})이 생산수량({parsed_nums['생산수량']:g})보다 큼"
                )

            if row_errors:
                file_error_count += 1
                issue_type = "데이터 오류"
                if any("결측값" in e for e in row_errors):
                    issue_type = "결측값"
                elif any("불량수량" in e and "보다 큼" in e for e in row_errors):
                    issue_type = "비정상 수량(불량>생산)"
                elif any("음수" in e for e in row_errors):
                    issue_type = "비정상 수량(음수)"
                elif any("형식 오류" in e for e in row_errors):
                    issue_type = "데이터 유형 오류"

                issues.append(
                    ValidationIssue(
                        file_name=file_name,
                        row_number=excel_row_num,
                        issue_type=issue_type,
                        severity="오류",
                        detail="; ".join(row_errors),
                    )
                )
                continue

            line_val = str(row["생산라인"]).strip()
            item_val = str(row["품목"]).strip()
            plan_qty = parsed_nums["계획수량"]
            prod_qty = parsed_nums["생산수량"]
            defect_qty = parsed_nums["불량수량"]
            downtime_min = parsed_nums["정지시간(분)"]

            file_valid_records.append(
                {
                    "일자": parsed_date,
                    "생산라인": line_val,
                    "품목": item_val,
                    "계획수량": plan_qty,
                    "생산수량": prod_qty,
                    "불량수량": defect_qty,
                    "정지시간(분)": downtime_min,
                    "양품수량": prod_qty - defect_qty,
                    "원본파일": file_name,
                    "_원본행번호": excel_row_num,
                }
            )

        total_error_rows += file_error_count
        if file_valid_records:
            valid_frames.append(pd.DataFrame(file_valid_records))

        if file_error_count == 0:
            file_status = "성공"
            msg = f"정상 적재 완료 ({len(file_valid_records)}건)"
        elif file_valid_records:
            file_status = "부분 성공"
            msg = (
                f"정상 {len(file_valid_records)}건 적재, "
                f"오류 {file_error_count}건 제외 (상세 내역 확인 필요)"
            )
        else:
            file_status = "오류"
            msg = f"전체 {file_error_count}건에서 데이터 오류가 발견되어 적재된 행이 없습니다."

        file_statuses.append(
            FileLoadStatus(
                file_name=file_name,
                sheet_name=sheet_name,
                status=file_status,
                total_rows=file_raw_count,
                valid_rows=len(file_valid_records),
                error_rows=file_error_count,
                message=msg,
            )
        )

    raw_preview_df = (
        pd.concat(preview_frames, ignore_index=True)
        if preview_frames
        else pd.DataFrame(columns=["원본파일", *REQUIRED_COLUMNS])
    )

    if not valid_frames:
        return LoadedDataset(
            df=_empty_clean_df(),
            raw_preview_df=raw_preview_df,
            file_statuses=file_statuses,
            issues=issues,
            total_raw_rows=total_raw_rows,
            valid_rows=0,
            error_rows=total_error_rows,
            duplicate_removed_count=0,
        )

    combined = pd.concat(valid_frames, ignore_index=True)

    # 1) 완전 중복 행 검출 (7개 필수 열 값이 모두 동일한 경우)
    dup_mask = combined.duplicated(subset=REQUIRED_COLUMNS, keep="first")
    dup_count = int(dup_mask.sum())
    if dup_count > 0:
        dup_rows = combined.loc[dup_mask]
        for _, drow in dup_rows.iterrows():
            issues.append(
                ValidationIssue(
                    file_name=str(drow["원본파일"]),
                    row_number=int(drow["_원본행번호"]),
                    issue_type="중복 데이터(완전 일치)",
                    severity="주의",
                    detail=(
                        f"동일 레코드 중복: {drow['일자'].strftime('%Y-%m-%d')} / "
                        f"{drow['생산라인']} / {drow['품목']} "
                        f"(계획 {drow['계획수량']:g}, 생산 {drow['생산수량']:g})"
                        + (" -> 자동 제거됨" if deduplicate else " -> 유지됨(제거 비활성)")
                    ),
                )
            )
        if deduplicate:
            # 파일별 중복 제거 건수 반영
            removed_by_file = dup_rows["원본파일"].value_counts().to_dict()
            for fs in file_statuses:
                removed = int(removed_by_file.get(fs.file_name, 0))
                if removed > 0:
                    fs.duplicate_rows = removed
                    fs.valid_rows -= removed
                    fs.message = f"{fs.message} / 중복 {removed}건 제거"
            combined = combined.loc[~dup_mask].copy()

    # 2) 동일 키(일자 + 생산라인 + 품목) 중복 여부 추가 점검 (수량이 다른 분할 입력 등)
    key_dup_mask = combined.duplicated(subset=["일자", "생산라인", "품목"], keep=False)
    if key_dup_mask.any():
        key_groups = (
            combined.loc[key_dup_mask]
            .groupby(["일자", "생산라인", "품목"], as_index=False)
            .size()
        )
        for _, krow in key_groups.iterrows():
            issues.append(
                ValidationIssue(
                    file_name="통합 데이터",
                    row_number=None,
                    issue_type="동일 키 중복 의심",
                    severity="주의",
                    detail=(
                        f"{krow['일자'].strftime('%Y-%m-%d')} / {krow['생산라인']} / {krow['품목']} "
                        f"조합이 {int(krow['size'])}건 존재합니다(교대 분할 또는 중복 입력 여부 확인 필요)."
                    ),
                )
            )

    combined = combined.drop(columns=["_원본행번호"]).sort_values(
        by=["일자", "생산라인", "품목"], kind="mergesort"
    ).reset_index(drop=True)

    return LoadedDataset(
        df=combined,
        raw_preview_df=raw_preview_df,
        file_statuses=file_statuses,
        issues=issues,
        total_raw_rows=total_raw_rows,
        valid_rows=len(combined),
        error_rows=total_error_rows,
        duplicate_removed_count=dup_count if deduplicate else 0,
    )
