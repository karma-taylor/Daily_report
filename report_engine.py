from dataclasses import dataclass

from datetime import date, timedelta

from pathlib import Path

from typing import Dict, List





@dataclass

class ReportResult:

    success: bool

    outputs: List[Path]

    message: str = ""

    details: Dict[str, str] | None = None





def run_daily_report(base_dir: Path, template_day: date, only_b: bool = False) -> ReportResult:

    """

    统一引擎入口（当前先复用稳定的 daily_report_mvp 主流程）。

    后续可把核心逻辑逐步迁移到本文件，实现彻底解耦。

    """

    import daily_report_mvp as mvp



    run_day = template_day + timedelta(days=1)

    run_dir = mvp.find_day_dir(base_dir, run_day)

    prev_dir = mvp.find_day_dir(base_dir, template_day)

    run_dir.mkdir(parents=True, exist_ok=True)



    mvp.BASE_DIR = Path(base_dir)

    mvp.RUN_DAY = run_day

    mvp.PREV_DAY = template_day

    mvp.RUN_DIR = run_dir

    mvp.PREV_DIR = prev_dir

    mvp.A_SHEET_CANDIDATES = [run_day.strftime("%m.%d"), f"{run_day.month}.{run_day.day}"]



    mvp.A_PATH = mvp.pick_existing_path([

        mvp.find_a_month_file(run_dir, run_day) or (run_dir / "__missing__.xlsx"),

        run_dir / f"营地维护日报日报{run_day.strftime('%Y%m')}.xlsx",

        run_dir / "A.xlsx",

    ])

    mvp.B_PATH = mvp.pick_existing_path([

        mvp.find_source_file_by_date(prev_dir, template_day, "B") or (prev_dir / "__missing__.xlsx"),

        prev_dir / f"{template_day.strftime('%Y%m%d')}PCH Maintenance Daily Report.xlsx",

        prev_dir / "B.xlsx",

    ])

    mvp.C_PATH = mvp.pick_existing_path([

        mvp.find_source_file_by_date(prev_dir, template_day, "C") or (prev_dir / "__missing__.xlsx"),

        prev_dir / f"{template_day.strftime('%B')} month daily Maintenance Record from {template_day.strftime('%m.%d')}.xlsx",

        prev_dir / "C.xlsx",

    ])

    mvp.D_PATH = mvp.pick_existing_path([

        mvp.find_source_file_by_date(prev_dir, template_day, "D") or (prev_dir / "__missing__.xlsx"),

        prev_dir / f"{template_day.strftime('%Y%m%d')}Maintenance Material Record（CS1412-1435）.xlsx",

        prev_dir / f"{template_day.strftime('%Y%m%d')}Maintenance Material Record(CS1412-1435).xlsx",

        prev_dir / "D.xlsx",

    ])



    mvp.OUT_DIR = run_dir

    mvp.OUT_B_PATH = run_dir / f"{run_day.strftime('%Y%m%d')}PCH Maintenance Daily Report.xlsx"

    mvp.OUT_C_PATH = run_dir / f"{run_day.strftime('%B')} month daily Maintenance Record from {run_day.strftime('%m.%d')}.xlsx"

    mvp.OUT_D_PATH = run_dir / f"{run_day.strftime('%Y%m%d')}Maintenance Material Record（CS1412-1435）.xlsx"

    mvp.EXC_PATH = run_dir / f"Exceptions_{run_day.strftime('%Y%m%d')}.xlsx"

    mvp.C_DAILY_SHEET_NAME = run_day.strftime("%m.%d")

    mvp.ONLY_OUTPUT_B = bool(only_b)



    mvp.main()

    outputs = [mvp.OUT_B_PATH, mvp.OUT_C_PATH, mvp.OUT_D_PATH, mvp.EXC_PATH]

    details = {

        "template_day": template_day.isoformat(),

        "target_day": run_day.isoformat(),

        "run_dir": str(run_dir),

        "prev_dir": str(prev_dir),

        "A_PATH": str(mvp.A_PATH),

        "B_PATH": str(mvp.B_PATH),

        "C_PATH": str(mvp.C_PATH),

        "D_PATH": str(mvp.D_PATH),

    }

    return ReportResult(success=True, outputs=outputs, message="done", details=details)

