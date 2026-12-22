# -*- coding: utf-8 -*-
"""The IFC-SG check report as worksheets for Snippets.schedule_data.write_xlsx.
Pure Python, no Excel needed. Test: lite_guard/test_ifcsg_report.py.
"""
import datetime

STATUS_FILL = {"pass": "C8E6C9", "fail": "FFCDD2", "warning": "FFECB3", "no_elements": "E0E0E0",
               "unsupported": "E0E0E0"}
SAMPLE_IDS = 20


def report_sheets(config, results, project_name, now=None):
    """Summary, Detailed Results and Failed Parameters; `results` = CheckResult rows."""
    def count(status):
        return sum(1 for r in results if r.status == status)

    now = now or datetime.datetime.now()
    summary = [["Project", project_name or "N/A"], ["Config", config.name],
               ["Source", config.source], ["Date", now.strftime("%Y-%m-%d %H:%M:%S")],
               ["Total Checks", len(results)], ["Passed", count("pass")],
               ["Failed (all missing)", count("fail")], ["Warning (partial)", count("warning")],
               ["No Elements", count("no_elements") + count("unsupported")]]
    detail = [[r.discipline, r.category, r.param_name, r.status.upper(), r.total_elements,
               r.missing_count, ", ".join(str(eid) for eid in r.element_ids[:SAMPLE_IDS])]
              for r in results]
    failed = [[r.discipline, r.category, r.param_name, r.missing_count, r.total_elements]
              for r in results if r.status in ("fail", "warning")]
    return [
        {"name": "Summary", "headers": ["IFC-SG PARAMETER CHECK REPORT", ""], "rows": summary},
        {"name": "Detailed Results",
         "headers": ["Discipline", "Category", "Parameter", "Status", "Total Elements",
                     "Missing Count", "Element IDs (sample)"],
         "rows": detail,
         "fills": {(i, 3): STATUS_FILL[r.status] for i, r in enumerate(results)
                   if r.status in STATUS_FILL}},
        {"name": "Failed Parameters",
         "headers": ["Discipline", "Category", "Parameter", "Missing Count", "Total Elements"],
         "rows": failed or [["All parameters passed!"]]},
    ]
