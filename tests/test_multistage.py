from io import BytesIO
import unittest

from openpyxl import Workbook, load_workbook

from templyfier.core import TemplyfierError
from templyfier.smart import (
    audit_input_plan,
    build_smart_toplines,
    inspect_smart_package,
    proposal_to_row,
)


def _multistage_export() -> bytes:
    workbook = Workbook()
    workbook.remove(workbook.active)
    stages = (
        ("NEAT", "N", "Q-01-NEAT-Overall fragrance liking", 6.2, 6.6),
        ("WET", "W", "Q-02-WET-Overall fragrance liking", 5.8, 6.1),
    )
    for index, (stage, suffix, question, benchmark, candidate) in enumerate(stages, 1):
        sheet = workbook.create_sheet(f"Table_{index} 2_TAILED")
        sheet["A1"] = f"Stage: {stage}"
        sheet["A2"] = "Search: TOTAL"
        sheet["A5"], sheet["B5"] = "Variable", "Metric"
        sheet["C3"], sheet["D3"] = "Benchmark", "Candidate"
        sheet["C4"], sheet["D4"] = f"100 - B1{suffix}", f"100 - C1{suffix}"
        sheet["C5"], sheet["D5"] = "A", "B"
        metrics = (
            ("Mean", benchmark, candidate),
            ("Top Box", 0.20, 0.30),
            ("Top 2 Boxes", 0.50, 0.65),
            ("Bottom 2 Boxes", 0.12, 0.08),
        )
        for row, (metric, left, right) in enumerate(metrics, 6):
            sheet.cell(row, 1, question)
            sheet.cell(row, 2, metric)
            sheet.cell(row, 3, left)
            sheet.cell(row, 4, right)
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


class MultiStageTests(unittest.TestCase):
    def test_source_order_and_manual_override_reach_excel(self):
        source = load_workbook(BytesIO(_multistage_export()))
        source.remove(source.worksheets[1])
        sheet = source.active
        sheet["A1"] = "Stage: WET"
        for row in range(6, 10):
            sheet.cell(row, 1, "Q-20-WET-Friendly fragrance")
        sheet.append(["Q-02-WET-Overall fragrance liking", "Mean", 4.0, 4.5])
        buffer = BytesIO()
        source.save(buffer)
        files = [("DataViz_CLT.xlsx", buffer.getvalue())]
        questions = inspect_smart_package(files).questions
        self.assertEqual([q.question_id for q in questions], [
            "Q-20-WET-Friendly fragrance",
            "Q-02-WET-Overall fragrance liking",
        ])
        rows = [proposal_to_row(question) for question in questions]

        def exported_labels():
            output, _ = build_smart_toplines(
                files, rows, split_names=["TOTAL"], benchmark_positions=(0,),
                standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
                include_sections=False, include_screeners=False,
            )
            sheet = load_workbook(BytesIO(output)).active
            return [str(cell.value).lower() for cell in sheet["A"]]

        def positions(labels):
            return tuple(next(i for i, label in enumerate(labels) if title in label)
                         for title in ("friendly fragrance", "overall fragrance liking"))

        first, second = positions(exported_labels())
        self.assertLess(first, second)
        rows[0]["Order"], rows[1]["Order"] = rows[1]["Order"], rows[0]["Order"]
        first, second = positions(exported_labels())
        self.assertGreater(first, second)

    def test_consolidated_hut_stage_sheets_get_unique_output_names(self):
        workbook = load_workbook(BytesIO(_multistage_export()))
        for sheet in workbook.worksheets:
            sheet['C4'], sheet['D4'] = '100 - B1', '100 - C1'
        buffer = BytesIO(); workbook.save(buffer)
        files = [('DataViz_HUT_NEAT_WET.xlsx', buffer.getvalue())]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        output, _ = build_smart_toplines(
            files, rows, split_names=['TOTAL'], benchmark_positions=(0,),
            standard_metrics=('Mean', 'Top Box', 'Top 2 Boxes', 'Bottom 2 Boxes'),
            benchmark_sheet_mode='benchmark_columns', include_screeners=False,
        )
        names = load_workbook(BytesIO(output), data_only=False).sheetnames
        self.assertEqual(len(names), 2)
        self.assertEqual(len(set(names)), 2)
        self.assertTrue(any('NEAT' in name for name in names))
        self.assertTrue(any('WET' in name for name in names))

    def test_all_stage_questions_are_detected_and_written(self):
        source = _multistage_export()
        files = [("DataViz_CLT_NEAT_WET.xlsx", source)]

        info = inspect_smart_package(files)
        self.assertEqual(set(info.stages), {"NEAT", "WET"})
        self.assertEqual(
            {question.question_id for question in info.questions},
            {
                "Q-01-NEAT-Overall fragrance liking",
                "Q-02-WET-Overall fragrance liking",
            },
        )
        self.assertEqual(
            {question.question_id: question.stages for question in info.questions},
            {
                "Q-01-NEAT-Overall fragrance liking": ("NEAT",),
                "Q-02-WET-Overall fragrance liking": ("WET",),
            },
        )

        rows = [proposal_to_row(question) for question in info.questions]
        output, report = build_smart_toplines(
            files,
            rows,
            split_names=["TOTAL"],
            benchmark_positions=(0,),
            standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
        )
        workbook = load_workbook(BytesIO(output), data_only=False)
        self.assertEqual(len(workbook.sheetnames), 2)
        neat = next(workbook[name] for name in workbook.sheetnames if name.startswith("NEAT"))
        wet = next(workbook[name] for name in workbook.sheetnames if name.startswith("WET"))
        neat_values = {cell.value for row in neat.iter_rows() for cell in row if cell.value}
        wet_values = {cell.value for row in wet.iter_rows() for cell in row if cell.value}
        self.assertTrue(any(str(value).endswith("Overall fragrance liking") for value in neat_values))
        self.assertTrue(any(str(value).endswith("Overall fragrance liking") for value in wet_values))
        self.assertEqual(report["data_rows_written"], 8)

    def test_unknown_source_stage_is_preserved_for_manual_review(self):
        workbook = load_workbook(BytesIO(_multistage_export()))
        workbook.remove(workbook["Table_2 2_TAILED"])
        sheet = workbook["Table_1 2_TAILED"]
        sheet["A1"] = "Stage: PRE-WASH"
        for row in range(6, 10):
            sheet.cell(row, 1, "Q-01-Overall fragrance liking")
        buffer = BytesIO()
        workbook.save(buffer)

        info = inspect_smart_package([("DataViz_CLT_PRE_WASH.xlsx", buffer.getvalue())])
        self.assertEqual(info.stages, ("PRE-WASH",))
        self.assertEqual(info.questions[0].stages, ("PRE-WASH",))
        self.assertEqual(proposal_to_row(info.questions[0])["Stage"], "PRE-WASH")

    def test_unassigned_stage_never_drops_the_question(self):
        workbook = load_workbook(BytesIO(_multistage_export()))
        workbook.remove(workbook["Table_2 2_TAILED"])
        sheet = workbook["Table_1 2_TAILED"]
        sheet["A1"] = None
        for row in range(6, 10):
            sheet.cell(row, 1, "Q-01-Overall fragrance liking")
        buffer = BytesIO()
        workbook.save(buffer)
        files = [("DataViz_CLT_UNKNOWN_STAGE.xlsx", buffer.getvalue())]

        info = inspect_smart_package(files)
        self.assertEqual(len(info.questions), 1)
        question_row = proposal_to_row(info.questions[0])
        self.assertEqual(question_row["Stage"], "Unassigned")
        output, report = build_smart_toplines(
            files,
            [question_row],
            split_names=["TOTAL"],
            benchmark_positions=(0,),
            standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
        )
        self.assertTrue(output)
        self.assertEqual(report["data_rows_written"], 4)

    def test_selected_question_cannot_disappear_silently(self):
        source = _multistage_export()
        files = [("DataViz_CLT_NEAT_WET.xlsx", source)]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        missing = dict(rows[0])
        missing["Question ID"] = "Q-99-MISSING"
        missing["Display label"] = "Missing safety-check example"
        missing["Stage"] = "WET"
        rows.append(missing)

        with self.assertRaisesRegex(TemplyfierError, "Safety check stopped the export"):
            build_smart_toplines(
                files,
                rows,
                split_names=["TOTAL"],
                benchmark_positions=(0,),
                standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
            )

    def test_selected_metric_cannot_disappear_silently(self):
        workbook = load_workbook(BytesIO(_multistage_export()))
        wet = workbook["Table_2 2_TAILED"]
        wet.cell(9, 3).value = None
        wet.cell(9, 4).value = None
        buffer = BytesIO()
        workbook.save(buffer)
        files = [("DataViz_CLT_NEAT_WET.xlsx", buffer.getvalue())]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        wet_row = next(row for row in rows if row["Stage"] == "WET")
        wet_row["Selected metrics"] = ["Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"]

        with self.assertRaisesRegex(TemplyfierError, "missing metrics: Bottom 2 Boxes"):
            build_smart_toplines(
                files,
                rows,
                split_names=["TOTAL"],
                benchmark_positions=(0,),
                standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
            )

    def test_manual_stage_name_never_hides_existing_source_question(self):
        source = _multistage_export()
        files = [("DataViz_CLT_NEAT_WET.xlsx", source)]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        wet_row = next(row for row in rows if row["Stage"] == "WET")
        wet_row["Stage"] = "CUSTOM TOUCHPOINT"

        output, _ = build_smart_toplines(
            files,
            rows,
            split_names=["TOTAL"],
            benchmark_positions=(0,),
            standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
        )
        workbook = load_workbook(BytesIO(output), data_only=False)
        wet = next(workbook[name] for name in workbook.sheetnames if name.startswith("WET"))
        values = {cell.value for row in wet.iter_rows() for cell in row if cell.value}
        self.assertTrue(any(str(value).endswith("Overall fragrance liking") for value in values))

    def test_wet_and_damp_wet_are_safe_stage_aliases(self):
        source = _multistage_export()
        files = [("DataViz_CLT_NEAT_WET.xlsx", source)]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        wet_row = next(row for row in rows if row["Stage"] == "WET")
        wet_row["Stage"] = "DAMP WET"
        output, report = build_smart_toplines(
            files,
            rows,
            split_names=["TOTAL"],
            benchmark_positions=(0,),
            standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
        )
        self.assertTrue(output)
        self.assertEqual(report["data_rows_written"], 8)


    @staticmethod
    def _separate_stage_export(stage, question_id):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Table_1 2_TAILED"
        sheet["A1"] = f"Stage: {stage}"
        sheet["A2"] = "Search: TOTAL"
        sheet["A5"], sheet["B5"] = "Variable", "Metric"
        sheet["C3"], sheet["D3"] = "Benchmark", "Candidate"
        sheet["C4"], sheet["D4"] = "50 - N1D", "50 - P2H"
        sheet["C5"], sheet["D5"], sheet["E5"] = "A", "B", "N1D"
        for row, metric, benchmark, candidate in (
            (8, "Mean", 5.0, 5.4),
            (9, "Top Box", 0.2, 0.3),
            (10, "Top 2 Boxes", 0.5, 0.6),
            (11, "Bottom 2 Boxes", 0.1, 0.1),
        ):
            sheet.cell(row, 1).value = question_id
            sheet.cell(row, 2).value = metric
            sheet.cell(row, 3).value = benchmark
            sheet.cell(row, 4).value = candidate
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()

    def test_separate_wet_and_neat_files_share_one_total_sheet(self):
        files = [
            ("wet.xlsx", self._separate_stage_export("WET", "Q-1-WET overall liking")),
            ("neat.xlsx", self._separate_stage_export("NEAT", "Q-2-NEAT overall liking")),
        ]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        audit = audit_input_plan(
            info, ["TOTAL", "TOTAL"], (0,), test_type="Monadic", automatic_exports=True
        )
        self.assertTrue(audit["ready"])
        self.assertEqual(audit["rows"][0]["Status"], "Ready - stages combined")

        output, report = build_smart_toplines(
            files,
            rows,
            split_names=["TOTAL", "TOTAL"],
            benchmark_positions=(0,),
            standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
            include_screeners=False,
            test_type="Monadic",
            benchmark_sheet_mode="auto_exports",
        )
        workbook = load_workbook(BytesIO(output), data_only=False)
        self.assertEqual(len(workbook.sheetnames), 1)
        self.assertTrue(workbook.sheetnames[0].startswith("TOTAL"))
        total = workbook[workbook.sheetnames[0]]
        labels = [
            total.cell(row, 1).value
            for row in range(1, total.max_row + 1)
        ]
        self.assertTrue(any("WET" in str(label) for label in labels))
        self.assertTrue(any("NEAT" in str(label) for label in labels))
        self.assertEqual(report["missing_benchmark_exports"], [])


    def test_wet_and_damp_wet_files_remain_a_true_duplicate(self):
        files = [
            ("wet.xlsx", self._separate_stage_export("WET", "Q-1-WET overall liking")),
            ("damp_wet.xlsx", self._separate_stage_export("DAMP WET", "Q-2-WET intensity")),
        ]
        info = inspect_smart_package(files)
        rows = [proposal_to_row(question) for question in info.questions]
        audit = audit_input_plan(
            info, ["TOTAL", "TOTAL"], (0,), test_type="Monadic", automatic_exports=True
        )
        self.assertFalse(audit["ready"])
        self.assertEqual(audit["rows"][0]["Status"], "Duplicate")
        with self.assertRaisesRegex(TemplyfierError, "Plusieurs exports correspondent"):
            build_smart_toplines(
                files,
                rows,
                split_names=["TOTAL", "TOTAL"],
                benchmark_positions=(0,),
                standard_metrics=("Mean", "Top Box", "Top 2 Boxes", "Bottom 2 Boxes"),
                include_screeners=False,
                test_type="Monadic",
                benchmark_sheet_mode="auto_exports",
            )


if __name__ == "__main__":
    unittest.main()

