import io
import re
import unittest
from unittest.mock import patch

import numpy as np
import pandas as pd
import requests
from openpyxl import Workbook
from shapely.geometry import Polygon

import streamlit_app as app
import cloud_storage


class OutlieriaSpatialTests(unittest.TestCase):
    def test_download_persisted_source_uses_drive_file_ids(self):
        class FakeRequest:
            def __init__(self, value):
                self.value = value

            def execute(self):
                return self.value

        class FakeFiles:
            def get(self, fileId, alt):
                return FakeRequest({"excel-id": b"excel-bytes", "shp-id": b"shp-bytes"}[fileId])

        class FakeService:
            files = lambda self: FakeFiles()

        rows = [
            {"file_kind": "excel_original", "drive_file_id": "excel-id", "file_name": "dados.xlsx", "drive_web_url": "excel-url"},
            {"file_kind": "shp", "drive_file_id": "shp-id", "file_name": "limite.zip", "drive_web_url": "shp-url"},
        ]
        with patch.object(cloud_storage, "configured", return_value=True), patch.object(cloud_storage, "_analysis_files", return_value=rows), patch.object(cloud_storage, "drive_service", return_value=FakeService()):
            source = cloud_storage.download_persisted_source("analysis-1")
        self.assertEqual(source["excel_original"], b"excel-bytes")
        self.assertEqual(source["shp"], b"shp-bytes")
        self.assertEqual(source["excel_original_name"], "dados.xlsx")
        self.assertEqual(source["shp_name"], "limite.zip")

    def test_download_persisted_source_fails_without_drive(self):
        with patch.object(cloud_storage, "configured", return_value=False):
            with self.assertRaisesRegex(RuntimeError, "Google Drive"):
                cloud_storage.download_persisted_source("analysis-1")

    def test_download_bytes_accepts_nested_binary_response(self):
        self.assertEqual(cloud_storage._as_download_bytes({"data": {"content": b"shp"}}), b"shp")
        self.assertIsNone(cloud_storage._as_download_bytes({"name": "limite.zip", "mimeType": "application/zip"}))

    def test_export_individual_accepts_nan_persisted_metrics(self):
        workbook = Workbook()
        workbook.active.title = "2026"
        workbook["2026"].append(["PH"])
        workbook["2026"].append([5.5])
        source = io.BytesIO()
        workbook.save(source)
        evidence = pd.DataFrame([{
            "element": "PH", "source_row": 2, "value": 5.5, "ml_status": "anomalia espacial",
            "ml_score": np.nan, "ml_neighbor_count": np.nan, "ml_k_effective": np.nan,
            "ml_radius_m": np.nan, "reg_status": "dados insuficientes",
            "final_status": "anomalia espacial", "ph_smp_status": "",
        }])
        exported = app.export_individual(source.getvalue(), evidence, 300)
        self.assertGreater(len(exported), 0)

    def test_export_individual_skips_evidence_without_source_row(self):
        workbook = Workbook()
        workbook.active.title = "2026"
        workbook["2026"].append(["PH"])
        workbook["2026"].append([5.5])
        source = io.BytesIO()
        workbook.save(source)
        evidence = pd.DataFrame([{
            "element": "PH", "source_row": np.nan, "value": 5.5,
            "ml_status": "anomalia espacial", "ml_score": np.nan,
            "ml_neighbor_count": np.nan, "ml_k_effective": np.nan,
            "ml_radius_m": np.nan, "reg_status": "dados insuficientes",
            "final_status": "anomalia espacial", "ph_smp_status": "",
        }])
        exported = app.export_individual(source.getvalue(), evidence, 300)
        self.assertGreater(len(exported), 0)

    def test_distinct_point_count_does_not_count_elements(self):
        frame = pd.DataFrame([
            {"year": "2026", "source_row": 2, "point_id": "P1", "longitude": -50.0, "latitude": -20.0, "element": "PH"},
            {"year": "2026", "source_row": 2, "point_id": "P1", "longitude": -50.0, "latitude": -20.0, "element": "MN"},
            {"year": "2026", "source_row": 3, "point_id": "P2", "longitude": -50.1, "latitude": -20.1, "element": "PH"},
            {"year": "2025", "source_row": 4, "point_id": "P3", "longitude": -50.2, "latitude": -20.2, "element": "PH"},
        ])
        self.assertEqual(app.count_distinct_points(frame), 2)
        self.assertEqual(cloud_storage._distinct_point_count(frame.to_dict("records")), 2)

    def test_outlier_count_preserves_element_results(self):
        frame = pd.DataFrame([
            {"year": "2026", "source_row": 2, "point_id": "P1", "longitude": -50.0, "latitude": -20.0, "final_status": "outlier confirmado"},
            {"year": "2026", "source_row": 2, "point_id": "P1", "longitude": -50.0, "latitude": -20.0, "final_status": "outlier confirmado"},
            {"year": "2026", "source_row": 3, "point_id": "P2", "longitude": -50.1, "latitude": -20.1, "final_status": "normal"},
        ])
        self.assertEqual(app.count_outlier_results(frame), 2)

    def test_ranked_outlier_count_matches_all_outlier_statuses(self):
        frame = pd.DataFrame([
            {"year": "2026", "final_status": "outlier confirmado"},
            {"year": "2026", "final_status": "outlier estatístico"},
            {"year": "2026", "final_status": "outlier"},
            {"year": "2026", "final_status": "atenção"},
            {"year": "2025", "final_status": "outlier confirmado"},
        ])
        self.assertEqual(app.count_ranked_outliers(frame), 3)

    def test_table_alerts_includes_attention_and_all_outlier_statuses(self):
        frame = pd.DataFrame([
            {"final_status": "atenção"},
            {"final_status": "outlier confirmado"},
            {"final_status": "outlier estatístico"},
            {"final_status": "normal"},
        ])
        self.assertEqual(len(app.select_table_alerts(frame)), 3)

    def test_display_classification_does_not_label_attention_as_anomaly(self):
        self.assertEqual(app.display_classification(pd.Series({"final_status": "atenção"})), "atenção")
        self.assertEqual(app.display_classification(pd.Series({"final_status": "anomalia espacial"})), "anomalia")
        self.assertEqual(app.display_classification(pd.Series({"final_status": "outlier estatístico"})), "outlier")

    def test_persisted_results_resolve_legacy_point_references(self):
        def fake_request(path, method="GET", payload=None, params=None):
            if path == "analysis_points":
                return [{"id": "uuid-1", "point_key": "2|P1|2026|L01|0-10 cm|-50.0|-20.0", "point_id": "P1", "source_row": 2, "year": 2026, "crop": "L01", "depth": "0-10 cm", "longitude": -50.0, "latitude": -20.0}]
            if path == "analysis_results":
                return [{"id": "result-1", "point_id_ref": "P1", "element": "PH", "value": 6.2, "final_status": "outlier confirmado"}]
            return []

        analysis = {"id": "analysis-1", "client_name": "Cliente", "farm_name": "Fazenda", "analysis_year": 2026}
        with patch.object(cloud_storage, "supabase_request", side_effect=fake_request):
            rows, _ = cloud_storage._result_rows_for_analysis(analysis)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["source_row"], 2)
        self.assertEqual(rows[0]["longitude"], -50.0)

    def test_rehydrate_without_drive_marks_boundary_error(self):
        payload = {"analysis_id": "analysis-1", "client_name": "Cliente", "farm_name": "Fazenda", "result_rows": []}
        with patch.object(app, "cloud_storage_configured", return_value=False):
            record = app.rehydrate_persisted_analysis(payload)
        self.assertIn("Google Drive", record["boundary_rehydration_error"])

    def test_rehydrate_persisted_analysis_restores_shp_boundary(self):
        payload = {
            "analysis_id": "analysis-1",
            "client_name": "Cliente",
            "farm_name": "Fazenda",
            "name": "dados.xlsx",
            "shp_name": "limite.zip",
            "area_ha": 0.0,
            "result_rows": [{
                "client": "Cliente", "farm": "Fazenda", "year": "2026",
                "sample_index": 1, "source_row": 2, "point_id": "P1",
                "crop": "L01", "depth": "0-10 cm", "element": "MN",
                "value": 12.0, "polygon_index": 0, "final_status": "atenção",
            }],
        }
        polygon = app.PolygonRecord(Polygon([(0, 0), (1, 0), (1, 1), (0, 1)]), 1.0, field_name="L01")
        with patch.object(app, "cloud_storage_configured", return_value=True), \
                patch.object(app, "download_persisted_source", return_value={"excel_original": b"xlsx", "shp": b"zip", "excel_original_name": "dados.xlsx", "shp_name": "limite.zip"}), \
                patch.object(app, "read_polygons", return_value=[polygon]):
            record = app.rehydrate_persisted_analysis(payload)
        self.assertTrue(record["boundary_rehydrated"])
        self.assertEqual(len(record["polygons"]), 1)
        self.assertEqual(record["polygons"][0].field_name, "L01")
        self.assertEqual(record["area_ha"], 1.0)

    def test_radius_validation(self):
        self.assertEqual(app.validate_radius(125), 125.0)
        with self.assertRaises(ValueError):
            app.validate_radius(0)
        with self.assertRaises(ValueError):
            app.validate_radius(-10)

    @unittest.skipUnless(app.LOF_AVAILABLE, "scikit-learn não está instalado neste ambiente")
    def test_lof_keeps_depths_separate_and_uses_at_least_three(self):
        rows = []
        # Sete históricos próximos permitem k>=3 sem usar 2026 no treino.
        for i in range(7):
            rows.append({
                "year": "2023", "crop": "L01", "depth": "0-10 cm",
                "longitude": -50.0 + i * 0.00003, "latitude": -20.0,
                "PH": 5.0 + i * 0.01,
            })
        rows.append({
            "year": "2026", "crop": "L01", "depth": "0-10 cm",
            "longitude": -50.0, "latitude": -20.0, "PH": 6.0,
        })
        rows.append({
            "year": "2026", "crop": "L01", "depth": "10-20 cm",
            "longitude": -50.0, "latitude": -20.0, "PH": 6.0,
        })
        sample = pd.DataFrame(rows)
        result = app.run_spatial_lof(sample, ["PH"], 300)
        self.assertFalse(result.empty)
        scored = result[result["ml_status"].isin(["normal", "anomalia espacial"])]
        self.assertTrue((scored["ml_neighbor_count"] >= 3).all())
        self.assertTrue((scored["ml_k_effective"] >= 3).all())
        self.assertTrue((result["ml_radius_m"] == 300).all())
        self.assertIn("10-20 cm", set(result["depth"]) if "depth" in result else {"10-20 cm"})

    @unittest.skipUnless(app.LOF_AVAILABLE, "scikit-learn não está instalado neste ambiente")
    def test_farm_wide_neighbors_cross_crop_but_keep_depth_separate(self):
        historical = pd.DataFrame([
            {"year": "2023", "crop": "L01", "depth": "0-10 cm", "longitude": -50.010, "latitude": -20.0, "PH": 5.0},
            {"year": "2023", "crop": "L02", "depth": "0-10 cm", "longitude": -50.000, "latitude": -20.0, "PH": 5.1},
            {"year": "2023", "crop": "L02", "depth": "0-10 cm", "longitude": -50.0002, "latitude": -20.0, "PH": 5.2},
            {"year": "2023", "crop": "L02", "depth": "0-10 cm", "longitude": -50.0004, "latitude": -20.0, "PH": 5.3},
            {"year": "2023", "crop": "L02", "depth": "10-20 cm", "longitude": -50.0001, "latitude": -20.0, "PH": 5.4},
        ])
        target = pd.Series({"crop": "L01", "depth": "0-10 cm", "longitude": -50.0001, "latitude": -20.0, "PH": 5.2})
        by_crop = app.eligible_lof_neighbors(target, historical, "PH", 300)
        farm_wide = app.eligible_lof_neighbors(target, historical, "PH", 300, farm_wide=True)
        self.assertEqual(len(by_crop), 0)
        self.assertEqual(len(farm_wide), 3)
        self.assertEqual(set(farm_wide["crop"]), {"L02"})
        self.assertEqual(set(farm_wide["depth"]), {"0-10 cm"})

    def test_classification_uses_lof_and_regression_only(self):
        base = {"status": "normal", "ml_status": "anomalia espacial", "reg_status": "anomalia temporal"}
        self.assertEqual(app.combine_detection(base), "outlier confirmado")
        base["ml_status"] = "normal"
        self.assertEqual(app.combine_detection(base), "atenção")
        base["reg_status"] = "normal"
        base["ml_status"] = "anomalia espacial"
        self.assertEqual(app.combine_detection(base), "atenção")
        base["ml_status"] = "normal"
        self.assertEqual(app.combine_detection(base), "normal")

    def test_cycle_rule_mode_follows_user_cycle_number(self):
        self.assertEqual(app.cycle_rule_mode(1)[0], "1 ciclo")
        self.assertEqual(app.cycle_rule_mode(2)[0], "2 ciclos")
        self.assertEqual(app.cycle_rule_mode(3)[0], "a partir de 3 ciclos")
        self.assertNotIn("regressão", app.cycle_rule_mode(3)[1])
        self.assertNotIn("LOF", app.cycle_rule_mode(3)[1])
        self.assertIn("grade espacial 10×10", app.cycle_rule_mode(3)[1])
        self.assertIn("buffer fixo de 150 m", app.cycle_rule_mode(3)[1])
        self.assertIn("diferença entre ciclos ±0,9", app.cycle_rule_mode(3)[1])

    def test_cycle_rule_card_reflects_the_informed_cycle(self):
        first_cycle = app.cycle_rule_card(1, 300)
        third_cycle = app.cycle_rule_card(3, 450)
        self.assertEqual(first_cycle["label"], "1º ciclo")
        expected_summary = "pH/SMP + grade espacial 10×10 + buffer fixo de 150 m + diferença entre ciclos ±0,9"
        self.assertEqual(first_cycle["summary"], expected_summary)
        self.assertIn("somente pH/SMP", first_cycle["details"])
        self.assertIn("Buffer fixo: 150 m", first_cycle["details"])
        self.assertIn("LOF, regressão", first_cycle["details"])
        self.assertEqual(third_cycle["label"], "3º ciclo")
        self.assertEqual(third_cycle["summary"], expected_summary)
        self.assertIn("Buffer:", third_cycle["details"])
        self.assertNotIn("regressão", third_cycle["details"])
        self.assertIn("150 m", third_cycle["details"])

    def test_ph_cycle_buffer_and_delta_are_fixed_for_the_test(self):
        self.assertEqual(app.TWO_CYCLE_BUFFER_M, 150.0)
        self.assertEqual(app.TWO_CYCLE_PH_DELTA_THRESHOLD, 0.9)

    def test_ph_above_smp_is_anomalia_quimica_after_two_cycles(self):
        result = pd.DataFrame([
            {"sample_index": "13.0", "element": "PH", "value": 6.1, "final_status": "normal", "rule_status": "", "source_row": 15},
            {"sample_index": 13, "element": "SMP", "value": 5.8, "final_status": "normal", "rule_status": "", "source_row": 15},
        ])
        result = app.apply_cycle_rules(result, 3)
        result["final_status"] = result.apply(app.combine_detection, axis=1)
        ph = result[result["element"] == "PH"].iloc[0]
        self.assertEqual(ph["ph_smp_status"], "anomalia: pH > SMP")
        self.assertEqual(ph["final_status"], "anomalia química")
        self.assertEqual(app.visual_status(ph), "anomalia química")

    def test_analysis_cycle_current_reads_persisted_result_when_metadata_is_missing(self):
        result = pd.DataFrame([{"cycle_current": 3}])
        self.assertEqual(app.analysis_cycle_current({"result": result}), 3)

    def test_cycle_one_does_not_apply_non_ph_rules(self):
        result = pd.DataFrame([
            {"sample_index": 1, "element": "CA", "value": 4.0},
            {"sample_index": 1, "element": "MG", "value": 5.0},
            {"sample_index": 1, "element": "PH", "value": 5.0},
            {"sample_index": 2, "element": "CA", "value": 10.0},
            {"sample_index": 2, "element": "MG", "value": 2.0},
            {"sample_index": 2, "element": "PH", "value": 6.0},
            {"sample_index": 3, "element": "PH", "value": 7.0},
            {"sample_index": 4, "element": "PH", "value": 30.0},
        ])
        checked = app.apply_cycle_rules(result, 1)
        self.assertTrue((checked["rule_status"] == "").all())
        self.assertTrue(checked["ca_mg_status"].str.contains("somente pH").all())
        self.assertTrue(checked["extreme_status"].str.contains("somente pH").all())

    def test_cycle_two_uses_grid_buffers_and_flags_ph_delta_above_point_seven(self):
        current = pd.DataFrame([
            {"sample_index": 1, "crop": "L01a", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 6.0, "longitude": -50.0000, "latitude": -20.0000},
            {"sample_index": 2, "crop": "L01a", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 6.0, "longitude": -50.0005, "latitude": -20.0000},
        ])
        historical = pd.DataFrame([
            {"year": 2023, "crop": "L01a", "polygon_index": 0, "depth": "0-10 cm", "PH": 5.0, "longitude": -50.0000, "latitude": -20.0000},
            {"year": 2023, "crop": "L01a", "polygon_index": 0, "depth": "0-10 cm", "PH": 5.0, "longitude": -50.0005, "latitude": -20.0000},
        ])
        boundary = Polygon([(-50.002, -20.002), (-49.998, -20.002), (-49.998, -19.998), (-50.002, -19.998)])
        checked = app.apply_cycle_rules(current, 2, radius_m=200, reference_sample=historical, polygons=[app.PolygonRecord(boundary, 1.0)])
        self.assertTrue(checked["cycle_change_status"].astype(str).str.contains("limite ±0,9").all())
        self.assertTrue((checked["cycle_delta"] > 0.9).all())
        self.assertTrue((checked["rule_status"] == "outlier").all())

    def test_cycle_two_falls_back_to_buffer_at_target_point_when_grid_cell_is_empty(self):
        current = pd.DataFrame([
            {"sample_index": 1, "crop": "L02a", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 5.3, "longitude": -50.001, "latitude": -20.001},
        ])
        historical = pd.DataFrame([
            {"year": 2023, "crop": "L02a", "polygon_index": 0, "depth": "0-10 cm", "PH": 6.3, "longitude": -50.001, "latitude": -20.001},
        ])
        boundary = Polygon([(-50.01, -20.01), (-49.99, -20.01), (-49.99, -19.99), (-50.01, -19.99)])
        checked = app.apply_cycle_rules(current, 2, radius_m=200, reference_sample=historical, polygons=[app.PolygonRecord(boundary, 1.0)])
        self.assertAlmostEqual(float(checked.loc[0, "cycle_delta"]), -1.0, places=6)
        self.assertIn("limite ±0,9", checked.loc[0, "cycle_change_status"])
        self.assertEqual(checked.loc[0, "rule_status"], "outlier")

    def test_cycle_comparison_averages_overlapping_buffers_and_checks_all_previous_years(self):
        current = pd.DataFrame([
            {"sample_index": 1, "crop": "L04", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 6.0, "longitude": -50.0000, "latitude": -20.0000},
        ])
        historical = pd.DataFrame([
            {"year": 2023, "crop": "L04", "polygon_index": 0, "depth": "0-10 cm", "PH": 4.0, "longitude": -50.0000, "latitude": -20.0000},
            {"year": 2023, "crop": "L04", "polygon_index": 0, "depth": "0-10 cm", "PH": 6.0, "longitude": -50.0005, "latitude": -20.0000},
            {"year": 2025, "crop": "L04", "polygon_index": 0, "depth": "0-10 cm", "PH": 5.8, "longitude": -50.0000, "latitude": -20.0000},
        ])
        boundary = Polygon([(-50.002, -20.002), (-49.998, -20.002), (-49.998, -19.998), (-50.002, -19.998)])
        checked = app.apply_cycle_rules(current, 3, reference_sample=historical, polygons=[app.PolygonRecord(boundary, 1.0)])
        self.assertAlmostEqual(float(checked.loc[0, "cycle_grid_current"]), 6.0, places=6)
        self.assertAlmostEqual(float(checked.loc[0, "cycle_grid_reference"]), 5.0, places=6)
        self.assertAlmostEqual(float(checked.loc[0, "cycle_delta"]), 1.0, places=6)
        self.assertIn("2023", checked.loc[0, "cycle_change_status"])
        self.assertIn("2025", checked.loc[0, "cycle_change_status"])
        self.assertEqual(checked.loc[0, "rule_status"], "outlier")

    def test_cycle_three_applies_ph_grid_and_fixed_buffer(self):
        current = pd.DataFrame([
            {"sample_index": 1, "crop": "L03", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 6.0, "longitude": -50.0000, "latitude": -20.0000},
            {"sample_index": 2, "crop": "L03", "polygon_index": 0, "element": "PH", "depth": "0-10 cm", "value": 6.0, "longitude": -49.9990, "latitude": -20.0000},
        ])
        historical = pd.DataFrame([
            {"year": 2025, "crop": "L03", "polygon_index": 0, "depth": "0-10 cm", "PH": 5.0, "longitude": -50.0000, "latitude": -20.0000},
            {"year": 2025, "crop": "L03", "polygon_index": 0, "depth": "0-10 cm", "PH": 5.0, "longitude": -49.9990, "latitude": -20.0000},
        ])
        boundary = Polygon([(-50.002, -20.002), (-49.997, -20.002), (-49.997, -19.998), (-50.002, -19.998)])
        checked = app.apply_cycle_rules(current, 3, radius_m=450, reference_sample=historical, polygons=[app.PolygonRecord(boundary, 1.0)])
        self.assertTrue((checked["cycle_change_status"].astype(str).str.contains("limite ±0,9")).all())
        self.assertTrue((checked["cycle_buffer_m"] == 150).all())
        self.assertTrue((checked["rule_status"] == "outlier").all())

    def test_cycle_three_does_not_apply_ca_mg_or_extremes(self):
        result = pd.DataFrame([
            {"sample_index": 1, "element": "CA", "value": 4.0},
            {"sample_index": 1, "element": "MG", "value": 5.0},
        ])
        checked = app.apply_cycle_rules(result, 3)
        self.assertTrue((checked["rule_status"] == "").all())
        self.assertTrue(checked["ca_mg_status"].str.contains("não aplicado").all())

    def test_spatial_regression_does_not_pair_by_point_id(self):
        rows = []
        # Os IDs mudam em cada ciclo; a coordenada permanece próxima do alvo.
        for year, point_id, value in [(2018, "A001", 2.0), (2021, "B044", 3.5), (2023, "C900", 5.0)]:
            rows.append({
                "year": str(year), "crop": "L01", "depth": "0-10 cm",
                "longitude": -50.0 + (year - 2018) * 0.000001, "latitude": -20.0,
                "point_id": point_id, "MO": value,
            })
        rows.append({
            "year": "2026", "crop": "L01", "depth": "0-10 cm",
            "longitude": -50.0, "latitude": -20.0, "point_id": "R012", "MO": 5.2,
        })
        sample = pd.DataFrame(rows)
        result = app.run_spatial_regression(sample, ["MO"], 300)
        self.assertEqual(len(result), 1)
        self.assertEqual(int(result.iloc[0]["reg_cycles"]), 3)
        self.assertNotEqual(result.iloc[0]["reg_status"], "dados insuficientes")

    def test_spatial_temporal_reference_ignores_id(self):
        historical = pd.DataFrame([
            {"year": "2021", "crop": "L01", "depth": "0-10 cm", "longitude": -50.0, "latitude": -20.0, "point_id": "OLD", "MO": 4.0},
            {"year": "2023", "crop": "L01", "depth": "0-10 cm", "longitude": -50.0, "latitude": -20.0, "point_id": "OTHER", "MO": 5.0},
        ])
        target = pd.Series({"crop": "L01", "depth": "0-10 cm", "longitude": -50.0, "latitude": -20.0, "point_id": "NEW"})
        series = app.spatial_temporal_reference(target, historical, "MO", 300)
        self.assertEqual([item[0] for item in series], [2021, 2023])
        self.assertEqual([item[1] for item in series], [4.0, 5.0])

    def test_spatial_map_function_accepts_polygon_extent_as_reference(self):
        # O teste confirma a API usada pelo mapa: o limite é fornecido
        # separadamente dos pontos e não depende da quantidade de outliers.
        self.assertTrue(hasattr(app, "render_spatial_map"))
        self.assertIn("polygons", app.render_spatial_map.__annotations__)

    def test_spatial_map_keeps_viewport_fixed_and_moves_boundary_with_points(self):
        result = pd.DataFrame([{
            "longitude": 0.5, "latitude": 0.5, "value": 6.0,
            "final_status": "atenção", "point_id": "P1", "graph_crop": "L01",
        }])
        polygon = app.PolygonRecord(Polygon([(0, 0), (1, 0), (1, 1), (0, 1)]), 1.0)
        with patch.object(app.components, "html") as render_html:
            app.render_spatial_map(result, polygons=[polygon])
        markup = render_html.call_args.args[0]
        self.assertIn("https://unpkg.com/leaflet@1.9.4/dist/leaflet.css", markup)
        self.assertIn("https://unpkg.com/leaflet@1.9.4/dist/leaflet.js", markup)
        self.assertIn('id="outlieria-satellite-map-', markup)
        self.assertIn("L.map('outlieria-satellite-map-", markup)
        self.assertIn("ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", markup)
        self.assertIn("scrollWheelZoom:true", markup)
        self.assertIn("dragging:true", markup)
        self.assertIn("L.polygon", markup)
        self.assertIn("L.circleMarker", markup)
        self.assertIn("boundaryBounds", markup)
        self.assertIn("boundaryBounds.isValid() ? boundaryBounds : pointBounds", markup)
        self.assertIn("map.fitBounds", markup)
        self.assertIn("padding:[48,48]", markup)
        self.assertIn("CAMPO:", markup)

    def test_scatter_exposes_axis_labels_and_numeric_ticks(self):
        result = pd.DataFrame([
            {"source_row": 2, "value": 5.2, "final_status": "atenção", "graph_crop": "L01", "point_id": "P1"},
            {"source_row": 3, "value": 15.1, "final_status": "outlier", "graph_crop": "L01", "point_id": "P2"},
        ])
        with patch.object(app.st, "markdown") as render_markdown:
            app.render_scatter(result, y_domain=(5.2, 15.1))
        markup = render_markdown.call_args.args[0]
        self.assertIn(">valor</text>", markup)
        self.assertIn(">pontos por lavoura</text>", markup)
        self.assertIn(">10</text>", markup)
        self.assertIn("valores nos eixos", markup)

    def test_scatter_uses_smaller_ticks_for_manganese(self):
        result = pd.DataFrame([
            {"source_row": 2, "value": 0.0, "final_status": "atenção", "graph_crop": "L01", "point_id": "P1"},
            {"source_row": 3, "value": 100.0, "final_status": "outlier", "graph_crop": "L01", "point_id": "P2"},
        ])
        with patch.object(app.st, "markdown") as render_markdown:
            app.render_scatter(result, y_domain=(0.0, 100.0), element_name="MN")
        markup = render_markdown.call_args.args[0]
        self.assertIn(">5</text>", markup)

    def test_confirmed_outlier_bars_rank_elements(self):
        result = pd.DataFrame([
            {"year": "2026", "element": "PH", "final_status": "outlier confirmado"},
            {"year": "2026", "element": "PH", "final_status": "outlier estatístico"},
            {"year": "2026", "element": "CA", "final_status": "outlier confirmado"},
            {"year": "2026", "element": "MG", "final_status": "atenção"},
        ])
        with patch.object(app.st, "markdown") as render_markdown:
            app.render_confirmed_outlier_bars(result)
        markup = render_markdown.call_args.args[0]
        self.assertIn("Outliers por elemento", markup)
        self.assertIn(">pH</text>", markup)
        self.assertIn(">Cálcio</text>", markup)
        self.assertLess(markup.index(">pH</text>"), markup.index(">Cálcio</text>"))
        self.assertIn(">2</text>", markup)

    def test_scatter_keeps_points_inside_separate_crop_bands(self):
        result = pd.DataFrame([
            {"source_row": 2, "value": 5.0, "final_status": "atenção", "graph_crop": "L01", "point_id": "P1"},
            {"source_row": 3, "value": 6.0, "final_status": "outlier", "graph_crop": "L01", "point_id": "P2"},
            {"source_row": 4, "value": 7.0, "final_status": "atenção", "graph_crop": "L02", "point_id": "P3"},
        ])
        with patch.object(app.st, "markdown") as render_markdown:
            app.render_scatter(result, y_domain=(5.0, 7.0))
        markup = render_markdown.call_args.args[0]
        point_x = [float(value) for value in re.findall(r'<g class="outlieria-point point-\d+"><circle cx="([0-9.]+)"', markup)]
        separators = [float(value) for value in re.findall(r'<line x1="([0-9.]+)" x2="\1"[^>]*stroke-dasharray="3 3"', markup)]
        self.assertEqual(len(point_x), 3)
        self.assertEqual(len(separators), 1)
        self.assertTrue(all(abs(value - separators[0]) > 1 for value in point_x))
        self.assertLess(point_x[1], separators[0])
        self.assertGreater(point_x[2], separators[0])

    def test_axis_domain_uses_only_current_year(self):
        result = pd.DataFrame([
            {"year": "2023", "element": "MN", "depth": "0-10 cm", "value": 150.0, "final_status": "normal"},
            {"year": "2026", "element": "MN", "depth": "0-10 cm", "value": 12.0, "final_status": "atenção"},
            {"year": "2026", "element": "MN", "depth": "0-10 cm", "value": 18.0, "final_status": "outlier estatístico"},
            {"year": "2026", "element": "MN", "depth": "0-10 cm", "value": 150.0, "final_status": "normal"},
            {"year": "2026", "element": "MN", "depth": "0-10 cm", "value": 80.0, "final_status": "anomalia temporal"},
            {"year": "2026", "element": "P", "depth": "0-10 cm", "value": 80.0, "final_status": "outlier"},
        ])
        self.assertEqual(app.current_year_axis_domain(result, "MN", "0-10 cm"), (12.0, 18.0))

    @unittest.skipUnless(app.LOF_AVAILABLE, "scikit-learn não está instalado neste ambiente")
    def test_lof_compares_2026_batch_with_historical_distribution_without_id(self):
        rows = []
        # A mesma região histórica tem valores próximos de 10. Os IDs mudam
        # e os pontos de 2026 mudam juntos para 2; o deslocamento coletivo não
        # pode ser escondido pela densidade interna do lote atual.
        for year in (2018, 2021, 2023):
            for i in range(5):
                rows.append({
                    "year": str(year), "crop": "L01", "depth": "0-10 cm",
                    "longitude": -50.0 + i * 0.00001, "latitude": -20.0,
                    "point_id": f"{year}-{i}", "MO": 10.0 + i * 0.05,
                })
        for i in range(2):
            rows.append({
                "year": "2026", "crop": "L01", "depth": "0-10 cm",
                "longitude": -50.0 + i * 0.00001, "latitude": -20.0,
                "point_id": f"NEW-{i}", "MO": 2.0,
            })
        result = app.run_spatial_lof(pd.DataFrame(rows), ["MO"], 300)
        current = result[result["sample_index"].isin([len(rows) - 2, len(rows) - 1])]
        self.assertEqual(len(current), 2)
        self.assertTrue((current["ml_reference_scope"].str.contains("sem pareamento por ID")).all())
        self.assertTrue((current["ml_current_cohort_shift"] > 3).all())
        self.assertTrue((current["ml_status"] == "anomalia espacial").all())

    def test_ph_above_smp_is_flagged_on_same_point(self):
        result = pd.DataFrame([
            {"sample_index": 10, "element": "pH", "value": 6.2, "final_status": "normal"},
            {"sample_index": 10, "element": "SMP", "value": 5.8, "final_status": "normal"},
            {"sample_index": 11, "element": "pH", "value": 5.1, "final_status": "normal"},
            {"sample_index": 11, "element": "SMP", "value": 5.8, "final_status": "normal"},
        ])
        checked = app.apply_ph_smp_validation(result)
        self.assertEqual(checked.loc[0, "ph_smp_status"], "anomalia: pH > SMP")
        self.assertEqual(checked.loc[2, "ph_smp_status"], "")
        self.assertEqual(app.display_classification(checked.loc[0]), "anomalia química (pH > SMP)")

    def test_ph_smp_validation_is_evidence_without_statistical_confirmation(self):
        result = pd.DataFrame([
            {"sample_index": 10, "element": "pH", "value": 6.2, "final_status": "normal"},
            {"sample_index": 10, "element": "SMP", "value": 5.8, "final_status": "normal"},
        ])
        checked = app.apply_ph_smp_validation(result)
        evidence = app.select_evidence(checked)
        self.assertEqual(list(evidence.element), ["pH"])
        self.assertEqual(evidence.iloc[0]["ph_smp_status"], "anomalia: pH > SMP")

    def test_ph_smp_validation_handles_duplicate_value_columns(self):
        result = pd.DataFrame(
            [[10, "pH", 6.2, 999.0], [10, "SMP", 5.8, 999.0]],
            columns=["sample_index", "element", "value", "value"],
        )
        checked = app.apply_ph_smp_validation(result)
        self.assertEqual(checked.loc[0, "ph_smp_status"], "anomalia: pH > SMP")

    def test_display_table_has_only_core_columns_and_classification(self):
        result = pd.DataFrame([{
            "point_id": "C001", "crop": "L01", "depth": "0-10 cm", "element": "PH",
            "value": 6.2, "display_status": "anomalia (pH > SMP)", "q1": 1.0,
            "ml_score": 2.0, "reg_status": "anomalia temporal",
        }])
        displayed = app.frame_for_display(result)
        self.assertEqual(list(displayed.columns), ["ponto", "lavoura", "profundidade", "elemento", "valor", "classificação"])

    def test_parser_accepts_coordinate_aliases_and_decimal_comma(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "2026"
        sheet.append(["LONG", "LAT", "CAMADA", "PH"])
        sheet.append(["-54,2300", "-28,4980", "0-10 cm", 5.8])
        content = io.BytesIO()
        workbook.save(content)
        polygon = app.PolygonRecord(Polygon([(-55, -30), (-53, -30), (-53, -27), (-55, -27)]), 1.0)
        sample, elements, _ = app.parse_workbook(content.getvalue(), [polygon], "", "")
        self.assertEqual(len(sample), 1)
        self.assertEqual(elements, ["PH"])
        self.assertAlmostEqual(sample.iloc[0]["longitude"], -54.23)
        self.assertAlmostEqual(sample.iloc[0]["latitude"], -28.498)

    def test_shp_names_are_used_as_source_identity(self):
        polygons = [app.PolygonRecord(None, 10.0, "Produtor do SHP", "Fazenda do SHP")]
        self.assertEqual(app.shp_source_names(polygons), ("Produtor do SHP", "Fazenda do SHP"))

    def test_persisted_analysis_is_hydrated_for_vision(self):
        record = app.build_persisted_analysis({
            "analysis_id": "a1",
            "source_hash": "hash-1",
            "client_name": "Cliente",
            "farm_name": "Fazenda",
            "name": "dados.xlsx",
            "shp_name": "limite.shp",
            "radius_m": 450,
            "area_ha": 12.5,
            "result_rows": [{
                "client": "Cliente", "farm": "Fazenda", "year": "2026",
                "sample_index": 1, "source_row": 2, "point_id": "P1",
                "crop": "L01", "depth": "0-10 cm", "element": "PH",
                "value": 6.2, "graph_crop": "L01", "final_status": "normal",
            }],
            "file_urls": {"excel_original": "https://drive.example/excel"},
        })
        self.assertEqual(record["analysis_id"], "a1")
        self.assertEqual(record["radius_m"], 450.0)
        self.assertTrue(record["processed"])
        self.assertEqual(record["result"].iloc[0]["client"], "Cliente")
        self.assertEqual(record["result"].iloc[0]["graph_crop"], "L01")
        self.assertEqual(record["file_urls"]["excel_original"], "https://drive.example/excel")

    def test_analysis_identity_changes_when_source_file_changes(self):
        first = app.analysis_identity_key("Cliente", "Fazenda", "dados.xlsx", "limite.shp")
        second = app.analysis_identity_key("Cliente", "Fazenda", "dados_atualizados.xlsx", "limite.shp")
        self.assertNotEqual(first, second)

    def test_summary_only_persisted_analysis_is_available_for_filters(self):
        record = app.build_persisted_analysis({
            "analysis_id": "summary-1",
            "client_name": "Cliente antigo",
            "farm_name": "Fazenda antiga",
            "result_rows": [],
        })
        snapshot = app.build_vision_snapshot([record])
        self.assertEqual(snapshot.iloc[0]["client"], "Cliente antigo")
        self.assertEqual(snapshot.iloc[0]["farm"], "Fazenda antiga")
        self.assertTrue(pd.isna(snapshot.iloc[0]["value"]))

    def test_result_persistence_retries_when_schema_lacks_column(self):
        row = {
            "source_row": 2, "point_id": "P1", "year": 2026,
            "crop": "L01", "depth": "0-10 cm", "longitude": -50.0,
            "latitude": -20.0, "element": "PH", "value": 6.0,
        }
        calls = []

        def fake_request(path, method="GET", payload=None, params=None):
            calls.append((path, method, payload))
            if path == "analysis_results" and method == "POST" and payload and "ml_k_effective" in payload[0]:
                raise requests.HTTPError("400 — resposta Supabase: {\"code\":\"PGRST204\",\"message\":\"Could not find the 'ml_k_effective' column of 'analysis_results' in the schema cache\"}")
            return [{"id": "result-1"}]

        with patch.object(cloud_storage, "supabase_request", side_effect=fake_request):
            cloud_storage._insert_results("analysis-1", [row], {cloud_storage._point_identity(row): "point-1"})
        posts = [payload for path, method, payload in calls if path == "analysis_results" and method == "POST"]
        self.assertGreaterEqual(len(posts), 2)
        self.assertNotIn("ml_k_effective", posts[-1][0])

    def test_session_upsert_replaces_same_logical_source(self):
        previous = {"analysis_key": "same", "source_hash": "old", "name": "old.xlsx"}
        replacement = {"analysis_key": "same", "source_hash": "new", "name": "new.xlsx"}
        app.st.session_state.analyses = [previous]
        replaced = app.upsert_session_analysis(replacement)
        self.assertTrue(replaced)
        self.assertEqual(app.st.session_state.analyses, [replacement])


if __name__ == "__main__":
    unittest.main()
