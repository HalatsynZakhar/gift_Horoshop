import asyncio
import datetime
import io
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import load_workbook

from campaign_manager import (
    CampaignScheduler,
    CampaignStorage,
    ScheduledCampaign,
    build_campaign_excel,
    calculate_campaign_plan,
    countdown_info,
    format_display_dt,
    format_iso_dt,
    parse_datetime,
)
from horoshop_gifts import ArticleMappings, CatalogIndex, CatalogProduct, Credentials, Settings


class CampaignManagerTests(unittest.TestCase):
    def test_parse_datetime_variants(self):
        dt1 = parse_datetime("2026-11-20 14:30:00")
        self.assertEqual(dt1, datetime.datetime(2026, 11, 20, 14, 30, 0))

        dt2 = parse_datetime("2026-11-20T14:30")
        self.assertEqual(dt2, datetime.datetime(2026, 11, 20, 14, 30, 0))

        dt3 = parse_datetime("20.11.2026 14:30")
        self.assertEqual(dt3, datetime.datetime(2026, 11, 20, 14, 30, 0))

        dt4 = parse_datetime("2026-11-20")
        self.assertEqual(dt4, datetime.datetime(2026, 11, 20, 0, 0, 0))

        with self.assertRaises(ValueError):
            parse_datetime("invalid-date-format")

    def test_countdown_info(self):
        now = datetime.datetime(2026, 11, 20, 12, 0, 0)
        start = datetime.datetime(2026, 11, 20, 14, 0, 0)
        end = datetime.datetime(2026, 11, 25, 23, 59, 0)

        # Pending in the future
        res = countdown_info(start, end, "pending", now=now)
        self.assertIn("Почнеться через 2 год", res["badge"])
        self.assertEqual(res["color"], "blue")

        # Active
        now_active = datetime.datetime(2026, 11, 21, 12, 0, 0)
        res_active = countdown_info(start, end, "active", now=now_active)
        self.assertIn("Діє (ще 4 дн", res_active["badge"])
        self.assertEqual(res_active["color"], "green")

        # Completed
        res_comp = countdown_info(start, end, "completed", now=now)
        self.assertEqual(res_comp["badge"], "Завершено")

    def test_campaign_storage(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            file_path = Path(tmpdir) / "campaigns.json"
            storage = CampaignStorage(file_path)

            self.assertEqual(storage.load_all(), [])

            camp = ScheduledCampaign(
                id="camp_test1",
                name="Test Black Friday",
                start_at="2026-11-20 00:00:00",
                end_at="2026-11-25 23:59:00",
                raw_rows=[{"primary": "LEGO-01", "gift": "POLY-01"}],
            )
            storage.save(camp)

            loaded = storage.load_all()
            self.assertEqual(len(loaded), 1)
            self.assertEqual(loaded[0].id, "camp_test1")
            self.assertEqual(loaded[0].name, "Test Black Friday")

            # Update
            camp.status = "active"
            camp.add_log("Activated", "success")
            storage.save(camp)

            retrieved = storage.get("camp_test1")
            self.assertIsNotNone(retrieved)
            self.assertEqual(retrieved.status, "active")
            self.assertEqual(len(retrieved.logs), 1)

            # Delete
            deleted = storage.delete("camp_test1")
            self.assertTrue(deleted)
            self.assertIsNone(storage.get("camp_test1"))

    def test_calculate_campaign_plan_with_mappings(self):
        catalog = CatalogIndex([
            CatalogProduct("101", "LEGO-MAIN", gifts=()),
            CatalogProduct("101-RED", "LEGO-MAIN-RED", gifts=()),
            CatalogProduct("201", "GIFT-MINI", gifts=()),
        ])
        mappings = ArticleMappings({
            "LEGO-MAIN": ("LEGO-MAIN", "LEGO-MAIN-RED"),
        })

        raw_rows = [{"primary": "LEGO-MAIN", "gift": "GIFT-MINI"}]
        plans = calculate_campaign_plan(raw_rows, catalog, normalize_articles=True, mappings=mappings)

        # It should expand to 2 plans: one for LEGO-MAIN, one for LEGO-MAIN-RED
        self.assertEqual(len(plans), 2)
        primary_articles = {p.primary_article for p in plans}
        self.assertEqual(primary_articles, {"101", "101-RED"})
        self.assertTrue(all(p.gift_article == "201" for p in plans))

    def test_build_campaign_excel(self):
        camp = ScheduledCampaign(
            id="camp_excel_test",
            name="Новорічні подарунки",
            start_at="2026-12-01 00:00:00",
            end_at="2026-12-31 23:59:00",
            status="active",
            applied_items=[
                {"primary_display": "P1", "primary_article": "P1", "gift_display": "G1", "gift_article": "G1"}
            ],
        )
        camp.add_log("Тестовий лог", "info")
        excel_bytes = build_campaign_excel(camp)
        self.assertGreater(len(excel_bytes), 1000)
        self.assertTrue(excel_bytes.startswith(b"PK"))  # Valid ZIP / XLSX signature

    def test_activation_records_only_confirmed_pairs(self):
        with tempfile.TemporaryDirectory() as tmpdir, patch("campaign_manager.HoroshopClient") as client_factory:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            campaign = ScheduledCampaign(
                id="activation", name="Activation", start_at="2026-11-20 00:00", end_at="2026-11-25 00:00",
                raw_rows=[{"primary": article, "gift": "G1"} for article in ("P1", "P2", "P3")],
            )
            storage.save(campaign)
            scheduler = CampaignScheduler(
                storage, lambda: SimpleNamespace(login="test", password="test", batch_size=50), ArticleMappings.empty,
            )
            client = client_factory.return_value
            client.export_catalog.return_value = [{"article": article} for article in ("P1", "P2", "P3", "G1")]
            client.import_products.return_value = {"status": "OK", "response": {"log": []}}

            self.assertFalse(scheduler.activate_campaign(campaign.id)[0])
            failed = storage.get(campaign.id)
            self.assertEqual(failed.status, "error")
            self.assertEqual(failed.applied_items, [])
            self.assertEqual(failed.logs[0]["level"], "error")

            client.import_products.return_value["response"]["log"] = [
                {"article": "P1", "info": [{"code": 0}]},
                {"article": "P2", "info": [{"code": 1, "message": "Rejected"}]},
            ]
            ok, message = scheduler.activate_campaign(campaign.id)
            self.assertTrue(ok)
            applied = storage.get(campaign.id)
            self.assertEqual(applied.status, "active")
            self.assertEqual([(p["primary_article"], p["gift_article"]) for p in applied.applied_items], [("P1", "G1")])
            self.assertIn("2 товарів", message)
            self.assertEqual(applied.logs[0]["level"], "warning")
            self.assertIn("P2: Rejected", [entry["message"] for entry in applied.logs])
            client.export_catalog.assert_called_with(force_refresh=True)

    def test_verification_reads_fresh_catalog_without_changing_campaign(self):
        import gifts_server

        with tempfile.TemporaryDirectory() as tmpdir:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            campaign = ScheduledCampaign(
                id="existing", name="Existing", start_at="2026-11-20 00:00", end_at="2026-11-25 00:00", status="active",
                applied_items=[{"primary_article": "P1", "gift_article": gift} for gift in ("001", "1")],
            )
            storage.save(campaign)
            catalog = CatalogIndex([CatalogProduct("P1", "SITE-P1", ("001",))])
            credentials = Credentials(login="test", password="test")
            with (
                patch.object(gifts_server, "campaign_storage", storage),
                patch.object(gifts_server, "credentials_from_json", return_value=credentials),
                patch.object(gifts_server, "catalog_for", return_value=(catalog, None)) as catalog_for,
            ):
                result = gifts_server.verify_campaign_endpoint(campaign.id)
                catalog_for.assert_called_once_with(credentials, force_refresh=True)
            self.assertEqual(result["present_count"], 1)
            self.assertEqual([item["present"] for item in result["items"]], [True, False])
            self.assertEqual(storage.get(campaign.id).to_dict(), campaign.to_dict())

    def test_campaign_template_round_trip_with_excel_dates_and_multiple_gifts(self):
        from starlette.datastructures import FormData, UploadFile
        from starlette.requests import Request
        import gifts_server

        workbook = load_workbook(io.BytesIO(gifts_server.download_template(campaign=True).body))
        start = datetime.datetime.now().replace(microsecond=0) + datetime.timedelta(days=5)
        end = start + datetime.timedelta(days=2)
        workbook["Подарунки"]["A2"] = "0007"
        workbook["Подарунки"]["B2"] = "001; 1"
        workbook["Період акції"]["A2"] = start
        workbook["Період акції"]["B2"] = end.strftime("%d.%m.%Y %H:%M:%S")
        contents = io.BytesIO()
        workbook.save(contents)
        workbook.close()

        def request(**overrides):
            req = Request({"type": "http", "headers": [(b"content-type", b"multipart/form-data")]})
            req._form = FormData({
                "file": UploadFile(io.BytesIO(contents.getvalue()), filename="campaign.xlsx"),
                "pairs_text": "0007;G3;G4", "name": "Template campaign", "use_mappings": "false", **overrides,
            })
            return req

        catalog = CatalogIndex([CatalogProduct(article, article, ()) for article in ("0007", "001", "1", "G3", "G4")])
        with (
            tempfile.TemporaryDirectory() as tmpdir,
            patch.object(gifts_server, "catalog_for", return_value=(catalog, None)),
            patch.object(gifts_server, "campaign_storage", new_callable=lambda: CampaignStorage(Path(tmpdir) / "campaigns.json")),
        ):
            preview = asyncio.run(gifts_server.preview_campaign_endpoint(request()))
            created = asyncio.run(gifts_server.create_campaign_endpoint(request()))["campaign"]
            override = end + datetime.timedelta(days=1)
            overridden = asyncio.run(gifts_server.create_campaign_endpoint(request(end_at=override.isoformat())))["campaign"]

        self.assertEqual(preview["ready_count"], 4)
        self.assertEqual(preview["start_at"], start.isoformat())
        self.assertEqual(preview["end_at"], end.isoformat())
        self.assertEqual(created["start_at"], format_iso_dt(start))
        self.assertEqual(created["end_at"], format_iso_dt(end))
        self.assertEqual(overridden["end_at"], format_iso_dt(override))
        self.assertEqual([pair["gift_article"] for pair in created["resolved_plans"]], ["001", "1", "G3", "G4"])

    def test_campaign_api_flow(self):
        import asyncio
        from starlette.requests import Request
        import gifts_server

        # Mock catalog_for so network is not touched
        mock_cat = CatalogIndex([CatalogProduct(article, f"{article}-DISP", ()) for article in ("P1", "G1", "G2")])
        orig_cat_func = gifts_server.catalog_for
        gifts_server.catalog_for = lambda creds: (mock_cat, None)

        async def run_flow():
            scope = {"type": "http", "headers": [(b"content-type", b"application/json")]}
            body = {
                "name": "Новорічна акція",
                "start_at": "2026-12-25 00:00",
                "end_at": "2027-01-10 23:59",
                "raw_rows": [{"primary": "P1", "gift": ["G1", "G2"]}],
                "normalize_articles": True,
                "use_mappings": False,
                "activate_now": False,
            }
            req = Request(scope)
            req._json = body

            # 0. Preview campaign
            preview_req = Request(scope)
            preview_req._json = {
                "raw_rows": [{"primary": "P1", "gift": "G1"}],
                "normalize_articles": True,
                "use_mappings": False,
            }
            prev_res = await gifts_server.preview_campaign_endpoint(preview_req)
            self.assertEqual(prev_res["ready_count"], 1)
            self.assertEqual(prev_res["error_count"], 0)

            res = await gifts_server.create_campaign_endpoint(req)
            self.assertTrue(res["success"])
            camp_id = res["campaign"]["id"]

            # 1. Get campaign
            detail = gifts_server.get_campaign_endpoint(camp_id)
            self.assertEqual(detail["id"], camp_id)
            self.assertEqual(detail["name"], "Новорічна акція")
            self.assertEqual(detail["status"], "pending")
            self.assertEqual([item["gift_article"] for item in detail["resolved_plans"]], ["G1", "G2"])

            # 2. List campaigns
            listed = gifts_server.list_campaigns_endpoint()
            self.assertGreaterEqual(listed["total"], 1)

            # 3. Export Excel (must succeed without UnicodeEncodeError!)
            excel_resp = gifts_server.export_campaign_endpoint(camp_id)
            self.assertGreater(len(excel_resp.body), 1000)

            # 4. Delete campaign
            del_res = await gifts_server.delete_campaign_endpoint(camp_id)
            self.assertTrue(del_res["success"])

        try:
            asyncio.run(run_flow())
        finally:
            gifts_server.catalog_for = orig_cat_func


if __name__ == "__main__":
    unittest.main()
