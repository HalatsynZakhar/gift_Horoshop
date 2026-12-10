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
from horoshop_gifts import ArticleMappings, CatalogIndex, CatalogProduct, Credentials, HoroshopGiftsError, Settings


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
            start = datetime.datetime.now() - datetime.timedelta(hours=1)
            end = start + datetime.timedelta(days=1)
            campaign = ScheduledCampaign(
                id="activation", name="Activation", start_at=format_iso_dt(start), end_at=format_iso_dt(end),
                raw_rows=[{"primary": article, "gift": "G1"} for article in ("P1", "P2", "P3")],
            )
            storage.save(campaign)
            scheduler = CampaignScheduler(
                storage, lambda: SimpleNamespace(login="test", password="test", batch_size=50), ArticleMappings.empty,
            )
            client = client_factory.return_value
            client.export_campaign_catalog.return_value = [{"article": article} for article in ("P1", "P2", "P3", "G1")]
            client.export_products.return_value = [{"article": article} for article in ("P1", "P2", "P3")]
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
            self.assertIn("2 зв'язків", message)
            self.assertEqual(applied.logs[0]["level"], "warning")
            self.assertIn("P2: Rejected", [entry["message"] for entry in applied.logs])
            client.export_campaign_catalog.assert_called_with(fresh=False)

    def test_catalog_groups_are_frozen_when_campaign_starts(self):
        source = CatalogIndex.from_raw([
            {"article": "P1", "article_for_display": "001", "parent": {"id": 8, "value": "Іграшки/Набори"}},
            {"article": "P2", "alt_parent": [{"id": 8, "value": "Іграшки/Набори"}]},
            {"article": "G1", "brand": {"id": 50, "value": {"ua": "Бренд", "ru": "Brand"}}},
            {"article": "G2", "brand": {"id": 50, "value": {"ua": "Бренд"}}},
        ])
        plans = calculate_campaign_plan([
            {"primary": "category:Іграшки\\Набори", "gift": "brand:бренд"},
            {"primary": "additional-category:8", "gift": "brand:50"},
        ], source)
        expected = {(p, g) for p in ("P1", "P2") for g in ("G1", "G2")}
        self.assertEqual({(p.primary_article, p.gift_article) for p in plans if p.ready}, expected)
        self.assertEqual(len(plans), 4)

        with tempfile.TemporaryDirectory() as tmpdir, patch("campaign_manager.HoroshopClient") as client_factory:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            now = datetime.datetime.now()
            campaign = ScheduledCampaign(
                id="frozen", name="Frozen", start_at=format_iso_dt(now),
                end_at=format_iso_dt(now + datetime.timedelta(days=1)), frozen_plan=True, fresh_export=True,
                raw_rows=[{"primary": "category:8", "gift": "brand:50"}],
                resolved_plans=[{
                    "primary_article": p.primary_article, "gift_article": p.gift_article,
                    "primary_display": p.primary_display, "gift_display": p.gift_display, "status": "ready",
                } for p in plans],
            )
            storage.save(campaign)
            client = client_factory.return_value
            client.export_campaign_catalog.return_value = [
                {"article": "P1"}, {"article": "P2"}, {"article": "NEW", "parent": {"id": 8}},
                {"article": "G1"}, {"article": "G2"}, {"article": "G3", "brand": {"id": 50}},
            ]
            client.import_products.return_value = {
                "status": "OK", "response": {"log": [{"article": p} for p in ("P1", "P2")]},
            }
            scheduler = CampaignScheduler(storage, lambda: SimpleNamespace(login="", password="", batch_size=50), ArticleMappings.empty)
            self.assertTrue(scheduler.activate_campaign(campaign.id)[0])
            client.export_campaign_catalog.assert_called_once_with(fresh=True)
            self.assertEqual(
                {(item["primary_article"], item["gift_article"]) for item in storage.get(campaign.id).applied_items}, expected,
            )

    def test_individual_deadline_and_cancellation_preserve_other_gifts(self):
        with tempfile.TemporaryDirectory() as tmpdir, patch("campaign_manager.HoroshopClient") as client_factory:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            now = datetime.datetime.now().replace(microsecond=0)
            start, end = format_iso_dt(now - datetime.timedelta(days=1)), format_iso_dt(now + datetime.timedelta(days=1))
            campaign = ScheduledCampaign(id="a", name="A", start_at=start, end_at=end, status="active", applied_items=[
                {"primary_article": "P1", "gift_article": "KEEP", "preexisting": True},
                {"primary_article": "P1", "gift_article": "SHARED"},
                {"primary_article": "P1", "gift_article": "GIFT"},
                {"primary_article": "P2", "gift_article": "GIFT"},
            ])
            storage.save(campaign)
            storage.save(ScheduledCampaign(id="b", name="B", start_at=start, end_at=end, status="active", applied_items=[
                {"primary_article": "P1", "gift_article": "SHARED"},
            ]))
            scheduler = CampaignScheduler(storage, lambda: SimpleNamespace(login="", password="", batch_size=50), ArticleMappings.empty)
            individual_end = now + datetime.timedelta(days=5)
            whole_end = now + datetime.timedelta(days=3)
            self.assertTrue(scheduler.extend_campaign("a", individual_end, "P2")[0])
            self.assertTrue(scheduler.extend_campaign("a", whole_end)[0])
            self.assertEqual(storage.get("a").end_for("P1"), whole_end)
            self.assertEqual(storage.get("a").end_for("P2"), individual_end)

            client = client_factory.return_value
            client.export_products.return_value = [{"article": "P1", "gifts": ["KEEP", "SHARED", "GIFT"]}]
            client.import_products.return_value = {"status": "OK", "response": {"log": [{"article": "P1"}]}}
            self.assertTrue(scheduler.cancel_campaign("a", article="P1")[0])
            client.export_products.assert_called_once_with(["P1"])
            client.import_products.assert_called_once_with([{"article": "P1", "gifts": ["KEEP", "SHARED"]}])
            left = storage.get("a")
            self.assertEqual(left.article_states, {"P1": "cancelled"})
            self.assertEqual(left.open_articles(), {"P2"})
            self.assertEqual(left.status, "active")

            left.article_end_at["P2"] = format_iso_dt(now - datetime.timedelta(seconds=5))
            storage.save(left)
            client.export_products.return_value = [{"article": "P2", "gifts": ["GIFT"]}]
            client.import_products.return_value = {"status": "OK", "response": {"log": []}}
            scheduler.tick()
            self.assertEqual(storage.get("a").open_articles(), {"P2"})
            self.assertIn("GIFT", storage.get("a").gift_removal_retries["P2"])
            client.import_products.return_value["response"]["log"] = [{"article": "P2"}]
            self.assertTrue(scheduler.complete_campaign("a")[0])
            self.assertEqual(storage.get("a").status, "completed")

    def test_each_gift_expires_separately_and_live_gifts_are_preserved(self):
        with tempfile.TemporaryDirectory() as tmpdir, patch("campaign_manager.HoroshopClient") as client_factory:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            now = datetime.datetime.now().replace(microsecond=0)
            start, end = format_iso_dt(now - datetime.timedelta(days=1)), format_iso_dt(now + datetime.timedelta(days=3))
            campaign = ScheduledCampaign(id="a", name="A", start_at=start, end_at=end, raw_rows=[
                {"primary": "P1", "gift": gift} for gift in ("KEEP", "G1", "G2")
            ])
            storage.save(campaign)
            scheduler = CampaignScheduler(storage, lambda: SimpleNamespace(login="", password="", batch_size=50), ArticleMappings.empty)
            client = client_factory.return_value
            client.export_campaign_catalog.return_value = [{"article": article} for article in ("P1", "KEEP", "G1", "G2")]
            current = ["KEEP", "EXTERNAL", {"page": {"id": 20}}]
            client.export_products.side_effect = lambda _: [{"article": "P1", "gifts": current.copy()}]

            def apply(products):
                current[:] = products[0]["gifts"]
                return {"status": "OK", "response": {"log": [{"article": "P1"}]}}

            client.import_products.side_effect = apply
            self.assertTrue(scheduler.activate_campaign("a")[0])
            self.assertEqual(current, ["KEEP", "EXTERNAL", {"page": {"id": 20}}, "G1", "G2"])
            self.assertTrue(storage.get("a").applied_items[0]["preexisting"])
            self.assertTrue(scheduler.extend_campaign("a", now + datetime.timedelta(days=1), "P1", "G1")[0])
            active = storage.get("a")
            self.assertLess(active.end_for("P1", "G1"), active.end_for("P1", "G2"))
            active.gift_end_at["P1"]["G1"] = format_iso_dt(now - datetime.timedelta(seconds=5))
            storage.save(active)

            scheduler.tick()
            self.assertEqual(current, ["KEEP", "EXTERNAL", {"page": {"id": 20}}, "G2"])
            self.assertEqual(storage.get("a").gift_state("P1", "G1"), "completed")
            self.assertEqual(storage.get("a").open_pairs(), {("P1", "G2"), ("P1", "KEEP")})
            self.assertTrue(scheduler.cancel_campaign("a", article="P1", gift="G2")[0])
            self.assertTrue(scheduler.complete_campaign("a")[0])
            self.assertEqual(current, ["KEEP", "EXTERNAL", {"page": {"id": 20}}])
            self.assertEqual(storage.get("a").gift_state("P1", "G2"), "cancelled")

    def test_interrupted_application_is_reconciled_without_losing_cleanup_ownership(self):
        with tempfile.TemporaryDirectory() as tmpdir, patch("campaign_manager.HoroshopClient") as client_factory:
            storage = CampaignStorage(Path(tmpdir) / "campaigns.json")
            now = datetime.datetime.now()
            storage.save(ScheduledCampaign(
                id="a", name="A", start_at=format_iso_dt(now), end_at=format_iso_dt(now + datetime.timedelta(days=1)),
                raw_rows=[{"primary": "P", "gift": "G"}],
            ))
            scheduler = CampaignScheduler(storage, lambda: SimpleNamespace(login="", password="", batch_size=50), ArticleMappings.empty)
            client = client_factory.return_value
            client.export_campaign_catalog.return_value = [{"article": "P"}, {"article": "G"}]
            client.export_products.side_effect = [[{"article": "P"}], HoroshopGiftsError("Network interrupted")]
            client.import_products.side_effect = HoroshopGiftsError("Timeout after request")
            self.assertFalse(scheduler.activate_campaign("a")[0])
            self.assertEqual(len(storage.get("a").pending_application), 1)

            client.export_products.side_effect = None
            client.export_products.return_value = [{"article": "P", "gifts": ["G"]}]
            scheduler.reconcile_application("a")
            active = storage.get("a")
            self.assertEqual(active.status, "active")
            self.assertEqual(active.pending_application, [])
            self.assertFalse(active.applied_items[0]["preexisting"])
            client.import_products.side_effect = None
            client.import_products.return_value = {"status": "OK", "response": {"log": [{"article": "P"}]}}
            self.assertTrue(scheduler.complete_campaign("a")[0])
            client.import_products.assert_called_with([{"article": "P", "gifts": []}])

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
            patch.object(gifts_server, "campaign_catalog_for", return_value=catalog),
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

        # Use a local catalog for campaign generation.
        mock_cat = CatalogIndex([CatalogProduct(article, f"{article}-DISP", ()) for article in ("P1", "G1", "G2")])
        orig_cat_func = gifts_server.campaign_catalog_for
        gifts_server.campaign_catalog_for = lambda creds, *, fresh: mock_cat

        async def run_flow():
            scope = {"type": "http", "headers": [(b"content-type", b"application/json")]}
            body = {
                "name": "Новорічна акція",
                "start_at": format_iso_dt(datetime.datetime.now() + datetime.timedelta(days=1)),
                "end_at": format_iso_dt(datetime.datetime.now() + datetime.timedelta(days=2)),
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
            gifts_server.campaign_catalog_for = orig_cat_func


if __name__ == "__main__":
    unittest.main()
