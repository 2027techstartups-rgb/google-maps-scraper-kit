"""Offline checks for sikkabook_wrapper.py: py sikkabook_test.py"""
import contextlib
import io
import os
import tempfile
import unittest
from unittest import mock

import sikkabook_wrapper as w
from sikkabook_countries import COUNTRIES, normalize_phone
from sikkabook_xlsx import read_xlsx, write_xlsx

GHANA = os.path.join(w.ROOT, "input", "input_ghana.txt")
GLOBAL = os.path.join(w.ROOT, "input", "input_global.txt")


def plan(*argv):
    return w.build_plan(w.parser().parse_args(list(argv)))


def lead(**kw):
    d = dict.fromkeys(w.COLUMNS)
    d.update(Country="Ghana", City="Accra", Category="Boutiques", Source="Google Maps")
    d.update(kw)
    d["Lead_Key"] = w.lead_key(d)
    return d


class Phones(unittest.TestCase):
    def test_ghana(self):
        for raw in ("024 123 4567", "0241234567", "+233 24 123 4567", "00233241234567",
                    "233241234567", "241234567", "+233 (0)24 123 4567", "024 123 4567 / 020 111 2222"):
            self.assertEqual(normalize_phone(raw, "Ghana"), "233241234567", raw)

    def test_world(self):
        cases = [("US", "(512) 555-0100", "15125550100"), ("US", "1-512-555-0100", "15125550100"),
                 ("GB", "020 7946 0958", "442079460958"), ("IN", "098765 43210", "919876543210"),
                 ("IN", "9198765432", "919198765432"), ("IN", "919876543210", "919876543210"),
                 ("IT", "06 6982 1234", "390669821234"), ("RU", "8 (495) 123-45-67", "74951234567"),
                 ("KE", "0712 345678", "254712345678"), ("NG", "0803 123 4567", "2348031234567"),
                 ("CI", "07 07 12 34 56", "2250707123456"), ("GH", "+44 20 7946 0958", "442079460958")]
        for c, raw, want in cases:
            self.assertEqual(normalize_phone(raw, c), want, raw)

    def test_missing(self):
        for raw in ("", None, "N/A", "123", "0000000000"):
            self.assertIsNone(normalize_phone(raw, "Ghana"))


class Planning(unittest.TestCase):
    def test_ghana(self):
        p = plan("--input", GHANA)
        self.assertEqual(len(p.queries), 60)
        self.assertEqual(p.queries[0].text, "Provision Stores in Accra Ghana")
        self.assertEqual(p.output, os.path.normpath(os.path.join(w.ROOT, "output", "sikkabook_ghana_shops_leads.xlsx")))
        self.assertEqual(p.skipped_sources, ["Go Africa Online", "BusinessGhana"])
        self.assertTrue(p.require_email and p.require_phone)
        self.assertTrue(all(q.coords for q in p.queries))

    def test_overrides(self):
        p = plan("--input", GHANA, "--category", "Cafes", "--country", "ke", "--city", "Nairobi",
                 "--max-results", "7", "--project-name", "other")
        self.assertEqual([q.text for q in p.queries], ["Cafes in Nairobi Kenya"])
        self.assertEqual(p.max_results, 7)
        self.assertEqual(p.output, w.default_output("other"))

    def test_global(self):
        with self.assertRaises(w.ConfigError):
            plan("--input", GLOBAL)
        self.assertEqual(len(plan("--input", GLOBAL, "--category", "Gyms").queries), 10)
        p = plan("--input", GLOBAL, "--category", "Gyms", "--country", "Kenya")
        self.assertEqual(p.queries[0].text, "Gyms in Nairobi Kenya")
        self.assertEqual(len(p.queries), 5)
        self.assertEqual(plan("--input", GLOBAL, "--category", "Gyms", "--city", "Lagos").queries[0].text,
                         "Gyms in Lagos Nigeria")
        self.assertTrue(all(iso in COUNTRIES and w.lookup_city(c, iso) for iso, c in w.GLOBAL_PRESET))

    def test_bad_project(self):
        with self.assertRaises(w.ConfigError):
            plan("--input", GHANA, "--project-name", "../x")


class Leads(unittest.TestCase):
    def test_mapping_keeps_blanks(self):
        q = plan("--input", GHANA).queries[0]
        d = w.to_lead({"title": "Ama Shop", "instagram": "https://instagram.com/ama",
                       "facebook": "https://facebook.com/ama"}, q, w.COLUMNS)
        self.assertEqual(list(d), w.COLUMNS)
        self.assertIsNone(d["Email"])
        self.assertIsNone(d["Phone_WhatsApp"])
        self.assertEqual(d["Social_Link"], "https://instagram.com/ama; https://facebook.com/ama")
        self.assertEqual(d["Lead_Key"], "ama shop|accra")

    def test_tiers(self):
        self.assertEqual(lead(Phone_WhatsApp="233241234567", Business_Name="A")["Lead_Key"], "233241234567")
        self.assertEqual(lead(Business_Name="A B")["Lead_Key"], "a b|accra")
        self.assertEqual(lead(Website="https://X.com")["Lead_Key"], "https://x.com")
        self.assertEqual(lead(Social_Link="https://x.com/A; https://fb.com/a")["Lead_Key"], "https://x.com/a")

    def test_merge(self):
        old = lead(Business_Name="Kofi", Phone_WhatsApp="233241234567")
        book = w.LeadBook([old, lead(Business_Name="Esi")])
        book.merge([lead(Business_Name="Other", Phone_WhatsApp="233241234567", Source="BusinessGhana"),
                    lead(Business_Name="KOFI", Source="Go Africa Online"),
                    lead(Business_Name="Esi", Phone_WhatsApp="233201111111"),
                    lead(Business_Name="Kofi", Phone_WhatsApp="233209999999")])
        self.assertEqual((book.added, book.duplicates, len(book.rows)), (1, 3, 3))
        self.assertEqual(book.rows[0]["Business_Name"], "Kofi")
        self.assertEqual(book.rows[0]["Source"], "Google Maps; BusinessGhana; Go Africa Online")
        self.assertIsNone(book.rows[1]["Phone_WhatsApp"])

    def test_spread_keeps_later_cities(self):
        rows = ([lead(City="Accra", Business_Name=f"A{i}", Phone_WhatsApp=f"2332412345{i:02d}") for i in range(6)]
                + [lead(City="Kumasi", Business_Name=f"K{i}", Phone_WhatsApp=f"2332012345{i:02d}") for i in range(6)]
                + [lead(City="Tamale", Business_Name=f"T{i}", Phone_WhatsApp=f"2332612345{i:02d}") for i in range(6)])
        first = w.round_robin(rows, 6, ["Accra", "Kumasi", "Tamale"])
        self.assertEqual([r["City"] for r in first], ["Accra", "Kumasi", "Tamale"] * 2)
        second = w.spread_keep(rows, first, 12, ["Accra", "Kumasi", "Tamale"])
        self.assertEqual(len(second), 12)
        self.assertEqual(len({r["Lead_Key"] for r in second}), 12)
        self.assertEqual({r["City"] for r in second}, {"Accra", "Kumasi", "Tamale"})


class EndToEnd(unittest.TestCase):
    def test_append_runs(self):
        scraper = w.load_scraper()
        accra = ["Provision Stores in Accra Ghana", "Pharmacy Stores in Accra Ghana",
                 "General Stores in Accra Ghana", "Boutiques in Accra Ghana",
                 "Hardware Shops in Accra Ghana", "Supermarkets in Accra Ghana"]
        rows = [{"input_id": accra[0], "place_id": str(i), "title": f"=Shop & <{i}>",
                 "phone": f"024 000 000{i}", "website": "https://shop.example"} for i in range(5)]
        rows.append({"input_id": accra[0], "place_id": "9", "title": "No Mail",
                     "phone": "024 000 0009", "website": "https://shop.example"})

        def fake_job(body):
            self.assertEqual((body["country"], body["depth"], body["keywords"]),
                             ("gh", 2, accra))
            return "job", [dict(r) for r in rows]

        def fake_emails(todo, *a, **k):
            for r in todo:
                if r.get("title") != "No Mail":
                    r["emails"] = "shop@example.com"

        def fake_socials(todo, *a, **k):
            for r in todo:
                r["instagram"] = "https://instagram.com/shop"

        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(w, "load_scraper", return_value=scraper), \
                mock.patch.object(w, "ensure_engine"), mock.patch.object(scraper, "run_job", fake_job), \
                mock.patch.object(scraper, "enrich_emails", fake_emails), mock.patch.object(scraper, "enrich_sites", fake_socials), \
                contextlib.redirect_stdout(io.StringIO()):
            out = os.path.join(tmp, "t.xlsx")
            argv = ["--input", GHANA, "--city", "Accra", "--output", out]
            self.assertEqual(w.main(argv + ["--dry-run"]), 0)
            self.assertFalse(os.path.exists(out))
            self.assertEqual(w.main(argv + ["--max-results", "2"]), 0)
            first = read_xlsx(out)
            self.assertEqual(first[0], w.COLUMNS)
            self.assertEqual(first[1], ["Ghana", "Accra", "Provision Stores", "=Shop & <0>", "233240000000",
                                        "shop@example.com", "https://shop.example",
                                        "https://instagram.com/shop", "Google Maps", "233240000000"])
            self.assertEqual(len(first), 3)
            self.assertTrue(all(row[5] != "N/A" and row[4] != "N/A" for row in first[1:]))
            self.assertEqual(w.main(argv + ["--max-results", "4"]), 0)
            second = read_xlsx(out)
            self.assertEqual(second[:3], first)
            self.assertEqual(len(second), 5)
            write_xlsx(out, ["Something"], [["else"]])
            with self.assertRaises(w.ConfigError):
                w.load_existing(out)


if __name__ == "__main__":
    unittest.main()
