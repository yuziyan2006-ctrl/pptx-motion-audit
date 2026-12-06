import contextlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT / "skills" / "pptx-motion-audit" / "scripts"))
sys.path.insert(0,str(ROOT / "examples"))
from audit import PackageError, inspect, main, target_of
from demo_package import make_demo


class AuditTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "fixture.pptx"

    def test_presentation_relation_order_not_filename_order(self):
        make_demo(self.path)
        report = inspect(self.path)
        first, second = report["slides"]
        self.assertTrue(first["part"].endswith("slide9.xml"))
        self.assertTrue(second["part"].endswith("slide3.xml"))
        self.assertEqual(second["morph"],[{"branch":"Choice","mode":"byObject"}])
        self.assertEqual(second["fallback"],["fade"])
        self.assertEqual(second["explicit_same_type_pairs_from_previous"],1)
        self.assertEqual(report["playback"],"not_tested")

    def test_invalid_morph_effect(self):
        make_demo(self.path, morph="wrong")
        self.assertEqual(inspect(self.path)["errors"][0]["code"], "invalid_morph_option")

    def test_missing_morph_is_only_failure_when_required(self):
        make_demo(self.path,morph=None)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            self.assertEqual(main([str(self.path)]),0)
        self.assertEqual(json.loads(buf.getvalue())["slides_with_morph"],0)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            self.assertEqual(main([str(self.path),"--require-morph"]),2)
        self.assertEqual(json.loads(buf.getvalue())["errors"][0]["code"],"morph_required_but_not_found")

    def test_duplicate_names_and_missing_timing_target(self):
        make_demo(self.path, duplicates=True, timing=999)
        report=inspect(self.path)
        self.assertEqual(report["slides"][1]["explicit_same_type_pairs_from_previous"],0)
        self.assertEqual({v["code"] for v in report["warnings"]},
                         {"duplicate_forced_morph_names","timing_target_not_found"})

    def test_same_name_different_object_types(self):
        make_demo(self.path,mismatch=True)
        obj=inspect(self.path)["slides"][1]
        self.assertEqual(obj["explicit_same_type_pairs_from_previous"],0)
        self.assertTrue(any(v["code"]=="forced_name_object_type_mismatch" for v in inspect(self.path)["warnings"]))

    def test_external_media_never_loaded_and_url_not_reported(self):
        make_demo(self.path,media="external")
        report=inspect(self.path)
        self.assertEqual(report["slides"][1]["media_references"][0]["status"],"external_not_opened")
        self.assertNotIn("example.invalid",json.dumps(report))

    def test_present_media_only_checks_part_existence(self):
        make_demo(self.path,media="present",timing=2)
        self.assertEqual(inspect(self.path)["slides"][1]["media_references"][0]["status"],"embedded_part_present")

    def test_broken_media_reference(self):
        make_demo(self.path,media="missing")
        self.assertEqual(inspect(self.path)["errors"][0]["code"],"missing_media_reference")

    def test_broken_slide_relationship(self):
        make_demo(self.path, second_rel="slides/nonexistent.xml")
        with self.assertRaisesRegex(PackageError,"part not found"):
            inspect(self.path)

    def test_rejects_dtd(self):
        make_demo(self.path,invalid_xml=True)
        with self.assertRaisesRegex(PackageError,"DTD"):
            inspect(self.path)

    def test_internal_targets_do_not_escape_package(self):
        for invalid in ("../../outside", "%2e%2e/%2e%2e/outside", "https://example.invalid/", "//host/path"):
            with self.subTest(invalid=invalid), self.assertRaises(PackageError):
                target_of("ppt/main.xml",invalid)
        self.assertEqual(target_of("ppt/slides/slide3.xml","../media/demo.mp4"),"ppt/media/demo.mp4")

    def test_read_only_cli_for_invalid_package(self):
        with ZipFile(self.path,"x") as z:
            z.writestr("unrelated","nothing here")
        before=self.path.read_bytes()
        buf=io.StringIO()
        with contextlib.redirect_stdout(buf):
            self.assertEqual(main([str(self.path)]),2)
        self.assertEqual(json.loads(buf.getvalue())["status"],"unreadable")
        self.assertEqual(self.path.read_bytes(),before)


if __name__ == "__main__":
    unittest.main()
