#!/usr/bin/env python3
"""Unit tests for build_db.py data normalization, schema validation & CSS minification."""
import json
import tempfile
import unittest
from pathlib import Path

import build_db


class TestBuildDb(unittest.TestCase):
    def test_normalize_prop_tags(self) -> None:
        self.assertEqual(build_db.normalize_prop_tags(""), "無")
        self.assertEqual(build_db.normalize_prop_tags("無"), "無")
        self.assertEqual(
            build_db.normalize_prop_tags("紙杯, 水槍, 水桶, 紙杯, 抹布, 毛巾"),
            "杯子, 噴水器/水槍, 臉盆/水桶, 海綿/抹布",
        )

    def test_minify_css(self) -> None:
        raw = "/* comment */\n  .a  {  color:  red; }\n\n  /* multi\nline */\n.b{display:none}"
        self.assertEqual(build_db._minify_css(raw), ".a { color: red; }\n.b{display:none}")

    def test_load_and_validate_master_games_valid(self) -> None:
        games = build_db.load_and_validate_master_games(build_db.BASE_DIR)
        self.assertEqual(len(games), 152)

    def test_load_and_validate_rejects_bad_schema(self) -> None:
        valid_games = build_db.load_and_validate_master_games(build_db.BASE_DIR)
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            # Missing file
            with self.assertRaises(FileNotFoundError):
                build_db.load_and_validate_master_games(tmp_dir)
            # Duplicate name
            dup = [dict(g) for g in valid_games]
            dup[1]["標準遊戲名稱"] = dup[0]["標準遊戲名稱"]
            (tmp_dir / "games_master.json").write_text(json.dumps(dup, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                build_db.load_and_validate_master_games(tmp_dir)
            # Invalid category
            bad_cat = [dict(g) for g in valid_games]
            bad_cat[0]["遊戲類型"] = "不存在類型"
            (tmp_dir / "games_master.json").write_text(json.dumps(bad_cat, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                build_db.load_and_validate_master_games(tmp_dir)


if __name__ == "__main__":
    unittest.main(verbosity=2)
