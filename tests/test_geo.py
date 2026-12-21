"""坐标系换算与地图链接的测试。

照片 EXIF 里的坐标是 WGS-84，而高德/百度用的是 GCJ-02；直接把 WGS-84 丢给高德
会偏 300~700 米，所以这里要确保换算和链接都正确。
"""

from __future__ import annotations

import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from geo import (  # noqa: E402
    DEFAULT_MAP_PROVIDER,
    gcj02_to_bd09,
    gcj02_to_wgs84,
    map_link,
    map_provider_label,
    out_of_china,
    wgs84_to_gcj02,
)

# 用之前那张杭州照片的真实 EXIF 坐标做基准
HANGZHOU_WGS84 = (30.256125, 120.158853)
HANGZHOU_GCJ02 = (30.253788, 120.163535)


class ConversionTests(unittest.TestCase):

    def test_wgs84_to_gcj02_known_point(self):
        latitude, longitude = wgs84_to_gcj02(*HANGZHOU_WGS84)
        self.assertAlmostEqual(latitude, HANGZHOU_GCJ02[0], places=4)
        self.assertAlmostEqual(longitude, HANGZHOU_GCJ02[1], places=4)

    def test_offset_is_in_expected_range(self):
        """中国大陆的偏移量应在几百米量级；太小说明没换算，太大说明算错了。"""
        converted = wgs84_to_gcj02(*HANGZHOU_WGS84)
        meters = ((converted[0] - HANGZHOU_WGS84[0]) ** 2
                  + (converted[1] - HANGZHOU_WGS84[1]) ** 2) ** 0.5 * 111000
        self.assertGreater(meters, 300)
        self.assertLess(meters, 800)

    def test_outside_china_is_untouched(self):
        tokyo = (35.681236, 139.767125)
        self.assertTrue(out_of_china(*tokyo))
        self.assertEqual(wgs84_to_gcj02(*tokyo), tokyo)
        self.assertEqual(gcj02_to_wgs84(*tokyo), tokyo)

    def test_round_trip_returns_original(self):
        back = gcj02_to_wgs84(*wgs84_to_gcj02(*HANGZHOU_WGS84))
        self.assertAlmostEqual(back[0], HANGZHOU_WGS84[0], places=6)
        self.assertAlmostEqual(back[1], HANGZHOU_WGS84[1], places=6)

    def test_bd09_is_further_than_gcj02(self):
        gcj = wgs84_to_gcj02(*HANGZHOU_WGS84)
        bd = gcj02_to_bd09(*gcj)
        self.assertGreater(abs(bd[0] - HANGZHOU_WGS84[0]), abs(gcj[0] - HANGZHOU_WGS84[0]))


class MapLinkTests(unittest.TestCase):

    def test_amap_is_default_and_uses_gcj02(self):
        self.assertEqual(DEFAULT_MAP_PROVIDER, "amap")
        link = map_link(*HANGZHOU_WGS84)
        self.assertTrue(link.startswith("https://uri.amap.com/marker?"))
        self.assertIn("coordinate=gaode", link)
        position = re.search(r"position=([-\d.]+),([-\d.]+)", link)
        self.assertIsNotNone(position, f"链接里没有 position：{link}")
        longitude, latitude = (float(value) for value in position.groups())
        # 高德要求“经度,纬度”，而且必须是换算后的 GCJ-02
        self.assertAlmostEqual(latitude, HANGZHOU_GCJ02[0], places=5)
        self.assertAlmostEqual(longitude, HANGZHOU_GCJ02[1], places=5)

    def test_baidu_link_declares_gcj02(self):
        link = map_link(*HANGZHOU_WGS84, provider="baidu")
        self.assertTrue(link.startswith("https://api.map.baidu.com/marker?"))
        self.assertIn("coord_type=gcj02", link)
        location = re.search(r"location=([-\d.]+),([-\d.]+)", link)
        self.assertAlmostEqual(float(location.group(1)), HANGZHOU_GCJ02[0], places=5)
        self.assertAlmostEqual(float(location.group(2)), HANGZHOU_GCJ02[1], places=5)

    def test_osm_keeps_original_coordinates(self):
        link = map_link(*HANGZHOU_WGS84, provider="osm")
        self.assertIn("www.openstreetmap.org", link)
        self.assertIn(f"mlat={HANGZHOU_WGS84[0]:.6f}", link)
        self.assertIn(f"mlon={HANGZHOU_WGS84[1]:.6f}", link)

    def test_missing_coordinates_produce_empty_link(self):
        self.assertEqual(map_link("", ""), "")
        self.assertEqual(map_link("30.256125", ""), "")
        self.assertEqual(map_link("abc", "120.1"), "")
        self.assertEqual(map_link(None, None), "")

    def test_labels(self):
        self.assertEqual(map_provider_label("amap"), "高德地图")
        self.assertEqual(map_provider_label("baidu"), "百度地图")
        self.assertEqual(map_provider_label("osm"), "OpenStreetMap")
        self.assertEqual(map_provider_label("unknown"), "高德地图")


if __name__ == "__main__":
    unittest.main(verbosity=2)
