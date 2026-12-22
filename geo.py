# SPDX-License-Identifier: GPL-3.0-or-later
"""坐标系换算与地图链接生成。

照片 EXIF 里的经纬度是 **WGS-84**（GPS 卫星原始坐标，国际通用）。
国内地图服务用的是加密偏移过的坐标系：

* 高德 / 腾讯 / 苹果地图（中国大陆）→ **GCJ-02**，俗称“火星坐标”
* 百度地图 → **BD-09**（在 GCJ-02 基础上再偏一次）
* OpenStreetMap / Google（境外）→ WGS-84

把 WGS-84 的数值直接丢给高德，位置会偏 300~700 米；所以这里先把坐标换算成
目标地图自己的坐标系，再拼链接，点开就是准确位置。
"""

from __future__ import annotations

import math
from urllib.parse import quote

# 各坐标系名称（供外部判断当前使用的是哪一套）
WGS84 = "wgs84"
GCJ02 = "gcj02"
BD09 = "bd09"

# 支持的地图服务：键 -> 界面/报告里显示的名字
MAP_PROVIDERS: dict[str, str] = {
    "amap": "高德地图",
    "baidu": "百度地图",
    "osm": "OpenStreetMap",
}
DEFAULT_MAP_PROVIDER = "amap"

# 国内常用的克拉索夫斯基椭球参数（GCJ-02 换算用）
_EARTH_AXIS = 6378245.0
_ECCENTRICITY_SQUARED = 0.00669342162296594323


def _transform_latitude(x: float, y: float) -> float:
    result = -100.0 + 2.0 * x + 3.0 * y + 0.2 * y * y + 0.1 * x * y + 0.2 * math.sqrt(abs(x))
    result += (20.0 * math.sin(6.0 * x * math.pi) + 20.0 * math.sin(2.0 * x * math.pi)) * 2.0 / 3.0
    result += (20.0 * math.sin(y * math.pi) + 40.0 * math.sin(y / 3.0 * math.pi)) * 2.0 / 3.0
    result += (160.0 * math.sin(y / 12.0 * math.pi) + 320 * math.sin(y * math.pi / 30.0)) * 2.0 / 3.0
    return result


def _transform_longitude(x: float, y: float) -> float:
    result = 300.0 + x + 2.0 * y + 0.1 * x * x + 0.1 * x * y + 0.1 * math.sqrt(abs(x))
    result += (20.0 * math.sin(6.0 * x * math.pi) + 20.0 * math.sin(2.0 * x * math.pi)) * 2.0 / 3.0
    result += (20.0 * math.sin(x * math.pi) + 40.0 * math.sin(x / 3.0 * math.pi)) * 2.0 / 3.0
    result += (150.0 * math.sin(x / 12.0 * math.pi) + 300.0 * math.sin(x / 30.0 * math.pi)) * 2.0 / 3.0
    return result


def out_of_china(latitude: float, longitude: float) -> bool:
    """大致判断是否在中国境外：境外不做偏移（GCJ-02 只在中国大陆生效）。"""
    return not (0.8293 <= latitude <= 55.8271 and 72.004 <= longitude <= 137.8347)


def wgs84_to_gcj02(latitude: float, longitude: float) -> tuple[float, float]:
    """WGS-84（照片里的原始坐标）→ GCJ-02（高德/腾讯用的坐标）。"""
    if out_of_china(latitude, longitude):
        return latitude, longitude
    delta_latitude = _transform_latitude(longitude - 105.0, latitude - 35.0)
    delta_longitude = _transform_longitude(longitude - 105.0, latitude - 35.0)
    radian = latitude / 180.0 * math.pi
    magic = 1 - _ECCENTRICITY_SQUARED * math.sin(radian) ** 2
    sqrt_magic = math.sqrt(magic)
    delta_latitude = (delta_latitude * 180.0) / ((_EARTH_AXIS * (1 - _ECCENTRICITY_SQUARED)) / (magic * sqrt_magic) * math.pi)
    delta_longitude = (delta_longitude * 180.0) / (_EARTH_AXIS / sqrt_magic * math.cos(radian) * math.pi)
    return latitude + delta_latitude, longitude + delta_longitude


def gcj02_to_wgs84(latitude: float, longitude: float) -> tuple[float, float]:
    """GCJ-02 → WGS-84（迭代逼近，用于把国产 App 写入的坐标还原成国际坐标）。"""
    if out_of_china(latitude, longitude):
        return latitude, longitude
    guess_latitude, guess_longitude = latitude, longitude
    for _ in range(10):
        converted_latitude, converted_longitude = wgs84_to_gcj02(guess_latitude, guess_longitude)
        guess_latitude += latitude - converted_latitude
        guess_longitude += longitude - converted_longitude
    return guess_latitude, guess_longitude


def gcj02_to_bd09(latitude: float, longitude: float) -> tuple[float, float]:
    """GCJ-02 → BD-09（百度自己的坐标系）。"""
    z = math.sqrt(longitude * longitude + latitude * latitude) + 0.00002 * math.sin(latitude * math.pi * 3000.0 / 180.0)
    theta = math.atan2(latitude, longitude) + 0.000003 * math.cos(longitude * math.pi * 3000.0 / 180.0)
    return z * math.sin(theta) + 0.006, z * math.cos(theta) + 0.0065


def distance_meters(first: tuple[float, float], second: tuple[float, float]) -> float:
    """两个经纬度点之间的距离（米），用来检查偏移量。"""
    radius = 6371008.8
    phi1, phi2 = math.radians(first[0]), math.radians(second[0])
    delta_phi = phi2 - phi1
    delta_lambda = math.radians(second[1] - first[1])
    haversine = (math.sin(delta_phi / 2) ** 2
                 + math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2) ** 2)
    return 2 * radius * math.asin(math.sqrt(haversine))


def parse_coordinate(value: object) -> float | None:
    """把字段里的坐标文本解析成浮点数；解析不了返回 None。"""
    try:
        return float(str(value).strip())
    except (TypeError, ValueError):
        return None


def map_link(latitude: object, longitude: object, provider: str = DEFAULT_MAP_PROVIDER) -> str:
    """按指定地图服务生成位置链接；缺少坐标时返回空字符串。

    ``latitude`` / ``longitude`` 是照片里读到的 WGS-84 数值（字符串或浮点均可）。
    """
    latitude_value = parse_coordinate(latitude)
    longitude_value = parse_coordinate(longitude)
    if latitude_value is None or longitude_value is None:
        return ""
    provider = (provider or DEFAULT_MAP_PROVIDER).lower()
    title = quote("照片位置")

    if provider == "osm":
        # OpenStreetMap 用的就是 WGS-84，不需要换算
        return (f"https://www.openstreetmap.org/?mlat={latitude_value:.6f}"
                f"&mlon={longitude_value:.6f}#map=17/{latitude_value:.6f}/{longitude_value:.6f}")

    # 高德、百度都用 GCJ-02 作为输入（百度接口里用 coord_type 说明）
    gcj_latitude, gcj_longitude = wgs84_to_gcj02(latitude_value, longitude_value)
    if provider == "baidu":
        return (f"https://api.map.baidu.com/marker?location={gcj_latitude:.6f},{gcj_longitude:.6f}"
                f"&title={title}&content=&output=html&coord_type=gcj02")
    # 默认高德：position 是“经度,纬度”的顺序，别写反
    return (f"https://uri.amap.com/marker?position={gcj_longitude:.6f},{gcj_latitude:.6f}"
            f"&name={title}&coordinate=gaode&callnative=0&src=exif-to-docx")


def map_provider_label(provider: str) -> str:
    """地图列的显示文字。"""
    return MAP_PROVIDERS.get((provider or DEFAULT_MAP_PROVIDER).lower(), MAP_PROVIDERS[DEFAULT_MAP_PROVIDER])
