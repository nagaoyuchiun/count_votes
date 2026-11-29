"""Build the navigation SVG from the NLSC COUNTY_MOI_1140318 SHP archive.

Run: python scripts/build_map.py path/to/nlsc-county.zip
No third-party packages or network access are necessary.
"""
import argparse
import hashlib
import math
import struct
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
SOURCE = "https://data.gov.tw/dataset/7442"
LICENSE = "https://data.gov.tw/license"
SVG = "http://www.w3.org/2000/svg"
ET.register_namespace("", SVG)

# Points in TWD97 longitude/latitude. Label baselines run north to south.
CALLOUTS = {
    # county code: (longitude, latitude, label x, label y, text-anchor)
    "68000": (121.20, 24.96, 164, 40, "end"),
    "10018": (120.95, 24.80, 164, 62, "end"),
    "10004": (121.13, 24.72, 164, 84, "end"),
    "10005": (120.89, 24.54, 164, 106, "end"),
    "66000": (120.76, 24.21, 164, 128, "end"),
    "10007": (120.47, 23.99, 164, 150, "end"),
    "10009": (120.40, 23.70, 164, 172, "end"),
    "10010": (120.27, 23.47, 164, 194, "end"),
    "10020": (120.45, 23.48, 164, 216, "end"),
    "67000": (120.29, 23.15, 164, 242, "end"),
    "64000": (120.36, 22.75, 164, 271, "end"),
    "10013": (120.59, 22.43, 164, 312, "end"),
    "10017": (121.73, 25.12, 404, 19, "start"),
    "63000": (121.56, 25.09, 404, 41, "start"),
    "65000": (121.75, 24.98, 404, 63, "start"),
    "10002": (121.72, 24.67, 404, 91, "start"),
    "10008": (120.97, 23.86, 404, 153, "start"),
    "10015": (121.45, 23.70, 404, 185, "start"),
    "10014": (121.12, 22.84, 404, 277, "start"),
}

# Insets use independent scales. Kinmen's Wuqiu is outside the main island group.
INSETS = {
    "09007": (66, (119.88, 25.91, 120.53, 26.42)),
    "09020": (155, (118.12, 24.32, 118.50, 24.54)),
    "10016": (244, (119.30, 23.18, 119.74, 23.83)),
}
EXTENT = (119.97, 21.72, 122.02, 25.33)
TONES = ("#bad6cb", "#a4c8bb", "#cce0d6", "#b2cfc3")
STYLE = """
.tw-county-map .tw-county {cursor:pointer;color:#264b41}
.tw-county-map .tw-land {stroke:#55796d;stroke-width:.52;stroke-linejoin:round;fill-rule:evenodd}
.tw-county-map .tw-label {font:500 14.5px system-ui,"Microsoft JhengHei",sans-serif;fill:currentColor}
.tw-county-map .tw-line {fill:none;stroke:#829e93;stroke-width:.7;pointer-events:none}
.tw-county-map .tw-dot {fill:#486c60;pointer-events:none}
.tw-county-map .tw-inset {fill:#f8fbf9;stroke:#c9dbd2;stroke-width:.8}
.tw-county-map .tw-county.is-risk {color:#783803}
.tw-county-map .tw-county.is-risk .tw-land {fill:#e6ad78}
.tw-county-map .tw-county:hover,.tw-county-map .tw-county:focus-visible {color:#134c40;outline:none}
.tw-county-map .tw-county:hover .tw-label,.tw-county-map .tw-county:focus-visible .tw-label {font-weight:750;text-decoration:underline}
.tw-county-map .tw-county:hover .tw-land,.tw-county-map .tw-county:focus-visible .tw-land {fill:#65aa98;stroke:#205d4c;stroke-width:1.6}
"""


def element(parent, name, **attrs):
    return ET.SubElement(parent, f"{{{SVG}}}{name}", {k: str(v) for k, v in attrs.items()})


def read_counties(archive):
    with zipfile.ZipFile(archive) as z:
        dbf = z.read(next(name for name in z.namelist() if name.endswith(".dbf")))
        shp = z.read(next(name for name in z.namelist() if name.endswith(".shp")))
    header, length = struct.unpack_from("<HH", dbf, 8)
    fields = [(dbf[i:i + 11].rstrip(b"\0").decode(), dbf[i + 16])
              for i in range(32, header - 1, 32)]
    offset = 100
    result = {}
    for idx in range(struct.unpack_from("<I", dbf, 4)[0]):
        data = header + idx * length + 1
        record = {}
        for key, width in fields:
            record[key] = dbf[data:data + width].decode("utf-8").strip()
            data += width
        record_no, words = struct.unpack_from(">ii", shp, offset)
        assert record_no == idx + 1 and struct.unpack_from("<I", shp, offset + 8)[0] == 5
        start = offset + 8
        parts, total = struct.unpack_from("<II", shp, start + 36)
        starts = [*struct.unpack_from(f"<{parts}I", shp, start + 44), total]
        point_bytes = start + 44 + 4 * parts
        points = list(struct.iter_unpack("<dd", shp[point_bytes:point_bytes + 16 * total]))
        rings = [points[left:right] for left, right in zip(starts, starts[1:])]
        result[record["COUNTYCODE"]] = (record["COUNTYNAME"], rings)
        offset += 8 + 2 * words
    assert set(result) == CALLOUTS.keys() | INSETS.keys()
    return result


def simplify(points, tolerance):
    """Douglas–Peucker simplification in final SVG units."""
    if len(points) < 3:
        return points
    x0, y0 = points[0]
    x1, y1 = points[-1]
    dx, dy = x1 - x0, y1 - y0
    span = dx * dx + dy * dy
    greatest, split = 0, 0
    for i, (x, y) in enumerate(points[1:-1], 1):
        t = min(1, max(0, ((x - x0) * dx + (y - y0) * dy) / span)) if span else 0
        distance = (x - x0 - dx * t) ** 2 + (y - y0 - dy * t) ** 2
        if distance > greatest:
            greatest, split = distance, i
    if greatest <= tolerance ** 2:
        return [points[0], points[-1]]
    return simplify(points[:split + 1], tolerance)[:-1] + simplify(points[split:], tolerance)


def inside_ring(x, y, ring):
    inside = False
    for (x0, y0), (x1, y1) in zip(ring, ring[1:]):
        if (y0 > y) != (y1 > y) and x < x0 + (x1 - x0) * (y - y0) / (y1 - y0):
            inside = not inside
    return inside


def map_projection(extent, box):
    lon0, lat0, lon1, lat1 = extent
    x, y, width, height = box
    cos_lat = math.cos(math.radians((lat0 + lat1) / 2))
    scale = min(width / ((lon1 - lon0) * cos_lat), height / (lat1 - lat0))
    return lambda lon, lat: (
        x + width / 2 + (lon - (lon0 + lon1) / 2) * scale * cos_lat,
        y + height / 2 - (lat - (lat0 + lat1) / 2) * scale,
    )


def path_data(rings, extent, project):
    west, south, east, north = extent
    paths = []
    for ring in rings:
        # Select whole island polygons by their first point to avoid clipping the coastline.
        lon, lat = ring[0]
        if not (west <= lon <= east and south <= lat <= north):
            continue
        points = simplify([project(*p) for p in ring], .23)
        if len(points) < 4:
            continue
        paths.append("M" + " ".join(f"{x:.1f},{y:.1f}" for x, y in points[:-1]) + "Z")
    assert paths
    return "".join(paths)


def build(archive, out):
    counties = read_counties(archive)
    root = ET.Element(f"{{{SVG}}}svg", {"viewBox": "0 0 458 386", "class": "tw-county-map",
                                        "role": "group", "aria-labelledby": "tw-map-title tw-map-desc"})
    element(root, "title", id="tw-map-title").text = "臺灣縣市導覽地圖"
    element(root, "desc", id="tw-map-desc").text = "選取縣市以查看投開票所。連江、金門、澎湖另設獨立比例尺的小圖。"
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    element(root, "metadata").text = (f"來源：內政部國土測繪中心 1140318 版直轄市、縣市界線（TWD97 經緯度）。{SOURCE} "
        f"政府資料開放授權條款第 1 版：{LICENSE}。改作：簡化縣界與海岸、離島另框、部分小島省略。原始檔 SHA-256：{digest}")
    element(root, "style").text = STYLE
    main_projection = map_projection(EXTENT, (171, 8, 207, 374))
    leaders = []
    for i, (code, (name, rings)) in enumerate(counties.items()):
        link = element(root, "a", **{"class": "tw-county", "data-code": code, "aria-label": name,
                       "href": "#county/" + code, "target": "_top"})
        element(link, "title").text = name
        if code in INSETS:
            top, extent = INSETS[code]
            element(link, "rect", x=6, y=top, width=89, height=76, rx=8, **{"class": "tw-inset"})
            project = map_projection(extent, (14, top + 5, 73, 45))
            tx, ty, anchor = 50.5, top + 67, "middle"
        else:
            extent, project = EXTENT, main_projection
            lon, lat, tx, ty, anchor = CALLOUTS[code]
            assert sum(inside_ring(lon, lat, ring) for ring in rings) % 2 == 1, name
            x, y = project(lon, lat)
            direction = 1 if anchor == "end" else -1
            end_x = tx + direction * 5
            elbow = min(abs(x - end_x) * .5, 32)
            leaders.append((x, y, end_x + direction * elbow, ty - 4.5, end_x))
        element(link, "path", d=path_data(rings, extent, project), fill=TONES[i % len(TONES)], **{"class": "tw-land"})
        label_left = tx - 47 if anchor == "end" else tx
        if code not in INSETS:
            element(link, "rect", x=label_left - 3, y=ty - 16, width=51, height=21, fill="transparent")
        element(link, "text", x=tx, y=ty, **{"class": "tw-label", "text-anchor": anchor}).text = name
    layer = element(root, "g", **{"pointer-events": "none", "aria-hidden": "true"})
    for x, y, elbow, line_y, end in leaders:
        element(layer, "path", d=f"M{x:.1f},{y:.1f} L{elbow:.1f},{line_y:.1f} H{end:.1f}", **{"class": "tw-line"})
        element(layer, "circle", cx=f"{x:.1f}", cy=f"{y:.1f}", r=1.6, **{"class": "tw-dot"})
    out.parent.mkdir(parents=True, exist_ok=True)
    ET.ElementTree(root).write(out, encoding="utf-8", xml_declaration=False)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("--output", type=Path, default=ROOT / "site" / "dist" / "map.svg")
    args = parser.parse_args()
    build(args.archive, args.output)
