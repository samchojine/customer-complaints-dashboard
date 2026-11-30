#!/usr/bin/env python3
import argparse
import json
import re
import shutil
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from PIL import Image, ImageOps


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "etc": "http://www.wps.cn/officeDocument/2017/etCustomData",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}

MODEL_ALIASES = {
    "P130B": "ITPP130B",
    "ITPP130B, MUNBYN App": "ITPP130B",
    "P129B": "ITPP129B",
    "941BP": "ITPP941BP",
}
UNKNOWN_MODELS = {"", "/", "-", "Not yet provided", "MUNBYN App"}


def normalize_model(value):
    text = "" if value is None else str(value).strip()
    if text in MODEL_ALIASES:
        return MODEL_ALIASES[text]
    if text in UNKNOWN_MODELS:
        return "型号未提供"
    return text


def clean_text(value):
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n").strip()
    if text in {"/", "-"}:
        return ""
    text = re.sub(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", "[邮箱已隐藏]", text)
    text = re.sub(r"(?<!\w)\+\d[\d\s().-]{7,}\d", "[电话号码已隐藏]", text)
    text = re.sub(r"(?im)^\s*SN\s*[：:]\s*\S+\s*$", "SN：[已隐藏]", text)
    return text


def first_match(patterns, text):
    for pattern in patterns:
        match = re.search(pattern, text, re.I)
        if match:
            value = match.group(1).strip(" \t。；;,，")
            if value and value not in {"/", "-"}:
                return value
    return ""


def extract_metadata(device_info, complaint):
    text = f"{device_info}\n{complaint}"
    app_version = first_match([
        r"(?:应用|APP|App)版本(?:号)?\s*[：:]\s*([^\n]+)",
        r"(?<!固件)(?<!系统)版本(?:号)?\s*[：:]\s*(v?\d+(?:\.\d+){1,3}(?:\s*\(\d+\))?)",
        r"\b(v\d+(?:\.\d+){1,3}(?:\s*\(\d+\))?)\b",
    ], text)
    phone_model = first_match([
        r"手机型号\s*[：:]\s*([^\n]+)",
        r"\b((?:iPhone|iphone)\s*[A-Za-z0-9 ]{1,24})\b",
        r"\b((?:Samsung|Google Pixel|Huawei|Xiaomi|OPPO|VIVO|OnePlus)\s*[A-Za-z0-9 +_-]{1,24})\b",
    ], text)
    os_version = first_match([
        r"(?:手机系统|系统版本)\s*[：:]\s*([^\n]+)",
        r"\b(iOS\s*\d+(?:\.\d+){0,3})\b",
        r"\b(\d+(?:\.\d+){1,3}\s*iOS)\b",
        r"\b(Android\s*\d+(?:\.\d+){0,2})\b",
    ], text)
    firmware = first_match([
        r"固件版本(?:号)?\s*[：:]\s*([^\n]+)",
    ], text)
    return {
        "appVersion": app_version or "未提供",
        "phoneModel": phone_model or "未提供",
        "osVersion": os_version or "未提供",
        "firmware": firmware or "未提供",
    }


def make_title(complaint, model, row_number):
    text = re.sub(r"\s+", " ", complaint).strip()
    text = re.sub(r"^(您好|你好|尊敬的[^：:，,]*[：:，,]?|Hello[,，]?|Hi[,，]?)\s*", "", text, flags=re.I)
    text = text.lstrip("，,：: ")
    if not text:
        return f"{model} 客诉记录 #{row_number}"
    first = re.split(r"[。！？!?\n]", text, maxsplit=1)[0].strip()
    return first if len(first) <= 44 else first[:43] + "…"


def relationship_map(xml_bytes):
    root = ET.fromstring(xml_bytes)
    return {node.attrib["Id"]: node.attrib["Target"] for node in root.findall("pr:Relationship", NS)}


def cell_image_map(archive):
    if "xl/cellimages.xml" not in archive.namelist():
        return {}
    rels = relationship_map(archive.read("xl/_rels/cellimages.xml.rels"))
    root = ET.fromstring(archive.read("xl/cellimages.xml"))
    result = {}
    for item in root.findall("etc:cellImage", NS):
        prop = item.find(".//xdr:cNvPr", NS)
        blip = item.find(".//a:blip", NS)
        if prop is None or blip is None:
            continue
        rel_id = blip.attrib.get(f"{{{NS['r']}}}embed")
        target = rels.get(rel_id)
        if target:
            result[prop.attrib.get("name", "")] = "xl/" + target.lstrip("/")
    return result


def floating_images_by_row(archive):
    result = defaultdict(list)
    drawing = "xl/drawings/drawing1.xml"
    rel_path = "xl/drawings/_rels/drawing1.xml.rels"
    if drawing not in archive.namelist():
        return result
    rels = relationship_map(archive.read(rel_path))
    root = ET.fromstring(archive.read(drawing))
    for anchor in list(root):
        marker = anchor.find("xdr:from", NS)
        blip = anchor.find(".//a:blip", NS)
        if marker is None or blip is None:
            continue
        row_node = marker.find("xdr:row", NS)
        col_node = marker.find("xdr:col", NS)
        if row_node is None or col_node is None:
            continue
        row = int(row_node.text) + 1
        col = int(col_node.text) + 1
        if col < 8:
            continue
        rel_id = blip.attrib.get(f"{{{NS['r']}}}embed")
        target = rels.get(rel_id)
        if target:
            result[row].append("xl/media/" + Path(target).name)
    return result


def export_image(archive, member, assets_dir, cache):
    if member in cache:
        return cache[member]
    source_name = Path(member).stem
    output_name = f"{source_name}.webp"
    output_path = assets_dir / output_name
    with archive.open(member) as source:
        image = Image.open(source)
        image.load()
    image = ImageOps.exif_transpose(image)
    if image.mode not in {"RGB", "RGBA"}:
        image = image.convert("RGBA" if "transparency" in image.info else "RGB")
    image.thumbnail((1600, 1600), Image.Resampling.LANCZOS)
    save_args = {"format": "WEBP", "quality": 80, "method": 6}
    image.save(output_path, **save_args)
    cache[member] = f"assets/{output_name}"
    return cache[member]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--output", type=Path, default=Path("data.js"))
    parser.add_argument("--assets", type=Path, default=Path("assets"))
    parser.add_argument("--exclude-file", type=Path)
    args = parser.parse_args()

    excluded = set()
    if args.exclude_file and args.exclude_file.exists():
        excluded = {
            line.strip() for line in args.exclude_file.read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.lstrip().startswith("#")
        }

    args.assets.mkdir(parents=True, exist_ok=True)
    for old in args.assets.glob("*.webp"):
        old.unlink()

    workbook = load_workbook(args.workbook, data_only=False, read_only=True)
    sheet = workbook["原始客诉整理"]
    records = []
    image_cache = {}

    with zipfile.ZipFile(args.workbook) as archive:
        cell_images = cell_image_map(archive)
        floating = floating_images_by_row(archive)

        for row_number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            date = row[0]
            if not isinstance(date, datetime) or not (datetime(2026, 4, 1) <= date < datetime(2026, 12, 1)):
                continue

            model = normalize_model(row[3])
            complaint = clean_text(row[4])
            category = clean_text(row[5])
            device_info = clean_text(row[6])
            progress = clean_text(row[8])
            followup = clean_text(row[9])
            members = list(floating.get(row_number, []))
            formula = "" if row[7] is None else str(row[7])
            for image_id in re.findall(r'DISPIMG\("([^"]+)"', formula):
                if image_id in cell_images:
                    members.append(cell_images[image_id])

            images = []
            for member in dict.fromkeys(members):
                output_name = f"{Path(member).stem}.webp"
                if output_name in excluded:
                    continue
                if member in archive.namelist():
                    images.append(export_image(archive, member, args.assets, image_cache))

            records.append({
                "id": row_number,
                "date": date.strftime("%Y-%m-%d"),
                "month": date.month,
                "model": model,
                "source": clean_text(row[2]) or "未提供",
                "title": make_title(complaint, model, row_number),
                "complaint": complaint or "未提供",
                "category": category or "未提供",
                "deviceInfo": device_info or "未提供",
                "progress": progress or "未提供",
                "followup": followup or "未提供",
                "metadata": extract_metadata(device_info, complaint),
                "images": images,
            })

    records.sort(key=lambda item: (item["date"], item["id"]), reverse=True)
    payload = "window.COMPLAINT_RECORDS = " + json.dumps(records, ensure_ascii=False, separators=(",", ":")) + ";\n"
    args.output.write_text(payload, encoding="utf-8")
    print(json.dumps({
        "records": len(records),
        "recordsWithImages": sum(bool(item["images"]) for item in records),
        "imageFiles": len(image_cache),
        "dataBytes": len(payload.encode("utf-8")),
        "assetBytes": sum(path.stat().st_size for path in args.assets.glob("*.webp")),
        "excludedImages": len(excluded),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
