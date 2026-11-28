"""Stage DIER attachments and the request workbook from captured page records."""

import argparse
from collections import Counter, defaultdict
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import re
import shutil
import subprocess
import tempfile
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image


FOLDERS = ("AIGC", "版型参考_上装", "版型参考_下装", "待修", "弃用", "上身", "素材", "平铺图备注")
DESTINATIONS = {
    "平铺图": "平铺图备注",
    "搭配品平铺图": "上身",
    "版型参考": "版型参考",
    "底图建议": "",
}
ID_PATTERN = re.compile(r"[A-Za-z0-9_-]+")
FILE_ROUTE = re.compile(r"/api/amz/files/(?:[\w-]+/)*[\w-]+\.[A-Za-z0-9]+")
EXTENSIONS = {
    "JPEG": (".jpg", ".jpeg"),
    "PNG": (".png",),
    "WEBP": (".webp",),
    "TIFF": (".tif", ".tiff"),
    "BMP": (".bmp",),
    "GIF": (".gif",),
    "AVIF": (".avif",),
}


def hash_file(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def safe_name(name):
    path = PureWindowsPath(name)
    if (
        not name
        or path.name != name
        or path.is_reserved()
        or re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
        or name.endswith((".", " "))
    ):
        raise ValueError(f"不适合在 Windows 写入的文件名 {name!r}")
    return name


def original_url(src, site_origin):
    if site_origin is None:
        raise ValueError("网页附件请传入 --site-origin，或指定本地原图 local_file")
    parsed = urlsplit(src)
    if parsed.scheme or parsed.netloc:
        if (parsed.scheme, parsed.netloc) != ("https", site_origin.netloc):
            raise ValueError("原图链接必须与配置的 HTTPS 页面同源")
    path = parsed.path.replace("/api/amz/files/_thumb/", "/api/amz/files/", 1)
    if parsed.query or parsed.fragment or not FILE_ROUTE.fullmatch(path):
        raise ValueError("附件地址格式有变化，请从网页下载后填写 local_file")
    return f"https://{site_origin.netloc}{path}"


def image_extension(path, preferred):
    with Image.open(path) as image:
        image.load()
        extensions = EXTENSIONS.get(image.format)
    if not extensions:
        raise ValueError(f"无法识别原图格式 {path}")
    return preferred if preferred.lower() in extensions else extensions[0]


def temporary_path(directory, suffix):
    descriptor, name = tempfile.mkstemp(prefix=".dier-", suffix=suffix, dir=directory)
    os.close(descriptor)
    return Path(name)


def attachment_source(item, cache, site_origin):
    if item.get("local_file"):
        return Path(item["local_file"]).resolve(strict=True)
    url = original_url(item["src"], site_origin)
    suffix = Path(url).suffix
    path = cache / (hashlib.sha256(url.encode()).hexdigest() + suffix)
    if path.exists():
        image_extension(path, suffix)
        return path

    part = temporary_path(cache, ".part")
    try:
        proc = subprocess.run(
            [
                "curl.exe", "--noproxy", site_origin.hostname, "--fail", "--silent", "--show-error",
                "--connect-timeout", "6", "--max-time", "20", "--output", str(part), url,
            ],
            capture_output=True,
            text=True,
        )
        if proc.returncode:
            raise OSError(proc.stderr.strip() or f"curl 退出码 {proc.returncode}")
        image_extension(part, suffix)
        try:
            part.rename(path)
        except FileExistsError:
            if not path.is_file() or hash_file(path) != hash_file(part):
                raise
    except (OSError, ValueError) as error:
        raise RuntimeError(f"{error}。可从已登录网页下载原图后暂存到 {path}") from error
    finally:
        part.unlink(missing_ok=True)
    return path


def copy_attachment(source, destination, allow_suffix):
    expected = hash_file(source)
    if destination.exists() and hash_file(destination) != expected and allow_suffix:
        destination = destination.with_name(f"{destination.stem}_{expected[:10]}{destination.suffix}")
    if not destination.exists():
        part = temporary_path(destination.parent, ".part")
        try:
            shutil.copyfile(source, part)
            if hash_file(part) != expected:
                raise OSError(f"暂存文件校验失败 {destination}")
            try:
                part.rename(destination)
            except FileExistsError:
                pass
        finally:
            part.unlink(missing_ok=True)
    if hash_file(destination) != expected:
        raise FileExistsError(f"同名目标内容不同 {destination}")
    return destination


def workbook_rows(record, site_origin=None):
    rid, _, _, status = record["head"]
    source = f"https://{site_origin.netloc}/amz-visual" if site_origin else "已登录的视觉需求页面（本地附件）"
    rows = [["来源", source], ["字段", "内容"], ["需求ID", rid], ["需求状态", status]]
    rows.extend(record["fields"])
    by_category = defaultdict(list)
    for item in record["items"]:
        by_category[item["category"]].append(item["name"])
    rows.extend((category, "\n".join(names)) for category, names in by_category.items())
    return rows


def existing_fields(path):
    book = load_workbook(path, read_only=True)
    try:
        return {
            key: str(value) if value is not None else ""
            for key, value in book["需求信息"].iter_rows(min_col=1, max_col=2, values_only=True)
            if key is not None
        }
    finally:
        book.close()


def save_workbook(path, rows):
    if not path.exists():
        part = temporary_path(path.parent, ".xlsx")
        book = Workbook()
        try:
            sheet = book.active
            sheet.title = "需求信息"
            sheet.freeze_panes = "B3"
            sheet.column_dimensions["A"].width = 24
            sheet.column_dimensions["B"].width = 94
            for row_number, row in enumerate(rows, start=1):
                value = str(row[1])
                if len(value) > 32767:
                    raise ValueError(f"字段超出 Excel 单元格长度 {row[0]}")
                for col_number, text in enumerate((row[0], value), start=1):
                    cell = sheet.cell(row_number, col_number, text)
                    cell.data_type = "s"
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    cell.font = Font(name="Microsoft YaHei", color="1E293B", size=11)
                    if row_number == 2:
                        cell.fill = PatternFill("solid", fgColor="243F62")
                        cell.font = Font(name="Microsoft YaHei", color="FFFFFF", bold=True, size=11)
                    elif col_number == 1:
                        cell.fill = PatternFill("solid", fgColor="EDF3F9")
                lines = sum(max(1, (sum(2 if ord(ch) > 255 else 1 for ch in line) + 85) // 86)
                            for line in value.split("\n"))
                sheet.row_dimensions[row_number].height = min(409, max(21, lines * 17 + 4))
            book.save(part)
            try:
                part.rename(path)
            except FileExistsError:
                pass
        finally:
            book.close()
            part.unlink(missing_ok=True)

    actual = existing_fields(path)
    mismatches = [key for key, value in rows if actual.get(key) != str(value)]
    if mismatches:
        raise ValueError(f"已存在的需求表字段有差异 {path}：{'、'.join(mismatches)}")


def stage(record, target, cache, site_origin=None):
    rid, sku, _, status = record["head"]
    if not ID_PATTERN.fullmatch(rid) or not ID_PATTERN.fullmatch(sku) or status != "待排期":
        raise ValueError("需要已核对的需求 ID、完整 SKU 和待排期状态")
    safe_name(sku)
    if dict(record["fields"]).get("SKU") != sku:
        raise ValueError("详情 SKU 与记录头不一致")

    root = target / sku
    table = root / "需求信息.xlsx"
    if table.exists() and existing_fields(table).get("需求ID") != rid:
        raise FileExistsError(f"SKU 目录已归属其他需求 {table}")
    for folder in FOLDERS:
        (root / folder).mkdir(parents=True, exist_ok=True)
    if any(item["category"] == "版型参考" for item in record["items"]):
        (root / "版型参考").mkdir(exist_ok=True)

    errors = 0
    counts = Counter()
    base_index = 0
    for item in record["items"]:
        category = item["category"]
        if category not in DESTINATIONS:
            continue
        if category == "底图建议":
            base_index += 1
        try:
            name = Path(safe_name(item["name"]))
            src = attachment_source(item, cache, site_origin)
            suffix = image_extension(src, name.suffix)
            folder = root / DESTINATIONS[category]
            if category == "底图建议":
                name = Path(str(base_index))
                for existing in folder.glob(f"{base_index}.*"):
                    if existing.is_file() and existing.suffix.lower() in {
                        ext for formats in EXTENSIONS.values() for ext in formats
                    } and existing.suffix.lower() != suffix.lower():
                        raise FileExistsError(f"同序号底图已有不同扩展名 {existing}")
            dest = folder / (name.stem + suffix)
            copied = copy_attachment(src, dest, allow_suffix=category != "底图建议")
            counts[category] += 1
            print(f"{rid} {category} {copied}", flush=True)
        except (OSError, ValueError, RuntimeError) as error:
            errors += 1
            print(f"{rid} {category} {item['name']} 失败：{error}", flush=True)
    save_workbook(table, workbook_rows(record, site_origin))
    print(f"{rid} {sku} 已核验附件 {dict(counts)}；失败 {errors}；已核验需求表", flush=True)
    return errors


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--records", type=Path, nargs="+", required=True)
    parser.add_argument("--target", type=Path, required=True)
    parser.add_argument("--work", type=Path, required=True)
    parser.add_argument("--exclude", action="append", default=[])
    parser.add_argument("--site-origin", help="HTTPS origin of the authorized source page")
    args = parser.parse_args()
    site_origin = None
    if args.site_origin:
        site_origin = urlsplit(args.site_origin)
        if (site_origin.scheme != "https" or not site_origin.hostname
                or site_origin.username or site_origin.password
                or site_origin.query or site_origin.fragment
                or site_origin.path not in ("", "/")):
            parser.error("--site-origin 必须为不含路径或凭据的 HTTPS origin")
    if os.name != "nt":
        parser.error("请在 Windows 上运行，文件发布依赖 Windows 的不覆盖重命名")
    cache = args.work.resolve() / "originals"
    cache.mkdir(parents=True, exist_ok=True)
    target = args.target.resolve()
    if not target.is_dir():
        parser.error("目标批次目录不存在，请核对目标路径")

    records = {}
    for file in args.records:
        for record in json.loads(file.read_text(encoding="utf-8-sig")):
            rid = record["head"][0]
            if rid in args.exclude:
                continue
            if rid in records and records[rid] != record:
                parser.error(f"需求 {rid} 的采集记录存在冲突")
            records[rid] = record

    sku_counts = Counter(r["head"][1].casefold() for r in records.values())
    errors = 0
    for rid, record in records.items():
        sku = record["head"][1]
        if sku_counts[sku.casefold()] > 1:
            errors += 1
            print(f"{rid} {sku} 同 SKU 多条需求，需确定归档归属", flush=True)
            continue
        try:
            errors += stage(record, target, cache, site_origin)
        except Exception as error:
            errors += 1
            print(f"{rid} {sku} 失败：{error}", flush=True)
    print(f"处理 {len(records)} 条需求，发现 {errors} 个失败或冲突", flush=True)
    return bool(errors)


if __name__ == "__main__":
    raise SystemExit(main())
