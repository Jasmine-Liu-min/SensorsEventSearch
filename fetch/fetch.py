"""
神策数据 - 拉取事件元数据及属性，输出到 Excel
使用 Horizon Schema API (1.3.6)

用法: 先修改 config.json 填入实际配置，然后运行:
    python fetch.py
"""
import json, sys, os, time
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")

with open(CONFIG_PATH, encoding="utf-8") as f:
    CFG = json.load(f)

BASE_URL = f"{CFG['host']}/api/v3/horizon/v1"
HEADERS = {
    "Content-Type": "application/json",
    "Accept": "application/json",
    "api-key": CFG["api_key"],
    "sensorsdata-project": CFG["project_name"],
}
PID = CFG["project_id"]
PHYSICAL = CFG["physical_schema_name"]
OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "神策事件元数据.xlsx")

SCHEMA_TYPE_MAP = {"LOGICAL": "元事件", "VIRTUAL": "虚拟事件"}
FIELD_TYPE_MAP = {"BASIC": "普通属性", "VIRTUAL": "虚拟属性", "TAG": "标签", "DIMENSION": "维度属性"}


def api_post(path, body, retries=3):
    for attempt in range(retries):
        try:
            resp = requests.post(f"{BASE_URL}{path}", json=body, headers=HEADERS, timeout=60)
            resp.raise_for_status()
            data = resp.json()
            if data.get("code") != "SUCCESS":
                raise Exception(f"API error: {data}")
            return data["data"]
        except Exception as e:
            if attempt < retries - 1:
                wait = 2 ** attempt
                print(f"    ⚠ 第{attempt+1}次失败，{wait}s 后重试: {e}")
                time.sleep(wait)
            else:
                raise


def fetch_all_events():
    all_schemas, page = [], 0
    while True:
        data = api_post("/schema/event/list", {
            "project_id": PID, "physical_schema_name": PHYSICAL,
            "page": page, "page_size": 1000,
        })
        all_schemas.extend(data.get("schemas", []))
        if not data.get("has_next"):
            break
        page += 1
    return all_schemas


def fetch_fields(schema_name):
    return api_post("/schema/event/field/list", {
        "project_id": PID, "schema_name": schema_name,
    }).get("fields", [])


def build_excel(events, fields_map):
    wb = openpyxl.Workbook()

    # Sheet1: 事件列表
    ws1 = wb.active
    ws1.title = "事件列表"
    ws1.append(["事件名", "显示名", "事件类型", "是否内置", "是否可见", "是否启用", "有数据", "schema_name"])
    for ev in events:
        ws1.append([
            ev.get("original_name", ""), ev.get("display_name", ""),
            SCHEMA_TYPE_MAP.get(ev.get("type", ""), ev.get("type", "")),
            "是" if ev.get("builtin") else "否",
            "是" if ev.get("visible") else "否",
            "是" if ev.get("enable") else "否",
            "是" if ev.get("has_data") else "否",
            ev.get("name", ""),
        ])

    # Sheet2: 属性明细
    ws2 = wb.create_sheet("属性明细")
    ws2.append(["事件名", "事件显示名", "事件类型", "属性名", "属性显示名", "属性类型", "数据类型", "是否内置", "是否可见", "是否启用"])
    for ev in events:
        sn = ev.get("name", "")
        for f in fields_map.get(sn, []):
            dt = f.get("data_type", {})
            ws2.append([
                ev.get("original_name", ""), ev.get("display_name", ""),
                SCHEMA_TYPE_MAP.get(ev.get("type", ""), ev.get("type", "")),
                f.get("name", ""), f.get("display_name", ""),
                FIELD_TYPE_MAP.get(f.get("field_display_type", ""), f.get("field_display_type", "")),
                dt.get("type", "") if isinstance(dt, dict) else str(dt),
                "是" if f.get("builtin") else "否",
                "是" if f.get("visible") else "否",
                "是" if f.get("enable") else "否",
            ])

    # 美化
    hfont = Font(bold=True, color="FFFFFF")
    hfill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    border = Border(*(Side(style="thin") for _ in range(4)))
    for ws in [ws1, ws2]:
        for c in ws[1]:
            c.font, c.fill, c.alignment = hfont, hfill, Alignment(horizontal="center")
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
            for c in row:
                c.border = border
        for col in ws.columns:
            w = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(w + 4, 40)

    wb.save(OUTPUT)
    print(f"已保存: {OUTPUT}")


def main():
    print("获取事件列表...")
    events = fetch_all_events()
    print(f"共 {len(events)} 个事件")

    fields_map = {}
    for i, ev in enumerate(events):
        sn = ev.get("name", "")
        print(f"  [{i+1}/{len(events)}] {ev.get('original_name', '')}...")
        try:
            fields_map[sn] = fetch_fields(sn)
        except Exception as e:
            print(f"    ⚠ 失败: {e}")
            fields_map[sn] = []

    build_excel(events, fields_map)
    print("完成！")


if __name__ == "__main__":
    main()
