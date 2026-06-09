#!/usr/bin/env python3
import json
import math
import re
import time
from collections import OrderedDict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE_DIR = Path(r"/Users/ltt/Desktop/桌面 - ltt的MacBook Pro/2026年/个人创业者/大模型爬取数据+数据分析/小客车摇号数据")
INPUT_JSON = BASE_DIR / "jingpai_xiaokeche_202512_202506_202411_202402.json"
OUTPUT_XLSX = BASE_DIR / "jingpai_xiaokeche_202512_202506_202411_202402_增强版.xlsx"

SESSION = requests.Session()
SESSION.headers.update(
    {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Referer": "https://jpxkc.cbex.com/",
    }
)

KEY_FIELDS: List[Tuple[str, List[str]]] = [
    ("标的名称", [r"标的名称\s*[：:]\s*(.*?)\s*(?=处置依据)"]),
    ("处置依据", [r"处置依据\s*[：:]?\s*(.*?)\s*(?=标的权证情况)"]),
    ("机动车行驶证", [r"机动车行驶证\s*有（\s*(√)?\s*）\s*无（\s*(√)?\s*）"]),
    ("机动车登记证", [r"机动车登记证\s*有（\s*(√)?\s*）\s*无（\s*(√)?\s*）"]),
    ("车牌情况", [r"车牌\s*有（\s*(√)?\s*）\s*无（\s*(√)?\s*）"]),
    ("证件缺失说明", [r"车牌相关证件[，,]\s*(.*?)\s*(?=标的现状)"]),
    ("使用性质", [r"使用性质\s*(非营运（\s*√\s*）\s*营运（\s*\）|非营运（\s*√\s*）\s*营运（\s*）|非营运（\s*√\s*）\s*营运（\s*\s*）|非营运（\s*√\s*）\s*营运（\s*）)"]),
    ("钥匙情况", [r"钥匙\s*有（\s*(√)?\s*）\s*无（\s*(√)?\s*）"]),
    ("预展方式", [r"预展\s*方式\s*(.*?)\s*(?=预展时间[：:])", r"预展方式\s*(.*?)\s*(?=预展时间[：:])"]),
    ("预展时间", [r"预展时间[：:]\s*(.*?)\s*(?=预展地点[：:])"]),
    ("预展地点", [r"预展地点[：:]\s*(.*?)\s*(?=权利限制及瑕疵等情况)"]),
    ("权利限制及瑕疵等情况", [r"权利限制及瑕疵等情况\s*(.*?)\s*(?=拟提供的文件)"]),
    ("拟提供的文件", [r"拟提供的文件\s*(.*?)\s*(?=标\s*的\s*介\s*绍|标的介绍)"]),
    ("车辆出厂日期", [r"车辆\s*出厂日期\s*[：:]\s*(.*?)\s*(?=初次登记日期[：:])"]),
    ("初次登记日期", [r"初次登记日期[：:]\s*(.*?)\s*(?=2、|里程表显示行车里程)"]),
    ("里程表显示行车里程", [r"里程表显示行车里程（约）\s*[：:]\s*(.*?)\s*(?=3、|强制保险终止日期)", r"里程表显示行车里程\s*[：:]\s*(.*?)\s*(?=3、|强制保险终止日期)"]),
    ("强制保险终止日期", [r"强制保险终止日期\s*[：:]\s*(.*?)\s*(?=商业保险终止日期)"]),
    ("商业保险终止日期", [r"商业保险终止日期\s*[：:]\s*(.*?)\s*(?=4、|检验有效期终止日期)"]),
    ("检验有效期终止日期", [r"检验有效期终止日期\s*[：:]\s*(.*?)\s*(?=5、|车辆报废止期)"]),
    ("车辆报废止期", [r"车辆报废止期\s*[：:]\s*(.*?)\s*(?=6、|逾期检验报废期)"]),
    ("逾期检验报废期", [r"逾期检验报废期\s*[：:]\s*(.*?)\s*(?=7、|车辆型号)"]),
    ("车辆型号", [r"车辆型号\s*[：:]\s*(.*?)\s*(?=发动机号)"]),
    ("发动机号", [r"发动机号\s*[：:]\s*(.*?)\s*(?=车辆识别代码)"]),
    ("车辆识别代码", [r"车辆识别代码\s*[：:]\s*(.*?)\s*(?=车辆登记证书编号|车辆登记证书)"]),
    ("车辆登记证书编号", [r"车辆登记证书编号\s*[：:]\s*(.*?)\s*(?=车外廓长\s*/\s*宽\s*/\s*高|车外廓长/宽/高)", r"车辆登记证书\s*[：:]\s*(.*?)\s*(?=车外廓长\s*/\s*宽\s*/\s*高|车外廓长/宽/高)"]),
    ("车外廓长宽高", [r"车外廓长\s*/\s*宽\s*/\s*高\s*[：:]\s*(.*?)\s*(?=8、|燃料种类)", r"车外廓长/宽/高\s*[：:]\s*(.*?)\s*(?=8、|燃料种类)"]),
    ("燃料种类", [r"燃料种类\s*[：:]\s*(.*?)\s*(?=9、|排放标准)"]),
    ("排放标准", [r"排放标准\s*[：:]\s*(.*?)\s*(?=10、|其他[：:])"]),
    ("其他说明", [r"10、其他\s*[：:]\s*(.*?)\s*(?=竞买须知|举报监督电话)", r"其他\s*[：:]\s*(.*?)\s*(?=竞买须知|举报监督电话)"]),
    ("举报监督电话", [r"举报监督电话\s*[：:]\s*([0-9\-]+)"]),
    ("法院咨询电话", [r"法院咨询电话\s*[：:]\s*(.*?)\s*(?=北京产权交易所电话|预展咨询电话|北京市)"]),
    ("预展咨询电话", [r"预展咨询电话\s*[：:]\s*([0-9\-、，,/\s]+)"]),
]


MISSING_VALUES = {"", "不详", "见图片展示，以实际情况为准", "见图片展示", "无"}


def clean_text(text: Optional[str]) -> str:
    if text is None:
        return ""
    text = str(text)
    text = text.replace("\u3000", " ")
    text = text.replace("\xa0", " ")
    text = text.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()



def normalize_vehicle_state(match: re.Match) -> str:
    text = clean_text(match.group(0))
    if "非营运" in text and "√" in text.split("营运")[0]:
        return "非营运"
    if "营运" in text and text.endswith("√ ）"):
        return "营运"
    return text



def normalize_has_no(match: re.Match) -> str:
    has_yes = bool(match.group(1))
    has_no = bool(match.group(2)) if match.lastindex and match.lastindex >= 2 else False
    if has_yes and not has_no:
        return "有"
    if has_no and not has_yes:
        return "无"
    text = clean_text(match.group(0))
    return text



def first_match(text: str, patterns: List[str], field: str) -> str:
    for pattern in patterns:
        m = re.search(pattern, text, re.S)
        if not m:
            continue
        if field in {"机动车行驶证", "机动车登记证", "车牌情况", "钥匙情况"}:
            value = normalize_has_no(m)
        elif field == "使用性质":
            value = normalize_vehicle_state(m)
        else:
            value = clean_text(m.group(1))
        return value.strip("；;，,")
    return ""



def fetch_text(url: str) -> str:
    resp = SESSION.get(url, timeout=30)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or "utf-8"
    return resp.text



def parse_html_text(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    return clean_text(soup.get_text(" ", strip=True))



def parse_vehicle_fields(text: str) -> Dict[str, str]:
    result: Dict[str, str] = {}
    for field, patterns in KEY_FIELDS:
        result[field] = first_match(text, patterns, field)
    return result



def fetch_bid_summary(detail_id: str) -> Dict[str, str]:
    url = f"https://jpxkc.cbex.com/page/jpxkc/prj/prjBidInfo?id={detail_id}"
    html = fetch_text(url)
    text = parse_html_text(html)
    result: Dict[str, str] = {}

    m = re.search(r"本标的物成交价：\s*￥?\s*([0-9,]+(?:\.\d{2})?)", text)
    result["最终成交价"] = f"¥ {m.group(1)}" if m else ""

    m = re.search(r"摇号申请编码：\s*([0-9*]+)", text)
    result["买受人摇号申请编码"] = m.group(1) if m else ""

    m = re.search(r"摇号次数：\s*(\d+)", text)
    result["买受人摇号次数"] = m.group(1) if m else ""

    m = re.search(r"摇号注册时间：\s*([0-9\-:\.\s]+)", text)
    result["买受人摇号注册时间"] = clean_text(m.group(1)) if m else ""
    return result



def fetch_bid_records(detail_id: str) -> List[Dict[str, str]]:
    records: List[Dict[str, str]] = []
    page = 1
    while True:
        url = f"https://jpxkc.cbex.com/page/jpxkc/prj/jjjgListPaging?id={detail_id}&pageNo={page}&pageSize=50"
        html = fetch_text(url)
        soup = BeautifulSoup(html, "html.parser")
        rows = soup.select("table tr")
        page_records = []
        for row in rows[1:]:
            cols = [clean_text(td.get_text(" ", strip=True)) for td in row.find_all(["td", "th"])]
            if len(cols) < 6:
                continue
            is_winner = "msr" in (row.get("class") or []) or "msr_icon" in str(row)
            bid_no = cols[0].replace("202506", "202506")
            if bid_no.startswith("202") is False:
                bid_no = re.sub(r"\s+", "", cols[0].replace("买受人", ""))
            page_records.append(
                {
                    "详情页ID": detail_id,
                    "竞价编号": re.sub(r"\s+", "", cols[0].replace("买受人", "")),
                    "摇号申请编码": cols[1],
                    "摇号次数": cols[2],
                    "摇号注册时间": cols[3],
                    "报价金额": cols[4],
                    "报价时间": cols[5],
                    "是否买受人": "是" if is_winner else "否",
                }
            )
        if not page_records:
            break
        records.extend(page_records)
        if len(page_records) < 50:
            break
        page += 1
        time.sleep(0.1)
    return records



def safe_existing(existing: str, new_value: str) -> str:
    existing = clean_text(existing)
    new_value = clean_text(new_value)
    if existing and existing not in MISSING_VALUES:
        return existing
    return new_value or existing



def infer_batch_result_url(batch_code: str) -> str:
    return f"https://jpxkc.cbex.com/page/jpxkc/info/jggs_ls_list?batchCode={batch_code}"



def main() -> None:
    data = json.loads(INPUT_JSON.read_text(encoding="utf-8"))
    summary_rows: List[Dict[str, str]] = []
    bid_rows: List[Dict[str, str]] = []

    for idx, item in enumerate(data, start=1):
        detail_id = str(item.get("详情页ID", "")).strip()
        notice_text = clean_text(item.get("竞买须知全文", "") or item.get("标的物介绍全文", ""))

        vehicle_fields = parse_vehicle_fields(notice_text) if notice_text else {}
        for field, value in vehicle_fields.items():
            item[field] = safe_existing(item.get(field, ""), value)

        summary = {}
        bid_records: List[Dict[str, str]] = []
        if detail_id:
            try:
                summary = fetch_bid_summary(detail_id)
            except Exception as exc:
                summary = {
                    "最终成交价": "",
                    "买受人摇号申请编码": "",
                    "买受人摇号次数": "",
                    "买受人摇号注册时间": "",
                    "抓取竞价摘要异常": str(exc),
                }
            try:
                bid_records = fetch_bid_records(detail_id)
            except Exception as exc:
                bid_records = [
                    {
                        "详情页ID": detail_id,
                        "竞价编号": "",
                        "摇号申请编码": "",
                        "摇号次数": "",
                        "摇号注册时间": "",
                        "报价金额": "",
                        "报价时间": "",
                        "是否买受人": "",
                        "抓取竞价记录异常": str(exc),
                    }
                ]

        item["结果公示页链接"] = infer_batch_result_url(str(item.get("期号", "")).strip())
        item["最终成交价"] = summary.get("最终成交价", "")
        item["买受人摇号申请编码"] = summary.get("买受人摇号申请编码", "")
        item["买受人摇号次数"] = summary.get("买受人摇号次数", "")
        item["买受人摇号注册时间"] = summary.get("买受人摇号注册时间", "")
        item["竞价记录条数"] = len([r for r in bid_records if r.get("竞价编号")])
        if "抓取竞价摘要异常" in summary:
            item["抓取竞价摘要异常"] = summary["抓取竞价摘要异常"]

        summary_rows.append(item)
        for record in bid_records:
            record = OrderedDict(record)
            record["期号"] = item.get("期号", "")
            record["详情页链接"] = item.get("详情页链接", "")
            record["页面标题"] = item.get("页面标题", "")
            record["标的物编号"] = item.get("标的物编号", "")
            record["最终成交价"] = item.get("最终成交价", "")
            bid_rows.append(record)

        print(f"processed {idx}/{len(data)}", flush=True)
        time.sleep(0.05)

    df_summary = pd.DataFrame(summary_rows)
    df_bids = pd.DataFrame(bid_rows)

    preferred_summary_cols = [
        "期号",
        "详情页ID",
        "详情页链接",
        "结果公示页链接",
        "页面标题",
        "标的名称",
        "标的物编号",
        "起始价",
        "评估价",
        "保证金",
        "最高限价",
        "最终成交价",
        "报价次数",
        "竞价记录条数",
        "买受人摇号申请编码",
        "买受人摇号次数",
        "买受人摇号注册时间",
        "是否有保留价",
        "竞价开始时间",
        "报名开始时间",
        "报名截止时间",
        "处置依据",
        "机动车行驶证",
        "机动车登记证",
        "车牌情况",
        "证件缺失说明",
        "使用性质",
        "钥匙情况",
        "预展方式",
        "预展时间",
        "预展地点",
        "权利限制及瑕疵等情况",
        "拟提供的文件",
        "车辆出厂日期",
        "初次登记日期",
        "里程表显示行车里程",
        "强制保险终止日期",
        "商业保险终止日期",
        "检验有效期终止日期",
        "车辆报废止期",
        "逾期检验报废期",
        "车辆型号",
        "发动机号",
        "车辆识别代码",
        "车辆登记证书编号",
        "车外廓长宽高",
        "燃料种类",
        "排放标准",
        "其他说明",
        "业务咨询",
        "保证金收退咨询",
        "举报监督电话",
        "法院咨询电话",
        "预展咨询电话",
        "抓取竞价摘要异常",
    ]
    summary_cols = [c for c in preferred_summary_cols if c in df_summary.columns] + [c for c in df_summary.columns if c not in preferred_summary_cols]
    df_summary = df_summary[summary_cols]

    preferred_bid_cols = [
        "期号",
        "详情页ID",
        "详情页链接",
        "页面标题",
        "标的物编号",
        "竞价编号",
        "摇号申请编码",
        "摇号次数",
        "摇号注册时间",
        "报价金额",
        "报价时间",
        "是否买受人",
        "最终成交价",
        "抓取竞价记录异常",
    ]
    if not df_bids.empty:
        bid_cols = [c for c in preferred_bid_cols if c in df_bids.columns] + [c for c in df_bids.columns if c not in preferred_bid_cols]
        df_bids = df_bids[bid_cols]

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        df_summary.to_excel(writer, index=False, sheet_name="车辆汇总")
        df_bids.to_excel(writer, index=False, sheet_name="竞价结果明细")

    print(f"written: {OUTPUT_XLSX}")
    print(f"summary_rows: {len(df_summary)}")
    print(f"bid_rows: {len(df_bids)}")


if __name__ == "__main__":
    main()
