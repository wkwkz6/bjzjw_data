#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
北京住建委星寰时代楼盘预订/网签情况爬虫
目标：http://bjjs.zjw.beijing.gov.cn/eportal/ui?pageId=53618754&projectID=8176578&systemID=2&srcId=1

颜色与房间状态对应关系（来自楼盘表图例）：
  #CCCCCC 灰色   -> 不可售
  #33CC00 绿色   -> 可售
  #FFCC99 淡橙色 -> 已预订
  #FF0000 红色   -> 已签约
  #ffff00 黄色   -> 已办理预售项目抵押
  #d2691e 棕色   -> 网上联机备案（已签约状态之一）
  #00FFFF 青色   -> 资格核验中

用法：
  python3 bjjs_scraper.py
输出：脚本目录下 `outputs/` 中的 Excel 文件 + HTML 可视化报告，包含项目概况、楼栋汇总、每栋楼的房间状态详情
"""

import os
import sys
import requests
from bs4 import BeautifulSoup
import re
import time
import json
import pandas as pd
from datetime import datetime
from urllib.parse import urljoin
import warnings
warnings.filterwarnings('ignore')

for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, 'reconfigure'):
        stream.reconfigure(encoding='utf-8', errors='replace')

# ===== 配置 =====
BASE_URL = "http://bjjs.zjw.beijing.gov.cn"
PROJECT_ID = "8176578"
SYSTEM_ID = "2"
CATEGORY_ID = "1"
PROJECT_PAGE_ID = "53618754"
BUILDING_DETAIL_PAGE_ID = "53618755"
OUTPUT_DIRNAME = "outputs"

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9',
    'Referer': 'http://bjjs.zjw.beijing.gov.cn/',
    'Cache-Control': 'no-cache',
    'Pragma': 'no-cache',
}

# 颜色 -> 状态 映射（基于图例，均为小写）
COLOR_STATUS_MAP = {
    '#cccccc': '不可售',
    '#33cc00': '可售',
    '#ffcc99': '已预订',
    '#ff0000': '已签约',
    '#ffff00': '已办理预售项目抵押',
    '#d2691e': '网上联机备案',
    '#00ffff': '资格核验中',
}

# 计入"已预订"统计的颜色
BOOKED_COLORS = {'#ffcc99'}
# 计入"已签约"统计的颜色（含网上联机备案）
SIGNED_COLORS = {'#ff0000', '#d2691e'}


def get_page(url, retries=3, delay=1.0):
    """获取页面HTML，支持重试"""
    for attempt in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=30)
            resp.raise_for_status()
            return resp.text
        except Exception as e:
            print(f"  [!] 请求失败 (第{attempt+1}次): {url}")
            print(f"      错误: {e}")
            if attempt < retries - 1:
                time.sleep(delay * (attempt + 1))
    return None


def get_color_status(color_str):
    """根据CSS颜色值返回状态文字"""
    if not color_str:
        return '未知'
    color_lower = color_str.lower().strip()
    return COLOR_STATUS_MAP.get(color_lower, f'其他({color_str})')


def parse_project_info(html):
    """解析项目基本信息：项目名称、地址、预售许可证、签约统计等"""
    soup = BeautifulSoup(html, 'lxml')
    info = {}

    # 提取预售项目信息表格中的字段
    for label in ['项目名称', '坐落位置', '开发企业', '预售许可证编号', '发证日期', '准许销售面积']:
        td = soup.find('td', string=re.compile(label))
        if td:
            next_td = td.find_next_sibling('td')
            if next_td:
                info[label] = next_td.get_text(strip=True)

    # 提取期房签约统计（住宅/商业等各类型）
    for table in soup.find_all('table'):
        text = table.get_text()
        if '已签约套数' in text and '已签约面积' in text:
            for row in table.find_all('tr'):
                cells = row.find_all('td')
                if len(cells) >= 3:
                    purpose = cells[0].get_text(strip=True)
                    if purpose in ['住宅', '商业', '车位', '办公']:
                        info[f'签约统计_{purpose}_套数'] = cells[1].get_text(strip=True)
                        info[f'签约统计_{purpose}_面积'] = cells[2].get_text(strip=True)
                        if len(cells) >= 4:
                            info[f'签约统计_{purpose}_均价'] = cells[3].get_text(strip=True)
            break

    return info


def get_all_buildings(project_id, system_id):
    """获取项目所有楼栋信息（楼号、套数、面积、均价等）"""
    # 新版项目详情页只展示首屏楼栋，完整列表在“查看更多”页面。
    url = (f"{BASE_URL}/eportal/ui?pageId=53618760"
           f"&systemId={system_id}&srcId=1&id={project_id}&rowcount=15")

    print(f"[*] 获取楼栋列表: {url}")
    html = get_page(url)
    if not html:
        print("[!] 无法获取新版完整楼栋页，尝试项目详情页...")
        url = (f"{BASE_URL}/eportal/ui?pageId={PROJECT_PAGE_ID}"
               f"&projectID={project_id}&systemID={system_id}&srcId=1")
        html = get_page(url)

    if not html:
        return []

    soup = BeautifulSoup(html, 'lxml')
    buildings = []
    seen_ids = set()

    # 策略：找包含 buildingId 链接、且第一个直接子td为短字符串楼号的 <tr> 行
    # 楼号格式如 "2-1#住宅楼"，长度通常 <= 15 个字符
    # 注意：lxml 解析时有的表格有 tbody，有的没有，需要兼容处理
    for table in soup.find_all('table'):
        # 获取表格的直接子 tr（不递归到嵌套子表格）
        tbody = table.find('tbody')
        if tbody:
            direct_rows = tbody.find_all('tr', recursive=False)
        else:
            direct_rows = table.find_all('tr', recursive=False)

        for row in direct_rows:
            # 此行必须有 buildingId 链接
            building_links = [
                a for a in row.find_all('a', href=True)
                if 'buildingId=' in a.get('href', '')
            ]
            if not building_links:
                continue

            # 获取行的直接子 td（不递归到嵌套子表格的td）
            cells = row.find_all('td', recursive=False)
            if len(cells) < 4:
                continue

            cell_texts = [c.get_text(strip=True) for c in cells]

            # 第一列必须是楼号（短字符串 <= 15），否则是汇总行或嵌套容器
            building_name = cell_texts[0]
            if len(building_name) > 15 or not building_name:
                continue

            # 提取 buildingId
            building_id = None
            detail_url = ''
            for link in building_links:
                href = re.sub(r'\s+', '', link.get('href', ''))
                m = re.search(r'buildingId=(\d+)', href)
                if m:
                    building_id = m.group(1)
                    detail_url = urljoin(BASE_URL, href)
                    break

            if not building_id or building_id in seen_ids:
                continue
            seen_ids.add(building_id)

            buildings.append({
                'building_name': building_name,
                'building_id': building_id,
                'detail_url': detail_url,
                'approved_units': cell_texts[1] if len(cell_texts) > 1 else '',
                'approved_area': cell_texts[2] if len(cell_texts) > 2 else '',
                'sale_status': cell_texts[3] if len(cell_texts) > 3 else '',
                'reference_price': cell_texts[4] if len(cell_texts) > 4 else '',
            })
            print(f"  发现楼栋: {building_name} (buildingId={building_id})")

    return buildings


def get_all_buildings_resilient(project_id, system_id):
    """Fetch the complete building list from the new full-list page."""
    urls = [
        (f"{BASE_URL}/eportal/ui?pageId=53618760"
         f"&systemId={system_id}&srcId=1&id={project_id}&rowcount=15"),
        (f"{BASE_URL}/eportal/ui?pageId={PROJECT_PAGE_ID}"
         f"&projectID={project_id}&systemID={system_id}&srcId=1"),
    ]

    def parse_buildings(html):
        soup = BeautifulSoup(html, 'lxml')
        buildings = []
        seen_ids = set()

        for table in soup.find_all('table'):
            tbody = table.find('tbody')
            rows = tbody.find_all('tr', recursive=False) if tbody else table.find_all('tr', recursive=False)

            for row in rows:
                building_links = []
                for a in row.find_all('a', href=True):
                    href = re.sub(r'\s+', '', a.get('href', ''))
                    if 'buildingId=' in href:
                        building_links.append(href)
                if not building_links:
                    continue

                cells = row.find_all('td', recursive=False)
                if len(cells) < 4:
                    continue

                cell_texts = [c.get_text(strip=True) for c in cells]
                building_name = cell_texts[0]
                if len(building_name) > 15 or not building_name:
                    continue

                building_id = ''
                detail_url = ''
                for href in building_links:
                    m = re.search(r'buildingId=(\d+)', href)
                    if m:
                        building_id = m.group(1)
                        detail_url = urljoin(BASE_URL, href)
                        break

                if not building_id or building_id in seen_ids:
                    continue
                seen_ids.add(building_id)

                buildings.append({
                    'building_name': building_name,
                    'building_id': building_id,
                    'detail_url': detail_url,
                    'approved_units': cell_texts[1] if len(cell_texts) > 1 else '',
                    'approved_area': cell_texts[2] if len(cell_texts) > 2 else '',
                    'sale_status': cell_texts[3] if len(cell_texts) > 3 else '',
                    'reference_price': cell_texts[4] if len(cell_texts) > 4 else '',
                })

        return buildings

    for url in urls:
        for attempt in range(5):
            cache_busted_url = f"{url}&_={int(time.time() * 1000)}"
            print(f"[*] 获取楼栋列表: {url}")
            html = get_page(cache_busted_url)
            buildings = parse_buildings(html) if html else []
            if buildings:
                for bld in buildings:
                    print(f"  发现楼栋: {bld['building_name']} (buildingId={bld['building_id']})")
                return buildings

            print(f"  [!] 楼栋列表为空，重试第 {attempt + 2} 次...")
            time.sleep(1.5 * (attempt + 1))

    return []


get_all_buildings = get_all_buildings_resilient


def parse_building_rooms(html, building_name):
    """解析楼盘表页面，提取每个房间的楼层、房号、背景色（状态）"""
    soup = BeautifulSoup(html, 'lxml')
    rooms = []

    # 找含"自然楼层"表头的楼层/房间表格
    room_table = None
    for table in soup.find_all('table'):
        first_row = table.find('tr')
        if first_row and '自然' in first_row.get_text() and '楼层' in first_row.get_text():
            room_table = table

    if not room_table:
        print(f"  [!] 未找到楼盘表格: {building_name}")
        return rooms

    for row in room_table.find_all('tr'):
        cells = row.find_all('td')
        if len(cells) < 3:
            continue

        floor_natural = cells[0].get_text(strip=True)
        floor_sale = cells[1].get_text(strip=True)

        # 跳过表头（楼层号应该是数字，含负数地下层）
        if not floor_natural.lstrip('-').isdigit():
            continue

        room_cell = cells[2]

        # 遍历房间div（每个div对应一个房间，背景色即状态）
        for div in room_cell.find_all('div', style=True):
            style = div.get('style', '')
            bg_match = re.search(r'background[:\s]*([#\w]+)', style, re.IGNORECASE)
            color = bg_match.group(1).lower() if bg_match else ''

            link = div.find('a')
            if not link:
                continue

            room_no = link.get_text(strip=True)
            href = link.get('href', '')

            house_id_m = re.search(r'houseId=(\d+)', href)
            house_id = house_id_m.group(1) if house_id_m else ''

            rooms.append({
                'building_name': building_name,
                'floor_natural': floor_natural,
                'floor_sale': floor_sale,
                'room_no': room_no,
                'house_id': house_id,
                'bg_color': color,
                'status': get_color_status(color),
            })

    return rooms


def scrape_building(building_info, project_id, system_id, category_id):
    """爬取单个楼栋的楼盘表，返回该楼栋所有房间列表"""
    building_id = building_info['building_id']
    building_name = building_info['building_name']

    url = building_info.get('detail_url') or (
        f"{BASE_URL}/eportal/ui?pageId={BUILDING_DETAIL_PAGE_ID}"
        f"&systemId={system_id}&categoryId={category_id}"
        f"&salePermitId={project_id}&buildingId={building_id}"
    )

    print(f"  [*] {building_name} (id={building_id})")
    rooms = []
    approved_units = str(building_info.get('approved_units', '')).strip()
    expected_nonzero = approved_units.isdigit() and int(approved_units) > 0
    for attempt in range(5):
        html = get_page(url)
        if not html:
            print(f"  [!] 获取失败: {building_name}")
            return []

        rooms = parse_building_rooms(html, building_name)
        if rooms or not expected_nonzero or attempt == 4:
            break

        print(f"  [!] {building_name} 明细为空，重试第 {attempt + 2} 次...")
        time.sleep(1.5 * (attempt + 1))

    total = len(rooms)
    booked = sum(1 for r in rooms if r['bg_color'] in BOOKED_COLORS)
    signed = sum(1 for r in rooms if r['bg_color'] in SIGNED_COLORS)
    available = sum(1 for r in rooms if r['bg_color'] == '#33cc00')
    print(f"     共{total}套: 可售={available}, 已预订={booked}, 已签约={signed}")

    return rooms


def generate_summary(buildings_meta, all_rooms):
    """按楼栋汇总预订/签约情况"""
    rooms_by_building = {}
    for room in all_rooms:
        name = room['building_name']
        rooms_by_building.setdefault(name, []).append(room)

    summary = []
    for bld in buildings_meta:
        name = bld['building_name']
        rooms = rooms_by_building.get(name, [])
        total = len(rooms)
        booked = sum(1 for r in rooms if r['bg_color'] in BOOKED_COLORS)
        signed = sum(1 for r in rooms if r['bg_color'] in SIGNED_COLORS)
        available = sum(1 for r in rooms if r['bg_color'] == '#33cc00')
        unavailable = sum(1 for r in rooms if r['bg_color'] == '#cccccc')
        verifying = sum(1 for r in rooms if r['bg_color'] == '#00ffff')
        other = total - booked - signed - available - unavailable - verifying

        summary.append({
            '楼栋名称': name,
            '批准销售套数': bld.get('approved_units', ''),
            '批准销售面积(m²)': bld.get('approved_area', ''),
            '销售状态': bld.get('sale_status', ''),
            '住宅拟售均价(元/m²)': bld.get('reference_price', ''),
            '楼盘表_总房间数': total,
            '可售套数': available,
            '已预订套数': booked,
            '已签约套数': signed,
            '不可售套数': unavailable,
            '资格核验中套数': verifying,
            '其他状态套数': other,
            '已预订比例': f"{booked/total*100:.1f}%" if total > 0 else "0%",
            '已签约比例': f"{signed/total*100:.1f}%" if total > 0 else "0%",
            '已出售(预订+签约)比例': f"{(booked+signed)/total*100:.1f}%" if total > 0 else "0%",
        })

    return summary


def load_prev_data(output_dir):
    """读取 output_dir 下上一次生成的 Excel 中的房间明细，返回 {house_id: status} 字典"""
    import os, glob
    files = sorted(glob.glob(os.path.join(output_dir, '星寰时代楼盘表_*.xlsx')))
    if not files:
        return None, None
    prev_file = files[-1]  # 最新的一个（本次尚未生成，所以就是上次的）
    try:
        df = pd.read_excel(prev_file, sheet_name='房间明细')
        # 用 building_name + room_no 作为唯一键
        prev = {}
        for _, row in df.iterrows():
            key = f"{row['building_name']}|{row['room_no']}"
            prev[key] = {
                'status': row.get('status', ''),
                'bg_color': row.get('bg_color', ''),
                'floor_natural': str(row.get('floor_natural', '')),
            }
        # 提取日期时间（从文件名）
        fname = os.path.basename(prev_file)
        m = re.search(r'(\d{8}_\d{6})', fname)
        prev_time = m.group(1) if m else '上次'
        dt = datetime.strptime(prev_time, '%Y%m%d_%H%M%S')
        prev_label = dt.strftime('%Y-%m-%d %H:%M')
        print(f"  [对比] 上次数据: {fname} ({len(prev)} 条)")
        return prev, prev_label
    except Exception as e:
        print(f"  [对比] 读取上次数据失败: {e}")
        return None, None


def compare_data(all_rooms, prev_data):
    """
    对比当前房间列表与上次数据，返回变动列表。
    每条变动: {building_name, floor_natural, room_no, old_status, new_status, change_type}
    change_type: 'booked'(新增预订) / 'signed'(新增签约) / 'online_record'(网上联机备案) / 'other'(其他变化)
    """
    if not prev_data:
        return []
    changes = []
    for room in all_rooms:
        key = f"{room['building_name']}|{room['room_no']}"
        if key not in prev_data:
            continue
        old = prev_data[key]
        if old['bg_color'] == room['bg_color']:
            continue  # 状态未变
        old_status = old['status']
        new_status = room['status']
        # 判断变动类型
        if room['bg_color'] in BOOKED_COLORS and old['bg_color'] not in BOOKED_COLORS | SIGNED_COLORS:
            change_type = 'booked'
        elif room['bg_color'] == '#ff0000' and old['bg_color'] not in SIGNED_COLORS:
            # 只有从未签约状态变成红色的"已签约"才算新增签约
            change_type = 'signed'
        elif room['bg_color'] == '#d2691e' and old['bg_color'] not in SIGNED_COLORS:
            # 变成网上联机备案单独标记
            change_type = 'online_record'
        elif room['bg_color'] == '#d2691e' and old['bg_color'] == '#ff0000':
            # 从已签约变成网上联机备案，标记为状态更新
            change_type = 'status_update'
        else:
            change_type = 'other'
        changes.append({
            'building_name': room['building_name'],
            'floor_natural': room['floor_natural'],
            'room_no': room['room_no'],
            'house_id': room['house_id'],
            'old_status': old_status,
            'new_status': new_status,
            'old_color': old['bg_color'],
            'new_color': room['bg_color'],
            'change_type': change_type,
        })
    return changes


def generate_html(project_info, summary, all_rooms, output_file,
                  prev_data=None, prev_label=None, changes=None):
    """生成可视化 HTML 报告"""
    # 按楼栋分组房间数据，并按楼层降序排列
    rooms_by_building = {}
    for room in all_rooms:
        name = room['building_name']
        rooms_by_building.setdefault(name, []).append(room)

    # 对每栋楼按自然楼层降序排列
    for name in rooms_by_building:
        rooms_by_building[name].sort(
            key=lambda r: int(str(r['floor_natural'])) if str(r['floor_natural']).lstrip('-').isdigit() else 0,
            reverse=True
        )

    # 统计总计
    total_rooms = len(all_rooms)
    total_booked = sum(1 for r in all_rooms if r['bg_color'] in BOOKED_COLORS)
    total_signed = sum(1 for r in all_rooms if r['bg_color'] in SIGNED_COLORS)
    total_available = sum(1 for r in all_rooms if r['bg_color'] == '#33cc00')
    total_unavailable = sum(1 for r in all_rooms if r['bg_color'] == '#cccccc')
    total_sold = total_booked + total_signed
    sold_pct = f"{total_sold/total_rooms*100:.1f}" if total_rooms > 0 else "0"

    # 上次各楼栋统计（用于差值）
    prev_summary_map = {}  # {楼栋名称: {已预订套数, 已签约套数, ...}}
    if prev_data:
        for room_key, rd in prev_data.items():
            bname = room_key.split('|')[0]
            prev_summary_map.setdefault(bname, {'booked': 0, 'signed': 0, 'available': 0})
            if rd['bg_color'] in BOOKED_COLORS:
                prev_summary_map[bname]['booked'] += 1
            elif rd['bg_color'] in SIGNED_COLORS:
                prev_summary_map[bname]['signed'] += 1
            elif rd['bg_color'] == '#33cc00':
                prev_summary_map[bname]['available'] += 1

    # 对比变动按楼栋分组
    changes = changes or []
    changes_by_building = {}
    for c in changes:
        changes_by_building.setdefault(c['building_name'], []).append(c)

    now_str = datetime.now().strftime('%Y年%m月%d日')
    project_name = project_info.get('项目名称', '星寰时代')

    # 颜色定义（显示用，正常亮度）
    COLOR_DISPLAY = {
        '#cccccc': ('#CCCCCC', '不可售'),
        '#33cc00': ('#33CC00', '可售'),
        '#ffcc99': ('#FFCC99', '已预订'),
        '#ff0000': ('#FF4444', '已签约'),
        '#ffff00': ('#FFD700', '已办理预售抵押'),
        '#d2691e': ('#D2691E', '网上联机备案'),
        '#00ffff': ('#00DDDD', '资格核验中'),
    }

    def room_color_style(bg_color):
        """返回房间div的背景色"""
        if bg_color in COLOR_DISPLAY:
            return COLOR_DISPLAY[bg_color][0]
        return '#EEEEEE'

    def room_text_color(bg_color):
        """根据背景色选择文字颜色"""
        dark_bg = {'#ff0000', '#d2691e', '#33cc00'}
        if bg_color in dark_bg:
            return '#FFFFFF'
        return '#333333'

    # 展示所有楼栋的楼层详情
    DETAIL_BUILDINGS = set()  # 空集合表示全部展示

    def _delta(val, prev_val):
        """生成差值 HTML 标签"""
        if prev_val is None:
            return ''
        d = val - prev_val
        if d > 0:
            return f' <span class="delta delta-up">▲{d}</span>'
        elif d < 0:
            return f' <span class="delta delta-down">▼{abs(d)}</span>'
        return ' <span class="delta delta-flat">—</span>'

    def _build_summary_row(s, total_all):
        """生成楼栋汇总表格中一行（含比例条和差值）"""
        t = s['楼盘表_总房间数']
        av = s['可售套数']
        bk = s['已预订套数']
        sg = s['已签约套数']
        un = s['不可售套数']
        sold_r = s['已出售(预订+签约)比例']
        if t > 0:
            p_av = av / t * 100
            p_bk = bk / t * 100
            p_sg = sg / t * 100
            p_un = un / t * 100
            p_ot = max(0, 100 - p_av - p_bk - p_sg - p_un)
        else:
            p_av = p_bk = p_sg = p_un = p_ot = 0
        # 差值
        pb = prev_summary_map.get(s['楼栋名称'])
        bk_delta = _delta(bk, pb['booked'] if pb else None)
        sg_delta = _delta(sg, pb['signed'] if pb else None)
        has_change = pb is not None and (bk != pb['booked'] or sg != pb['signed'])
        row_class = ' class="row-changed"' if has_change else ''
        return f"""<tr{row_class}>
          <td><strong>{s['楼栋名称']}</strong></td>
          <td>{s['批准销售套数']}</td>
          <td>
            <div class="ratio-bar-wrap">
              <div class="ratio-bar">
                <div class="rb-seg rb-avail"  style="width:{p_av:.1f}%" title="可售 {av}套 {p_av:.0f}%"></div>
                <div class="rb-seg rb-booked" style="width:{p_bk:.1f}%" title="已预订 {bk}套 {p_bk:.0f}%"></div>
                <div class="rb-seg rb-signed" style="width:{p_sg:.1f}%" title="已签约 {sg}套 {p_sg:.0f}%"></div>
                <div class="rb-seg rb-unavail"style="width:{p_un:.1f}%" title="不可售 {un}套 {p_un:.0f}%"></div>
                <div class="rb-seg rb-other"  style="width:{p_ot:.1f}%" title="其他"></div>
              </div>
              <div class="ratio-labels">
                <span class="rl-item"><span class="rl-dot rl-avail"></span>可售 {av}（{p_av:.0f}%）</span>
                <span class="rl-item"><span class="rl-dot rl-booked"></span>已预订 {bk}（{p_bk:.0f}%）{bk_delta}</span>
                <span class="rl-item"><span class="rl-dot rl-signed"></span>已签约 {sg}（{p_sg:.0f}%）{sg_delta}</span>
                <span class="rl-item"><span class="rl-dot rl-unavail"></span>不可售 {un}（{p_un:.0f}%）</span>
              </div>
            </div>
          </td>
          <td><span class="badge badge-sold">{sold_r}</span></td>
        </tr>"""

    # 构建每栋楼的楼盘表HTML
    buildings_html = ''
    for s in summary:
        bname = s['楼栋名称']
        rooms = rooms_by_building.get(bname, [])
        total = s['楼盘表_总房间数']
        booked = s['已预订套数']
        signed = s['已签约套数']
        available = s['可售套数']
        unavailable = s['不可售套数']
        sold_ratio = s['已出售(预订+签约)比例']
        sold_num = booked + signed

        # 进度条数据
        pct_available = (available / total * 100) if total > 0 else 0
        pct_booked = (booked / total * 100) if total > 0 else 0
        pct_signed = (signed / total * 100) if total > 0 else 0
        pct_unavail = (unavailable / total * 100) if total > 0 else 0
        pct_other = max(0, 100 - pct_available - pct_booked - pct_signed - pct_unavail)

        # 按楼层组织房间：{floor_natural: [room,...]}
        floors_map = {}
        for room in rooms:
            fn = room['floor_natural']
            floors_map.setdefault(fn, []).append(room)

        # 楼层降序
        sorted_floors = sorted(
            floors_map.keys(),
            key=lambda x: int(str(x)) if str(x).lstrip('-').isdigit() else 0,
            reverse=True
        )

        # 构建楼层表格行（所有楼栋）
        floor_rows_html = ''
        for fn in sorted_floors:
            floor_rooms = floors_map[fn]
            floor_rooms.sort(key=lambda r: r['room_no'])
            rooms_cells = ''
            for room in floor_rooms:
                bg = room_color_style(room['bg_color'])
                fg = room_text_color(room['bg_color'])
                status = room['status']
                rno = room['room_no']
                rooms_cells += f'''<div class="room-cell" style="background:{bg};color:{fg};" title="{rno} - {status}">{rno}</div>'''
            floor_rows_html += f'''
            <tr>
              <td class="floor-label">{fn}层</td>
              <td class="rooms-td">{rooms_cells}</td>
            </tr>'''
        floor_section_html = f'''
      <div class="toggle-btn" onclick="toggleFloorDetails('{bname}')">
        <span class="toggle-icon">▼</span> 查看楼层详情
      </div>
      <div id="floor-details-{bname}" class="floor-details-container">
        <div class="floor-table-wrap">
          <table class="floor-table">
            <thead><tr><th class="th-floor">楼层</th><th class="th-rooms">各楼层房间状态</th></tr></thead>
            <tbody>{floor_rows_html}
            </tbody>
          </table>
        </div>
      </div>'''

        # 状态卡片数据
        ref_price = s.get('住宅拟售均价(元/m²)', '')
        approved_units = s.get('批准销售套数', '')
        sale_status = s.get('销售状态', '')

        buildings_html += f'''
    <div class="building-card" id="bld-{bname}">
      <div class="building-header">
        <div class="bld-title">
          <span class="bld-name">{bname}</span>
          <span class="bld-meta">批准套数: {approved_units} &nbsp;|&nbsp; 状态: {sale_status or '—'}</span>
        </div>
        <div class="bld-stats">
          <div class="stat-pill pill-available">可售 {available}</div>
          <div class="stat-pill pill-booked">已预订 {booked}</div>
          <div class="stat-pill pill-signed">已签约 {signed}</div>
          <div class="stat-pill pill-sold">已出售 {sold_ratio}</div>
        </div>
      </div>

      <div class="progress-bar-wrap">
        <div class="progress-seg seg-available" style="width:{pct_available:.1f}%" title="可售 {available}套"></div>
        <div class="progress-seg seg-booked"    style="width:{pct_booked:.1f}%"    title="已预订 {booked}套"></div>
        <div class="progress-seg seg-signed"    style="width:{pct_signed:.1f}%"    title="已签约 {signed}套"></div>
        <div class="progress-seg seg-unavail"   style="width:{pct_unavail:.1f}%"   title="不可售 {unavailable}套"></div>
        <div class="progress-seg seg-other"     style="width:{pct_other:.1f}%"     title="其他"></div>
      </div>
      {floor_section_html}
    </div>'''

    # 官方签约统计表格
    official_stats_html = ''
    for k, v in project_info.items():
        if k.startswith('签约统计'):
            official_stats_html += f'<tr><td>{k}</td><td>{v}</td></tr>'

    def _build_diff_section(chg_list, chg_by_bld, prev_lbl):
        """构建对比区块 HTML"""
        if not prev_data:
            return ''  # 没有上次数据，不显示对比区块
        n_booked = sum(1 for c in chg_list if c['change_type'] == 'booked')
        n_signed = sum(1 for c in chg_list if c['change_type'] == 'signed')
        n_online = sum(1 for c in chg_list if c['change_type'] == 'online_record')
        n_update = sum(1 for c in chg_list if c['change_type'] == 'status_update')
        n_other  = sum(1 for c in chg_list if c['change_type'] == 'other')
        total_chg = len(chg_list)

        def ct_badge(ct):
            if ct == 'booked': return '<span class="ct-booked">新增预订</span>'
            if ct == 'signed': return '<span class="ct-signed">新增签约</span>'
            if ct == 'online_record': return '<span class="ct-online">网上联机备案</span>'
            if ct == 'status_update': return '<span class="ct-update">状态更新</span>'
            return '<span class="ct-other">状态变化</span>'

        def color_chip(color, status):
            return f'<span style="display:inline-block;width:10px;height:10px;border-radius:2px;background:{color};margin-right:4px;vertical-align:middle;"></span>{status}'

        if total_chg == 0:
            body_html = '<div class="no-change-tip">✅ 与上次相比，无任何房间状态变化</div>'
        else:
            rows = ''
            for bname, chgs in sorted(chg_by_bld.items()):
                for c in sorted(chgs, key=lambda x: (str(x['floor_natural']).zfill(4), x['room_no'])):
                    rows += f'''<tr>
                      <td>{bname}</td>
                      <td>{c["floor_natural"]}层</td>
                      <td><strong>{c["room_no"]}</strong></td>
                      <td>{color_chip(c["old_color"], c["old_status"])}</td>
                      <td class="arrow-cell">→</td>
                      <td>{color_chip(c["new_color"], c["new_status"])}</td>
                      <td>{ct_badge(c["change_type"])}</td>
                    </tr>'''
            body_html = f'''<div class="diff-table-wrap">
              <table class="diff-table">
                <thead><tr>
                  <th>楼栋</th><th>楼层</th><th>房号</th>
                  <th>上次状态</th><th></th><th>当前状态</th><th>变动类型</th>
                </tr></thead>
                <tbody>{rows}</tbody>
              </table>
            </div>'''

        badges_html = ''
        if n_booked: badges_html += f'<span class="diff-badge db-booked">新增预订 {n_booked} 套</span>'
        if n_signed: badges_html += f'<span class="diff-badge db-signed">新增签约 {n_signed} 套</span>'
        if n_online: badges_html += f'<span class="diff-badge db-online">网上联机备案 {n_online} 套</span>'
        if n_update: badges_html += f'<span class="diff-badge db-update">状态更新 {n_update} 套</span>'
        if n_other:  badges_html += f'<span class="diff-badge db-other">其他变动 {n_other} 套</span>'
        if not badges_html: badges_html = '<span class="diff-badge db-other">无变动</span>'

        prev_lbl_str = f'对比基准：{prev_lbl}' if prev_lbl else '对比上次数据'
        return f'''<div class="diff-section">
          <div class="diff-header">
            <span class="diff-title">📊 与上次数据对比</span>
            <span class="diff-meta">{prev_lbl_str}</span>
            <div class="diff-badges">{badges_html}</div>
          </div>
          {body_html}
        </div>'''

    # 构建 JavaScript 代码
    js_code = '''
    <script>
    function toggleFloorDetails(buildingName) {
      var containerId = 'floor-details-' + buildingName;
      var container = document.getElementById(containerId);
      var toggleBtn = container.previousElementSibling;
      var toggleIcon = toggleBtn.querySelector('.toggle-icon');
      
      if (container.style.display === 'none' || container.style.display === '') {
        container.style.display = 'block';
        toggleIcon.textContent = '▲';
        toggleBtn.innerHTML = '<span class="toggle-icon">▲</span> 收起楼层详情';
      } else {
        container.style.display = 'none';
        toggleIcon.textContent = '▼';
        toggleBtn.innerHTML = '<span class="toggle-icon">▼</span> 查看楼层详情';
      }
    }
    </script>
    '''
    
    # 构建 HTML 代码
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{project_name} - 楼盘预订/网签情况</title>
<style>
  :root {{
    --c-available: #33CC00;
    --c-booked:    #FFCC99;
    --c-signed:    #FF4444;
    --c-unavail:   #CCCCCC;
    --c-other:     #E8E8E8;
    --radius: 10px;
    --shadow: 0 2px 12px rgba(0,0,0,0.10);
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
    background: linear-gradient(135deg, #ffecd2 0%, #fcb69f 50%, #ff6b6b 100%);
    background-attachment: fixed;
    min-height: 100vh;
    color: #222;
  }}

  /* ===== 顶部导航 ===== */
  .top-bar {{
    background: linear-gradient(135deg, #ff6b6b 0%, #feca57 50%, #48dbfb 100%);
    color: #333;
    padding: 24px 40px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 4px 20px rgba(255,107,107,0.3);
    position: sticky; top: 0; z-index: 100;
    border-bottom-left-radius: 30px;
    border-bottom-right-radius: 30px;
  }}
  .top-bar h1 {{ font-size: 1.6rem; font-weight: 800; text-shadow: 0 2px 4px rgba(0,0,0,0.1); }}
  .top-bar .meta {{ 
    font-size: 0.9rem; opacity: 0.95; 
    background: rgba(255,255,255,0.2);
    padding: 6px 14px;
    border-radius: 20px;
    margin-top: 6px;
  }}
  .top-bar .update-time {{ 
    font-size: 0.85rem; opacity: 0.9; 
    text-align: right; 
    background: rgba(255,255,255,0.25);
    padding: 6px 14px;
    border-radius: 20px;
  }}

  /* ===== 主内容区 ===== */
  .container {{ max-width: 1400px; margin: 0 auto; padding: 30px 20px; }}

  /* ===== 总览卡片 ===== */
  .overview {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
    gap: 16px;
    margin-bottom: 30px;
  }}
  .ov-card {{
    background: #fff;
    border-radius: 18px;
    padding: 22px 20px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    text-align: center;
    border: none;
    position: relative;
    overflow: hidden;
  }}
  .ov-card::before {{
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 5px;
  }}
  .ov-card .ov-num {{ font-size: 2.2rem; font-weight: 900; line-height: 1.1; }}
  .ov-card .ov-label {{ font-size: 0.85rem; color: #666; margin-top: 6px; font-weight: 600; }}
  .ov-card.ov-total::before {{ background: linear-gradient(90deg, #667eea, #764ba2); }} 
  .ov-card.ov-total .ov-num {{ color: #667eea; }}
  .ov-card.ov-avail::before {{ background: linear-gradient(90deg, #11998e, #38ef7d); }} 
  .ov-card.ov-avail .ov-num {{ color: #11998e; }}
  .ov-card.ov-booked::before {{ background: linear-gradient(90deg, #f093fb, #f5576c); }} 
  .ov-card.ov-booked .ov-num {{ color: #f5576c; }}
  .ov-card.ov-signed::before {{ background: linear-gradient(90deg, #ff6b6b, #ee5a24); }} 
  .ov-card.ov-signed .ov-num {{ color: #ff6b6b; }}
  .ov-card.ov-sold::before {{ background: linear-gradient(90deg, #a18cd1, #fbc2eb); }} 
  .ov-card.ov-sold .ov-num {{ color: #a18cd1; }}
  .ov-card.ov-unavail::before {{ background: linear-gradient(90deg, #a8a8a8, #d8d8d8); }} 
  .ov-card.ov-unavail .ov-num {{ color: #888; }}

  /* ===== 项目信息 ===== */
  .section-title {{
    font-size: 1.2rem; font-weight: 800; color: #333;
    margin: 32px 0 14px; padding: 0;
    border-left: none;
    display: flex; align-items: center; gap: 10px;
  }}
  .section-title::before {{
    content: '';
    width: 8px; height: 26px;
    background: linear-gradient(135deg, #ff6b6b, #feca57, #48dbfb);
    border-radius: 4px;
  }}
  .info-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
    gap: 10px;
    background: #fff;
    border-radius: 18px;
    padding: 18px 24px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    margin-bottom: 10px;
    border: 2px solid rgba(255,255,255,0.3);
  }}
  .info-item {{ display: flex; gap: 8px; align-items: baseline; }}
  .info-item .info-key {{ color: #888; font-size: 0.85rem; white-space: nowrap; font-weight: 600; }}
  .info-item .info-val {{ font-size: 0.95rem; font-weight: 700; color: #333; }}

  /* ===== 楼栋汇总表格 ===== */
  .summary-table-wrap {{
    background: #fff;
    border-radius: 18px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    overflow: auto;
    margin-bottom: 10px;
    border: 2px solid rgba(255,255,255,0.3);
  }}
  .summary-table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
  .summary-table th {{
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); 
    color: #333; padding: 12px 16px;
    text-align: center; white-space: nowrap;
    font-weight: 800;
  }}
  .summary-table td {{ padding: 11px 16px; text-align: center; border-bottom: 1px solid #f5f5f5; vertical-align: middle; font-weight: 600; }}
  .summary-table tr:last-child td {{ font-weight: 800; background: linear-gradient(135deg, #f5f7fa, #e8ecf1); }}
  .summary-table tr:hover td {{ background: #f8f9ff; }}
  .badge {{ display: inline-block; border-radius: 14px; padding: 4px 12px; font-size: 0.82rem; font-weight: 700; }}
  .badge-avail  {{ background: linear-gradient(135deg, #e6fce6, #c8f6c8); color: #1a7a00; }}
  .badge-booked {{ background: linear-gradient(135deg, #fff3e0, #ffe4b3); color: #9a5500; }}
  .badge-signed {{ background: linear-gradient(135deg, #fde8e8, #f9c7c7); color: #b01010; }}
  .badge-sold   {{ background: linear-gradient(135deg, #ede7f6, #d6c8f0); color: #5e35b1; }}

  /* ===== 汇总比例条 ===== */
  .ratio-bar-wrap {{
    width: 100%; min-width: 180px;
  }}
  .ratio-bar {{
    display: flex; height: 20px; border-radius: 10px;
    overflow: hidden; width: 100%;
    border: 1px solid rgba(0,0,0,0.05);
    box-shadow: inset 0 1px 2px rgba(0,0,0,0.05);
  }}
  .rb-seg {{ height: 100%; transition: width 0.3s; }}
  .rb-avail   {{ background: linear-gradient(135deg, #11998e, #38ef7d); }}
  .rb-booked  {{ background: linear-gradient(135deg, #f093fb, #f5576c); }}
  .rb-signed  {{ background: linear-gradient(135deg, #ff6b6b, #ee5a24); }}
  .rb-unavail {{ background: linear-gradient(135deg, #a8a8a8, #d8d8d8); }}
  .rb-other   {{ background: linear-gradient(135deg, #d8d8d8, #e8e8e8); }}
  .ratio-labels {{
    display: flex; flex-wrap: wrap; gap: 4px 10px;
    margin-top: 5px; justify-content: flex-start;
  }}
  .rl-item {{
    display: flex; align-items: center; gap: 4px;
    font-size: 0.74rem; color: #555;
  }}
  .rl-dot {{
    width: 9px; height: 9px; border-radius: 2px; flex-shrink: 0;
  }}
  .rl-avail  {{ background: #33CC00; }}
  .rl-booked {{ background: #f5a623; }}
  .rl-signed {{ background: #e03030; }}
  .rl-unavail{{ background: #CCCCCC; }}

  /* ===== 图例 ===== */
  .legend-bar {{
    display: flex; flex-wrap: wrap; gap: 14px;
    background: #fff; border-radius: var(--radius);
    padding: 12px 20px; box-shadow: var(--shadow);
    margin-bottom: 24px; align-items: center;
  }}
  .legend-item {{ display: flex; align-items: center; gap: 7px; font-size: 0.83rem; }}
  .legend-dot {{
    width: 18px; height: 18px; border-radius: 4px;
    border: 1px solid rgba(0,0,0,0.12);
    flex-shrink: 0;
  }}

  /* ===== 楼栋导航 ===== */
  .bld-nav {{
    display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 20px;
  }}
  .bld-nav a {{
    display: inline-block; padding: 5px 14px;
    background: #fff; border: 1px solid #ccd;
    border-radius: 20px; font-size: 0.82rem; color: #1a3a6e;
    text-decoration: none; box-shadow: 0 1px 4px rgba(0,0,0,0.07);
    transition: all 0.15s;
  }}
  .bld-nav a:hover {{ background: #2e6ac4; color: #fff; border-color: #2e6ac4; }}

  /* ===== 楼栋卡片 ===== */
  .building-card {{
    background: #fff;
    border-radius: 18px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    margin-bottom: 28px;
    overflow: hidden;
    scroll-margin-top: 100px;
    border: 2px solid rgba(255,255,255,0.3);
  }}
  .building-header {{
    display: flex; flex-wrap: wrap;
    align-items: center; justify-content: space-between;
    padding: 16px 24px; gap: 12px;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: #333;
  }}
  .bld-title {{ display: flex; flex-direction: column; gap: 4px; }}
  .bld-name  {{ font-size: 1.25rem; font-weight: 900; }}
  .bld-meta  {{ font-size: 0.85rem; opacity: 0.9; }}
  .bld-stats {{ display: flex; flex-wrap: wrap; gap: 8px; }}
  .stat-pill {{
    padding: 6px 14px; border-radius: 18px;
    font-size: 0.85rem; font-weight: 800;
    border: 2px solid rgba(255,255,255,0.6);
    color: #333; background: rgba(255,255,255,0.2);
  }}
  .pill-available {{ background: rgba(17,153,142,0.4);  border-color: #38ef7d; }}
  .pill-booked    {{ background: rgba(240,147,251,0.4);  border-color: #f5576c; }}
  .pill-signed    {{ background: rgba(255,107,107,0.4);  border-color: #ee5a24; }}
  .pill-sold      {{ background: rgba(161,140,209,0.4); border-color: #fbc2eb; }}

  /* ===== 进度条 ===== */
  .progress-bar-wrap {{
    height: 10px; display: flex; width: 100%;
  }}
  .progress-seg {{ height: 100%; transition: width 0.3s; }}
  .seg-available {{ background: linear-gradient(135deg, #11998e, #38ef7d); }}
  .seg-booked    {{ background: linear-gradient(135deg, #f093fb, #f5576c); }}
  .seg-signed    {{ background: linear-gradient(135deg, #ff6b6b, #ee5a24); }}
  .seg-unavail   {{ background: linear-gradient(135deg, #a8a8a8, #d8d8d8); }}
  .seg-other     {{ background: linear-gradient(135deg, #d8d8d8, #e8e8e8); }}

  /* ===== 楼层表格 ===== */
  .floor-table-wrap {{ overflow-x: auto; padding: 16px 20px 20px; }}
  .floor-table {{ border-collapse: collapse; width: 100%; }}
  .floor-table th {{
    background: linear-gradient(135deg, #f5f7fa, #e8ecf1); color: #555; font-size: 0.8rem;
    padding: 10px 14px; text-align: left; border-bottom: 2px solid #e0e4ec;
    font-weight: 700;
  }}
  .th-floor {{ width: 60px; }}
  .floor-label {{
    padding: 8px 12px; font-size: 0.82rem; color: #666;
    white-space: nowrap; vertical-align: top;
    border-bottom: 1px solid #f5f5f5;
    font-weight: 700; width: 60px;
  }}
  .rooms-td {{
    padding: 6px 10px; border-bottom: 1px solid #f5f5f5;
  }}
  .room-cell {{
    display: inline-flex; align-items: center; justify-content: center;
    width: 64px; height: 32px; margin: 3px 3px;
    border-radius: 8px; font-size: 0.75rem; font-weight: 700;
    border: none;
    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    cursor: default; white-space: nowrap;
    transition: transform 0.15s, box-shadow 0.15s;
  }}
  .room-cell:hover {{
    transform: scale(1.1);
    box-shadow: 0 4px 12px rgba(0,0,0,0.25);
    z-index: 10; position: relative;
  }}

  /* ===== 差值标签 ===== */
  .delta {{ font-size: 0.8rem; font-weight: 800; margin-left: 4px; }}
  .delta-up   {{ color: #ff6b6b; }}
  .delta-down {{ color: #11998e; }}
  .delta-flat {{ color: #bbb; font-weight: 500; }}
  .row-changed td {{ background: linear-gradient(135deg, #fff8f0, #fffbf8) !important; }}
  .row-changed td:first-child {{ border-left: 4px solid #feca57; }}

  /* ===== 对比区块 ===== */
  .diff-section {{
    background: #fff; border-radius: 18px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1); 
    margin-bottom: 28px; overflow: hidden;
    border: 2px solid rgba(255,255,255,0.3);
  }}
  .diff-header {{
    background: linear-gradient(135deg, #fa709a 0%, #fee140 100%);
    color: #333; padding: 16px 24px;
    display: flex; align-items: center; gap: 16px;
  }}
  .diff-header .diff-title {{ font-size: 1.1rem; font-weight: 900; }}
  .diff-header .diff-meta  {{ font-size: 0.85rem; opacity: 0.9; }}
  .diff-badges {{ display: flex; gap: 10px; margin-left: auto; flex-wrap: wrap; }}
  .diff-badge {{
    padding: 5px 14px; border-radius: 20px;
    font-size: 0.85rem; font-weight: 800; 
    border: 2px solid rgba(255,255,255,0.6);
  }}
  .db-booked {{ background: linear-gradient(135deg, #f093fb, #f5576c); }}
  .db-signed {{ background: linear-gradient(135deg, #ff6b6b, #ee5a24); }}
  .db-online {{ background: linear-gradient(135deg, #a18cd1, #fbc2eb); }}
  .db-update {{ background: linear-gradient(135deg, #667eea, #764ba2); }}
  .diff-table-wrap {{ overflow-x: auto; padding: 16px 20px; }}
  .diff-table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
  .diff-table th {{
    background: linear-gradient(135deg, #f5f7fa, #e8ecf1); 
    color: #555; padding: 10px 14px;
    text-align: center; border-bottom: 2px solid #e0e4ec; white-space: nowrap;
    font-weight: 700;
  }}
  .diff-table td {{
    padding: 10px 14px; text-align: center;
    border-bottom: 1px solid #f5f5f5;
    font-weight: 600;
  }}
  .diff-table tr:hover td {{ background: #f8f9ff; }}
  .arrow-cell {{ font-size: 1.1rem; color: #888; font-weight: 700; }}
  .ct-booked {{ background: linear-gradient(135deg, #f093fb, #f5576c); color: #fff; border-radius: 12px; padding: 4px 10px; font-weight: 800; font-size:0.85rem; }}
  .ct-signed {{ background: linear-gradient(135deg, #ff6b6b, #ee5a24); color: #fff; border-radius: 12px; padding: 4px 10px; font-weight: 800; font-size:0.85rem; }}
  .ct-online {{ background: linear-gradient(135deg, #a18cd1, #fbc2eb); color: #fff; border-radius: 12px; padding: 4px 10px; font-weight: 800; font-size:0.85rem; }}
  .ct-update {{ background: linear-gradient(135deg, #667eea, #764ba2); color: #fff; border-radius: 12px; padding: 4px 10px; font-weight: 800; font-size:0.85rem; }}
  .ct-other  {{ background: #888; color: #fff; border-radius: 12px; padding: 4px 10px; font-weight: 700; font-size:0.85rem; }}
  .no-change-tip {{
    padding: 28px; text-align: center; 
    color: #888;
    font-size: 1rem; font-weight: 700;
    background: linear-gradient(135deg, #f5f7fa, #e8ecf1);
    border-radius: 12px;
    margin: 12px;
  }}

  /* ===== 楼层详情展开/收起 ===== */
  .toggle-btn {{
    padding: 12px 24px;
    background: linear-gradient(135deg, #f5f7fa, #e8ecf1);
    border-top: 1px solid #e0e4ec;
    cursor: pointer;
    text-align: center;
    font-size: 0.95rem;
    color: #667eea;
    font-weight: 800;
    user-select: none;
    transition: all 0.2s;
  }}
  .toggle-btn:hover {{
    background: linear-gradient(135deg, #e9eff7, #dfe7f5);
  }}
  .toggle-icon {{
    display: inline-block;
    transition: transform 0.2s;
    margin-right: 6px;
  }}
  .floor-details-container {{
    display: none; /* 默认隐藏 */
  }}
  /* ===== 非重点楼栋提示（已弃用） ===== */
  .no-detail-tip {{
    padding: 12px 20px; font-size: 0.82rem; color: #aaa;
    background: #fafafa; border-top: 1px solid #f0f0f0;
    font-style: italic;
  }}

  /* ===== 官方统计 ===== */
  .official-table {{ border-collapse: collapse; width: 100%; font-size: 0.88rem; }}
  .official-table td {{ padding: 8px 16px; border-bottom: 1px solid #eee; }}
  .official-table td:first-child {{ color: #888; width: 260px; }}
  .official-table td:last-child {{ font-weight: 600; }}

  /* ===== 页脚 ===== */
  .footer {{
    text-align: center; color: rgba(255,255,255,0.9); 
    font-size: 0.85rem; font-weight: 600;
    padding: 32px 0 48px;
  }}
  @media (max-width: 600px) {{
    .top-bar {{ padding: 12px 14px; }}
    .top-bar h1 {{ font-size: 1.1rem; }}
    .container {{ padding: 12px 8px; }}
    .room-cell {{ width: 52px; height: 27px; font-size: 0.67rem; }}
  }}
</style>
</head>
<body>

<div class="top-bar">
  <div>
    <div class="h1"  style="font-size:1.3rem;font-weight:800;">🏢 {project_name} — 楼盘预订/网签情况</div>
    <div class="meta">{project_info.get('坐落位置','')} &nbsp;|&nbsp; {project_info.get('开发企业','')} &nbsp;|&nbsp; 预售证: {project_info.get('预售许可证编号','')}</div>
  </div>
  <div class="update-time">数据抓取时间<br>{now_str}</div>
</div>

<div class="container">

  <!-- 总览数据卡 -->
  <div class="overview">
    <div class="ov-card ov-total">
      <div class="ov-num">{total_rooms}</div>
      <div class="ov-label">总房间数</div>
    </div>
    <div class="ov-card ov-avail">
      <div class="ov-num">{total_available}</div>
      <div class="ov-label">可售</div>
    </div>
    <div class="ov-card ov-booked">
      <div class="ov-num">{total_booked}</div>
      <div class="ov-label">已预订</div>
    </div>
    <div class="ov-card ov-signed">
      <div class="ov-num">{total_signed}</div>
      <div class="ov-label">已签约</div>
    </div>
    <div class="ov-card ov-sold">
      <div class="ov-num">{total_sold}</div>
      <div class="ov-label">已出售（预订+签约）{sold_pct}%</div>
    </div>
    <div class="ov-card ov-unavail">
      <div class="ov-num">{total_unavailable}</div>
      <div class="ov-label">不可售</div>
    </div>
  </div>

  <!-- 楼栋汇总表 -->
  <div class="section-title">📊 楼栋汇总</div>
  <div class="summary-table-wrap">
    <table class="summary-table">
      <thead>
        <tr>
          <th>楼栋</th>
          <th>批准套数</th>
          <th style="min-width:220px;">状态比例</th>
          <th>已出售比例</th>
        </tr>
      </thead>
      <tbody>
        {''.join(_build_summary_row(s, total_rooms) for s in summary)}
        <tr>
          <td><strong>合计</strong></td>
          <td><strong>{sum(int(s['批准销售套数']) for s in summary if str(s['批准销售套数']).isdigit())}</strong></td>
          <td>
            <div class="ratio-bar-wrap">
              <div class="ratio-bar">
                <div class="rb-seg rb-avail"  style="width:{total_available/total_rooms*100:.1f}%" title="可售"></div>
                <div class="rb-seg rb-booked" style="width:{total_booked/total_rooms*100:.1f}%"    title="已预订"></div>
                <div class="rb-seg rb-signed" style="width:{total_signed/total_rooms*100:.1f}%"    title="已签约"></div>
                <div class="rb-seg rb-unavail"style="width:{total_unavailable/total_rooms*100:.1f}%"title="不可售"></div>
                <div class="rb-seg rb-other"  style="width:{max(0,100-total_available/total_rooms*100-total_booked/total_rooms*100-total_signed/total_rooms*100-total_unavailable/total_rooms*100):.1f}%" title="其他"></div>
              </div>
              <div class="ratio-labels">
                <span class="rl-item"><span class="rl-dot rl-avail"></span>可售 {total_available}</span>
                <span class="rl-item"><span class="rl-dot rl-booked"></span>已预订 {total_booked}</span>
                <span class="rl-item"><span class="rl-dot rl-signed"></span>已签约 {total_signed}</span>
                <span class="rl-item"><span class="rl-dot rl-unavail"></span>不可售 {total_unavailable}</span>
              </div>
            </div>
          </td>
          <td><strong>{sold_pct}%</strong></td>
        </tr>
      </tbody>
    </table>
  </div>

  <!-- 与上次数据对比 -->
  {_build_diff_section(changes, changes_by_building, prev_label)}

  <!-- 楼栋快速导航 -->
  <div class="section-title">🏗️ 各楼栋详情 <span style="font-size:0.78rem;font-weight:400;color:#888;margin-left:8px;">（点击&quot;查看楼层详情&quot;展开查看）</span></div>
  <div class="bld-nav">
    {''.join(f'<a href="#bld-{s["楼栋名称"]}">{s["楼栋名称"]}</a>' for s in summary)}
  </div>

  <!-- 各楼栋楼盘表 -->
  {buildings_html}

</div>

<div class="footer">
  数据来源：北京市住房和城乡建设委员会官网 &nbsp;|&nbsp; 抓取时间：{now_str}<br>
  仅供参考，以官网实时数据为准
</div>

{js_code}

</body>
</html>"""

    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  ✅ HTML 报告已保存: {output_file}")


def generate_mobile_html(project_info, summary, all_rooms, output_file,
                          prev_data=None, prev_label=None, changes=None):
    """生成移动端优化的 HTML 报告"""
    # 按楼栋分组房间数据
    rooms_by_building = {}
    for room in all_rooms:
        name = room['building_name']
        rooms_by_building.setdefault(name, []).append(room)
    
    # 统计总计
    total_rooms = len(all_rooms)
    total_booked = sum(1 for r in all_rooms if r['bg_color'] in BOOKED_COLORS)
    total_signed = sum(1 for r in all_rooms if r['bg_color'] in SIGNED_COLORS)
    total_available = sum(1 for r in all_rooms if r['bg_color'] == '#33cc00')
    total_unavailable = sum(1 for r in all_rooms if r['bg_color'] == '#cccccc')
    total_sold = total_booked + total_signed
    total_approved = 0
    for s in summary:
        try:
            total_approved += int(s['批准销售套数']) if s['批准销售套数'] else 0
        except Exception:
            pass
    sold_pct = f'{total_sold/total_approved*100:.1f}' if total_approved > 0 else '0'
    
    now_str = datetime.now().strftime('%Y年%m月%d日')
    project_name = project_info.get('项目名称', '星寰时代')
    
    # 颜色定义
    COLOR_DISPLAY = {
        '#cccccc': ('#CCCCCC', '不可售'),
        '#33cc00': ('#33CC00', '可售'),
        '#ffcc99': ('#FFCC99', '已预订'),
        '#ff0000': ('#FF4444', '已签约'),
        '#ffff00': ('#FFD700', '已办理预售抵押'),
        '#d2691e': ('#D2691E', '网上联机备案'),
        '#00ffff': ('#00DDDD', '资格核验中'),
    }
    
    def room_color_style(bg_color):
        if bg_color in COLOR_DISPLAY:
            return COLOR_DISPLAY[bg_color][0]
        return '#EEEEEE'
    
    def room_text_color(bg_color):
        dark_bg = {'#ff0000', '#d2691e', '#33cc00'}
        if bg_color in dark_bg:
            return '#FFFFFF'
        return '#333333'
    
    # 构建各楼栋的HTML
    buildings_html = ''
    for s in summary:
        bname = s['楼栋名称']
        rooms = rooms_by_building.get(bname, [])
        total = s['楼盘表_总房间数']
        booked = s['已预订套数']
        signed = s['已签约套数']
        available = s['可售套数']
        unavailable = s['不可售套数']
        sold_ratio = s['已出售(预订+签约)比例']
        
        # 按楼层组织房间
        floors_map = {}
        for room in rooms:
            fn = room['floor_natural']
            floors_map.setdefault(fn, []).append(room)
        
        sorted_floors = sorted(
            floors_map.keys(),
            key=lambda x: int(str(x)) if str(x).lstrip('-').isdigit() else 0,
            reverse=True
        )
        
        # 构建楼层表格
        floor_rows_html = ''
        for fn in sorted_floors:
            floor_rooms = floors_map[fn]
            floor_rooms.sort(key=lambda r: r['room_no'])
            rooms_cells = ''
            for room in floor_rooms:
                bg = room_color_style(room['bg_color'])
                fg = room_text_color(room['bg_color'])
                status = room['status']
                rno = room['room_no']
                rooms_cells += f'''<div class="room-cell" style="background:{bg};color:{fg};" title="{rno} - {status}">{rno}</div>'''
            floor_rows_html += f'''
            <tr>
              <td class="floor-label">{fn}层</td>
              <td class="rooms-td">{rooms_cells}</td>
            </tr>'''
        
        buildings_html += f'''
        <div class="building-card">
          <div class="building-header" onclick="toggleMobileFloor('{bname}')">
            <div class="bld-name">{bname}</div>
            <div class="bld-stats">
              <div class="stat-pill pill-available">{available}</div>
              <div class="stat-pill pill-booked">{booked}</div>
              <div class="stat-pill pill-signed">{signed}</div>
              <div class="stat-pill pill-sold">{sold_ratio}</div>
            </div>
            <div class="toggle-arrow">▼</div>
          </div>
          <div id="mobile-floor-{bname}" class="mobile-floor-container">
            <div class="ratio-display">
              已出售: <span class="sold-highlight">{sold_ratio}</span>
            </div>
            <div class="floor-table-wrap">
              <table class="floor-table">
                <thead><tr><th>楼层</th><th>房间</th></tr></thead>
                <tbody>{floor_rows_html}</tbody>
              </table>
            </div>
          </div>
        </div>'''
    
    # 构建楼栋汇总表格
    summary_html = '''
    <div class="section-title">📊 楼栋汇总</div>
    <div class="summary-table-wrap">
      <table class="summary-table">
        <thead>
          <tr>
            <th>楼栋</th>
            <th>批准</th>
            <th>可售</th>
            <th>预订</th>
            <th>签约</th>
            <th>不可售</th>
            <th>已售</th>
          </tr>
        </thead>
        <tbody>'''
    
    for s in summary:
        total = s['批准销售套数']
        available = s['可售套数']
        booked = s['已预订套数']
        signed = s['已签约套数']
        unavailable = s['不可售套数']
        sold_ratio = s['已出售(预订+签约)比例']
        bname = s['楼栋名称']
        summary_html += f'''
          <tr>
            <td class="td-bname">{bname}</td>
            <td class="td-num">{total}</td>
            <td class="td-num td-avail">{available}</td>
            <td class="td-num td-booked">{booked}</td>
            <td class="td-num td-signed">{signed}</td>
            <td class="td-num td-unavail">{unavailable}</td>
            <td class="td-ratio">{sold_ratio}</td>
          </tr>'''
    
    summary_html += '''
        </tbody>
      </table>
    </div>'''
    
    # 构建对比部分（如果有变动）
    diff_html = ''
    if changes:
        n_bk = sum(1 for c in changes if c['change_type'] == 'booked')
        n_sg = sum(1 for c in changes if c['change_type'] == 'signed')
        n_on = sum(1 for c in changes if c['change_type'] == 'online_record')
        n_up = sum(1 for c in changes if c['change_type'] == 'status_update')
        n_ot = sum(1 for c in changes if c['change_type'] not in ['booked', 'signed', 'online_record', 'status_update'])
        
        badges = []
        if n_bk: badges.append(f'<div class="diff-badge db-booked">预订+{n_bk}</div>')
        if n_sg: badges.append(f'<div class="diff-badge db-signed">签约+{n_sg}</div>')
        if n_on: badges.append(f'<div class="diff-badge db-online">备案+{n_on}</div>')
        if n_up: badges.append(f'<div class="diff-badge db-update">更新+{n_up}</div>')
        if n_ot: badges.append(f'<div class="diff-badge db-other">其他+{n_ot}</div>')
        
        # 构建变动明细列表
        changes_list_html = ''
        for c in changes:
            ct = c['change_type']
            if ct == 'booked':
                cls = 'chg-booked'
                ct_text = '预订'
            elif ct == 'signed':
                cls = 'chg-signed'
                ct_text = '新增签约'
            elif ct == 'online_record':
                cls = 'chg-online'
                ct_text = '网上联机备案'
            elif ct == 'status_update':
                cls = 'chg-update'
                ct_text = '状态更新'
            else:
                cls = 'chg-other'
                ct_text = '变动'
            
            old_color = c.get('old_color') or room_color_style(c['old_status'])
            new_color = c.get('new_color') or room_color_style(c['new_status'])
            
            changes_list_html += f'''
            <div class="change-item">
                <div class="change-room">
                    <span class="change-building">{c['building_name']}</span>
                    <span class="change-floor">{c['floor_natural']}层</span>
                    <span class="change-rno">{c['room_no']}</span>
                </div>
                <div class="change-stats">
                    <span class="change-tag {cls}">{ct_text}</span>
                    <div class="change-arrow">
                        <span class="change-status"><span class="color-dot" style="background:{old_color}"></span>{c['old_status']}</span>
                        <span>→</span>
                        <span class="change-status"><span class="color-dot" style="background:{new_color}"></span>{c['new_status']}</span>
                    </div>
                </div>
            </div>'''
        
        if badges or changes_list_html:
            diff_html = f'''
            <div class="diff-section">
                <div class="diff-title">📊 变动统计</div>
                <div class="diff-badges">{"".join(badges)}</div>
                <div class="changes-list">
                    {changes_list_html}
                </div>
            </div>'''
    
    # 构建 JavaScript 代码
    js_code = '''
    <script>
    function toggleMobileFloor(buildingName) {
      var containerId = 'mobile-floor-' + buildingName;
      var container = document.getElementById(containerId);
      var header = container.previousElementSibling;
      var arrow = header.querySelector('.toggle-arrow');
      if (container.style.display === 'none' || container.style.display === '') {
        container.style.display = 'block';
        arrow.classList.add('open');
      } else {
        container.style.display = 'none';
        arrow.classList.remove('open');
      }
    }
    </script>
    '''
    
    # 构建 HTML 代码
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
<title>{project_name}</title>
<style>
* {{ box-sizing: border-box; margin: 0; padding: 0; -webkit-tap-highlight-color: transparent; }}
body {{
  font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
  background: linear-gradient(160deg, #fdf6f0 0%, #faf0f4 50%, #f0f4fa 100%);
  background-attachment: fixed;
  min-height: 100vh;
  color: #3d3030;
  font-size: 14px;
  line-height: 1.5;
}}
.top-bar {{
  background: linear-gradient(135deg, #f7e8e8 0%, #f5e0ec 50%, #e8e4f5 100%);
  color: #3d3030;
  padding: 16px 16px 24px;
  position: sticky;
  top: 0;
  z-index: 100;
  box-shadow: 0 4px 16px rgba(180,140,140,0.12);
  border-bottom-left-radius: 24px;
  border-bottom-right-radius: 24px;
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
}}
.top-bar h1 {{ 
  font-size: 20px; 
  font-weight: 800; 
  margin-bottom: 6px;
  color: #5c3d4a;
  text-shadow: none;
  letter-spacing: 1px;
}}
.top-bar .meta {{ 
  font-size: 13px; 
  opacity: 0.95;
  background: rgba(255,255,255,0.55);
  color: #7a5060;
  padding: 4px 12px;
  border-radius: 20px;
  display: inline-block;
  margin-top: 4px;
}}
.top-bar .update-time {{ 
  font-size: 12px; 
  opacity: 0.85; 
  text-align: right;
  background: rgba(255,255,255,0.55);
  color: #8a6a72;
  padding: 5px 12px;
  border-radius: 20px;
  display: inline-block;
  align-self: flex-start;
  margin-left: 12px;
}}
.container {{ padding: 16px 12px 24px; max-width: 100%; }}
.overview {{
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 10px;
  margin-bottom: 20px;
}}
.ov-card {{
  background: #fff;
  border-radius: 16px;
  padding: 14px 8px;
  box-shadow: 0 3px 10px rgba(160,120,130,0.08);
  text-align: center;
  border: 1px solid rgba(220,200,210,0.4);
  position: relative;
  overflow: hidden;
}}
.ov-card::before {{
  content: '';
  position: absolute;
  top: 0;
  left: 0;
  right: 0;
  height: 4px;
}}
.ov-card.ov-total::before {{ background: linear-gradient(90deg, #c5b4e3, #b8a4d8); }}
.ov-card.ov-avail::before {{ background: linear-gradient(90deg, #a8c5b5, #b8d4c4); }}
.ov-card.ov-booked::before {{ background: linear-gradient(90deg, #e8b4c0, #dda0b0); }}
.ov-card.ov-signed::before {{ background: linear-gradient(90deg, #e8a090, #d49080); }}
.ov-card.ov-sold::before {{ background: linear-gradient(90deg, #d4b8cc, #c8a8c0); }}
.ov-card.ov-unavail::before {{ background: linear-gradient(90deg, #c8c4c0, #d8d4d0); }}
.ov-card .ov-num {{ font-size: 24px; font-weight: 900; line-height: 1.2; }}
.ov-card.ov-total .ov-num {{ color: #8b74b8; }}
.ov-card.ov-avail .ov-num {{ color: #6a9e88; }}
.ov-card.ov-booked .ov-num {{ color: #c47888; }}
.ov-card.ov-signed .ov-num {{ color: #c07060; }}
.ov-card.ov-sold .ov-num {{ color: #a07898; }}
.ov-card.ov-unavail .ov-num {{ color: #9a9490; }}
.ov-card .ov-label {{ font-size: 12px; color: #8a7878; margin-top: 6px; font-weight: 500; }}
.section-title {{
  font-size: 16px;
  font-weight: 700;
  color: #5c3d4a;
  margin: 20px 0 12px;
  padding: 0;
  border-left: none;
  display: flex;
  align-items: center;
  gap: 8px;
}}
.section-title::before {{
  content: '';
  width: 4px;
  height: 18px;
  background: linear-gradient(180deg, #e8a8b8, #c5b4e3);
  border-radius: 3px;
}}
.building-card {{
  background: #fff;
  border-radius: 18px;
  box-shadow: 0 3px 12px rgba(160,120,130,0.1);
  margin-bottom: 14px;
  overflow: hidden;
  border: 1px solid rgba(220,200,210,0.5);
}}
.building-header {{
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 14px 16px;
  background: linear-gradient(135deg, #ede0f0 0%, #e8d8ec 100%);
  color: #5c3d4a;
  cursor: pointer;
}}
.bld-name {{ font-size: 16px; font-weight: 700; flex: 1; color: #5c3d4a; }}
.bld-stats {{ display: flex; gap: 8px; margin-right: 10px; }}
.stat-pill {{
  padding: 4px 9px;
  border-radius: 10px;
  font-size: 11px;
  font-weight: 600;
  border: 1px solid rgba(255,255,255,0.8);
  color: #5c3d4a;
  background: rgba(255,255,255,0.5);
}}
.pill-available {{ background: rgba(168,197,181,0.4); border-color: rgba(106,158,136,0.5); color: #4a7860; }}
.pill-booked {{ background: rgba(232,180,192,0.4); border-color: rgba(196,120,136,0.5); color: #9a5060; }}
.pill-signed {{ background: rgba(224,160,144,0.4); border-color: rgba(192,112,96,0.5); color: #904838; }}
.pill-sold {{ background: rgba(212,184,204,0.4); border-color: rgba(160,120,152,0.5); color: #7a4870; }}
.toggle-arrow {{
  font-size: 18px;
  transition: transform 0.3s;
}}
.toggle-arrow.open {{ transform: rotate(180deg); }}
.mobile-floor-container {{
  display: none;
  padding: 12px 14px;
  background: #fdf8fa;
}}
.ratio-display {{
  text-align: center;
  margin-bottom: 10px;
  font-size: 14px;
  font-weight: 600;
  color: #555;
}}
.sold-highlight {{
  background: linear-gradient(135deg, #d4909e 0%, #c07898 100%);
  -webkit-background-clip: text;
  -webkit-text-fill-color: transparent;
  background-clip: text;
  font-weight: 800;
  font-size: 18px;
}}
.floor-table-wrap {{ overflow-x: auto; }}
.floor-table {{
  border-collapse: collapse;
  width: 100%;
  font-size: 13px;
}}
.floor-table th {{
  background: linear-gradient(135deg, #f5f0f4, #ede8f0);
  color: #7a6070;
  font-size: 13px;
  padding: 10px 12px;
  text-align: left;
  border-bottom: 1px solid #e0d8e4;
  font-weight: 600;
}}
.floor-label {{
  padding: 10px 12px;
  font-size: 14px;
  color: #8a7878;
  white-space: nowrap;
  vertical-align: top;
  border-bottom: 1px solid #f0eaee;
  font-weight: 500;
  width: 60px;
}}
.rooms-td {{
  padding: 8px 10px;
  border-bottom: 1px solid #f0eaee;
}}
.room-cell {{
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 46px;
  height: 30px;
  margin: 3px;
  border-radius: 8px;
  font-size: 12px;
  font-weight: 700;
  border: none;
  box-shadow: 0 2px 4px rgba(0,0,0,0.08);
}}
.diff-section {{
  background: #fff;
  border-radius: 18px;
  box-shadow: 0 3px 12px rgba(160,120,130,0.1);
  margin-bottom: 18px;
  overflow: hidden;
  border: 1px solid rgba(220,200,210,0.5);
}}
.diff-title {{
  background: linear-gradient(135deg, #f5e0e8 0%, #ede4f5 100%);
  color: #5c3d4a;
  padding: 14px 18px;
  font-size: 15px;
  font-weight: 700;
}}
.diff-badges {{
  display: flex;
  gap: 10px;
  padding: 14px 18px;
  flex-wrap: wrap;
}}
.diff-badge {{
  padding: 7px 14px;
  border-radius: 20px;
  font-size: 12px;
  font-weight: 600;
  border: 1px solid rgba(255,255,255,0.8);
  color: #5c3d4a;
}}
.db-booked {{ background: linear-gradient(135deg, #f0d0da, #e8c0cc); }}
.db-signed {{ background: linear-gradient(135deg, #f0d4c8, #e8c4b4); }}
.db-online {{ background: linear-gradient(135deg, #ddd0f0, #d0c4e8); }}
.db-update {{ background: linear-gradient(135deg, #d0d8f0, #c4cce8); }}
.db-other {{ background: rgba(210,200,200,0.6); }}
.summary-table-wrap {{
  background: #fff;
  border-radius: 18px;
  box-shadow: 0 3px 12px rgba(160,120,130,0.1);
  margin-bottom: 18px;
  overflow: hidden;
  padding: 14px;
  border: 1px solid rgba(220,200,210,0.5);
}}
.summary-table {{
  width: 100%;
  border-collapse: collapse;
  font-size: 12px;
}}
.summary-table th {{
  background: linear-gradient(135deg, #ede0f0 0%, #e4d8ec 100%);
  color: #7a5a70;
  padding: 12px 6px;
  text-align: center;
  font-weight: 700;
  border: none;
  font-size: 11px;
}}
.summary-table th:first-child {{ border-top-left-radius: 10px; }}
.summary-table th:last-child {{ border-top-right-radius: 10px; }}
.summary-table td {{
  padding: 12px 6px;
  text-align: center;
  border-bottom: 1px solid #f5f5f5;
  font-weight: 700;
}}
.td-bname {{
  color: #5c3d4a;
  font-weight: 700 !important;
  font-size: 13px;
  text-align: left !important;
}}
.td-num {{ color: #7a7070; }}
.td-avail {{ color: #6a9e88 !important; }}
.td-booked {{ color: #c47888 !important; }}
.td-signed {{ color: #c07060 !important; }}
.td-unavail {{ color: #9a9490 !important; }}
.td-ratio {{
  color: #a07898 !important;
  font-size: 12px;
  padding: 12px 6px !important;
  display: table-cell;
  vertical-align: middle;
  font-weight: 700;
}}
.changes-list {{
  padding: 0 18px 18px;
}}
.change-item {{
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 14px 0;
  border-bottom: 1px solid #f5f5f5;
}}
.change-item:last-child {{ border-bottom: none; }}
.change-room {{
  font-size: 15px;
  font-weight: 600;
  color: #5c3d4a;
}}
.change-building {{
  background: linear-gradient(135deg, #ede0f0, #e4d4ec);
  color: #7a5a70;
  padding: 4px 10px;
  border-radius: 8px;
  font-size: 12px;
  margin-right: 8px;
  font-weight: 600;
}}
.change-floor {{
  color: #888;
  font-size: 14px;
  margin-right: 6px;
}}
.change-rno {{
  color: #5c3d4a;
  font-size: 16px;
  font-weight: 700;
}}
.change-stats {{
  display: flex;
  flex-direction: column;
  align-items: flex-end;
  gap: 6px;
}}
.change-tag {{
  font-size: 12px;
  font-weight: 600;
  padding: 5px 12px;
  border-radius: 10px;
  color: #5c3d4a;
}}
.chg-booked {{ background: linear-gradient(135deg, #f0d0da, #e8c0cc); }}
.chg-signed {{ background: linear-gradient(135deg, #f0d4c8, #e8c4b4); }}
.chg-online {{ background: linear-gradient(135deg, #ddd0f0, #d0c4e8); }}
.chg-update {{ background: linear-gradient(135deg, #d0d8f0, #c4cce8); }}
.chg-other {{ background: #d8d0d0; }}
.change-arrow {{
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 14px;
  color: #999;
  font-weight: 600;
}}
.color-dot {{
  width: 16px;
  height: 16px;
  border-radius: 50%;
  border: 2px solid rgba(255,255,255,0.5);
  box-shadow: 0 2px 4px rgba(0,0,0,0.1);
}}
.change-status {{
  display: inline-flex;
  align-items: center;
  gap: 4px;
  color: #7a7070;
  font-size: 12px;
  white-space: nowrap;
}}
.footer {{
  text-align: center;
  color: #b0909a;
  font-size: 12px;
  padding: 24px 16px 40px;
  font-weight: 400;
}}
</style>
</head>
<body>

<div class="top-bar">
  <div>
    <h1>🏢 {project_name}</h1>
    <div class="meta">{project_info.get('坐落位置','')}</div>
  </div>
  <div class="update-time">更新: {now_str}</div>
</div>

<div class="container">
  <div class="overview">
    <div class="ov-card ov-total">
      <div class="ov-num">{total_rooms}</div>
      <div class="ov-label">总房间</div>
    </div>
    <div class="ov-card ov-avail">
      <div class="ov-num">{total_available}</div>
      <div class="ov-label">可售</div>
    </div>
    <div class="ov-card ov-booked">
      <div class="ov-num">{total_booked}</div>
      <div class="ov-label">预订</div>
    </div>
    <div class="ov-card ov-signed">
      <div class="ov-num">{total_signed}</div>
      <div class="ov-label">签约</div>
    </div>
    <div class="ov-card ov-sold">
      <div class="ov-num">{total_sold}</div>
      <div class="ov-label">已售（预订+签约）{sold_pct}%</div>
    </div>
    <div class="ov-card ov-unavail">
      <div class="ov-num">{total_unavailable}</div>
      <div class="ov-label">不可售</div>
    </div>
  </div>
  {diff_html}
  {summary_html}
  <div class="section-title">🏗️ 各楼栋</div>
  {buildings_html}
</div>

<div class="footer">
  数据来源：北京市住建委官网 | 抓取时间：{now_str}<br>
  仅供参考，以官网实时数据为准
</div>

{js_code}

</body>
</html>"""
    
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  ✅ 移动端 HTML 报告已保存: {output_file}")


def main():
    print("=" * 65)
    print("北京住建委 - 星寰时代(寰逸佳苑)楼盘预订/网签情况爬虫")
    print(f"项目ID: {PROJECT_ID}")
    print(f"开始时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 65)

    # Step 1: 获取项目概况
    print("\n[1] 获取项目基本信息...")
    main_url = (f"{BASE_URL}/eportal/ui?pageId={PROJECT_PAGE_ID}"
                f"&projectID={PROJECT_ID}&systemID={SYSTEM_ID}&srcId=1")
    main_html = get_page(main_url)
    project_info = {}
    if main_html:
        project_info = parse_project_info(main_html)
        print(f"  项目名称: {project_info.get('项目名称', '未知')}")
        print(f"  坐落位置: {project_info.get('坐落位置', '未知')}")
        print(f"  开发企业: {project_info.get('开发企业', '未知')}")
        print(f"  预售许可证: {project_info.get('预售许可证编号', '未知')}")
        for k, v in project_info.items():
            if k.startswith('签约统计'):
                print(f"  {k}: {v}")

    # Step 2: 获取全部楼栋列表
    print("\n[2] 获取楼栋列表...")
    buildings = get_all_buildings(PROJECT_ID, SYSTEM_ID)
    print(f"  共找到 {len(buildings)} 个楼栋")

    if not buildings:
        print("[!] 未找到楼栋信息，退出")
        return

    # Step 3: 逐楼栋爬取楼盘表
    print(f"\n[3] 开始逐栋爬取楼盘表（共{len(buildings)}栋）...")
    all_rooms = []

    for i, bld in enumerate(buildings, 1):
        print(f"\n  [{i}/{len(buildings)}]", end=' ')
        rooms = scrape_building(bld, PROJECT_ID, SYSTEM_ID, CATEGORY_ID)
        all_rooms.extend(rooms)
        if i < len(buildings):
            time.sleep(0.8)  # 礼貌性延时

    approved_total = sum(
        int(str(b.get('approved_units', '0')).strip())
        for b in buildings
        if str(b.get('approved_units', '')).strip().isdigit()
    )
    if approved_total and len(all_rooms) != approved_total:
        print(f"\n[!] 本次抓取房间数 {len(all_rooms)} 与批准套数合计 {approved_total} 不一致，疑似页面临时返回不完整。")
        print("[!] 已中止生成文件，请稍后重试。")
        return

    print(f"\n[4] 生成统计汇总...")
    print(f"  总房间数: {len(all_rooms)}")
    summary = generate_summary(buildings, all_rooms)

    # Step 5: 保存 Excel + HTML（输出到脚本目录下的 outputs/）
    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(base_dir, OUTPUT_DIRNAME)
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    excel_file = os.path.join(output_dir, f"星寰时代楼盘表_{timestamp}.xlsx")
    html_file  = os.path.join(output_dir, f"星寰时代楼盘表_{timestamp}.html")
    mobile_html_file  = os.path.join(output_dir, f"星寰时代楼盘表_{timestamp}_mobile.html")

    # 读取上次数据做对比（在生成本次 Excel 之前读，这样拿到的是上次的文件）
    print(f"\n[4.5] 读取上次数据进行对比...")
    prev_data, prev_label = load_prev_data(output_dir)
    changes = compare_data(all_rooms, prev_data)
    if changes:
        n_bk = sum(1 for c in changes if c['change_type'] == 'booked')
        n_sg = sum(1 for c in changes if c['change_type'] == 'signed')
        n_on = sum(1 for c in changes if c['change_type'] == 'online_record')
        n_up = sum(1 for c in changes if c['change_type'] == 'status_update')
        n_ot = sum(1 for c in changes if c['change_type'] == 'other')
        print(f"  共发现 {len(changes)} 处状态变化: 新增预订 {n_bk}, 新增签约 {n_sg}, 网上联机备案 {n_on}, 状态更新 {n_up}, 其他 {n_ot}")
    else:
        print(f"  {'无上次数据，跳过对比' if not prev_data else '与上次相比无变化'}")

    print(f"\n[5] 保存 Excel: {excel_file}")
    with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
        # Sheet1: 项目概况
        pd.DataFrame([{'项目信息': k, '内容': v} for k, v in project_info.items()]).to_excel(
            writer, sheet_name='项目概况', index=False)

        # Sheet2: 楼栋汇总（预订+签约）
        pd.DataFrame(summary).to_excel(writer, sheet_name='楼栋汇总', index=False)

        # Sheet3: 全部房间明细
        if all_rooms:
            pd.DataFrame(all_rooms).to_excel(writer, sheet_name='房间明细', index=False)

        # Sheet4: 已预订房间
        booked_rooms = [r for r in all_rooms if r['bg_color'] in BOOKED_COLORS]
        if booked_rooms:
            pd.DataFrame(booked_rooms).to_excel(writer, sheet_name='已预订房间', index=False)

        # Sheet5: 已签约房间（含网上联机备案）
        signed_rooms = [r for r in all_rooms if r['bg_color'] in SIGNED_COLORS]
        if signed_rooms:
            pd.DataFrame(signed_rooms).to_excel(writer, sheet_name='已签约房间', index=False)

        # Sheet6: 状态变动明细（有对比数据时才生成）
        if changes:
            pd.DataFrame(changes).to_excel(writer, sheet_name='状态变动明细', index=False)

    print(f"\n[6] 生成 HTML 报告: {html_file}")
    generate_html(project_info, summary, all_rooms, html_file,
                  prev_data=prev_data, prev_label=prev_label, changes=changes)
    
    print(f"\n[7] 生成 移动端 HTML 报告: {mobile_html_file}")
    generate_mobile_html(project_info, summary, all_rooms, mobile_html_file,
                        prev_data=prev_data, prev_label=prev_label, changes=changes)

    # Step 6: 打印汇总
    print("\n" + "=" * 65)
    print("【各楼栋预订/签约情况汇总】")
    print("=" * 65)
    print(f"{'楼栋名称':<12} {'批准套数':>7} {'可售':>5} {'已预订':>7} {'已签约':>7} {'已出售%':>9}")
    print("-" * 65)

    total_approved = 0
    total_booked = 0
    total_signed = 0
    total_available = 0

    for s in summary:
        print(f"{s['楼栋名称']:<12} "
              f"{str(s['批准销售套数']):>7} "
              f"{s['可售套数']:>5} "
              f"{s['已预订套数']:>7} "
              f"{s['已签约套数']:>7} "
              f"{s['已出售(预订+签约)比例']:>9}")
        try:
            total_approved += int(s['批准销售套数']) if s['批准销售套数'] else 0
        except Exception:
            pass
        total_booked += s['已预订套数']
        total_signed += s['已签约套数']
        total_available += s['可售套数']

    total_sold = total_booked + total_signed
    sold_pct = f"{total_sold/total_approved*100:.1f}%" if total_approved > 0 else "N/A"
    print("-" * 65)
    print(f"{'合计':<12} {total_approved:>7} {total_available:>5} {total_booked:>7} {total_signed:>7} {sold_pct:>9}")

    print("\n【官方期房签约统计（网站公示）】")
    for k, v in project_info.items():
        if k.startswith('签约统计'):
            print(f"  {k}: {v}")

    print(f"\n✅ 完成！")
    print(f"   Excel: {excel_file}")
    print(f"   HTML:  {html_file}")
    print(f"   楼栋数: {len(buildings)} | 房间总数: {len(all_rooms)}")
    print(f"   已预订: {total_booked} 套 | 已签约: {total_signed} 套 | 合计: {total_sold} 套 ({sold_pct})")


if __name__ == '__main__':
    main()
