# -*- coding: utf-8 -*-
"""大乐透 / 双色球 · 梅花易数推演 —— 主逻辑

所有可调参数集中在 config.py, 本文件只保留业务逻辑。
推演体系: 梅花易数「时间起卦」(以目标期开奖日期与开奖时辰起卦)。
    · 起卦 -> 本卦 / 互卦 / 变卦 / 错卦 / 综卦
    · 分体用 -> 论五行生克 -> 判卦气旺衰
    · 以先天八卦数配"号族"、河图五行配号性, 按当前玩法转成号码候选
号码口径: 大乐透 前区 1~35 选 5 / 后区 1~12 选 2；双色球 红球 1~33 选 6 / 蓝球 1~16 选 1。
⚠️ 开奖为独立均匀随机事件, 本程序仅用于代码学习与传统文化演练。
"""
import os
import sys
import re
import time
import importlib
from collections import Counter
from itertools import combinations
from functools import lru_cache
from datetime import datetime, timedelta

# ------- 安卓版：依赖在打包时一并打入，不再运行时 pip 安装 -------
import requests
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

import config as cfg

try:
    from lunardate import LunarDate
    _HAS_LUNAR = True
except Exception as _e:
    LunarDate = None
    _HAS_LUNAR = False


# ============================================================
# 日志回调：桌面运行时打印到控制台，安卓版把日志送给界面显示
# ============================================================
_logger = None


def set_logger(fn):
    """注册日志回调(接收一条字符串)；传 None 则回退到控制台打印。"""
    global _logger
    _logger = fn


def _log(msg, *args):
    if args:
        try:
            msg = msg % args
        except Exception:
            pass
    if _logger is not None:
        try:
            _logger(str(msg))
            return
        except Exception:
            pass
    try:
        print(msg)
    except Exception:
        pass


_BA = cfg.BAGUA
# 三爻(自下而上) -> 先天八卦数 反查表
YAO2NUM = {v['yao']: k for k, v in _BA.items()}


def front_max():
    """当前玩法的前区(红球)号码上限: 大乐透 35 / 双色球 33。"""
    return cfg.FRONT_ALL[-1]


def back_max():
    """当前玩法的后区(蓝球)号码上限: 大乐透 12 / 双色球 16。"""
    return cfg.BACK_ALL[-1]


def front_cols():
    """开奖记录表里前区号码所占列号(自 1 起)。"""
    return list(range(cfg.NUMCOL_START, cfg.NUMCOL_START + cfg.FRONT_COUNT))


def back_cols():
    """开奖记录表里后区号码所占列号(自 1 起)。"""
    start = cfg.NUMCOL_START + cfg.FRONT_COUNT
    return list(range(start, start + cfg.BACK_COUNT))



# ============================================================
# 一、时间起卦
# ============================================================
def solar_to_lunar(dt):
    """公历日期 -> (农历年, 农历月, 农历日)。缺库时回退为公历数字。"""
    if _HAS_LUNAR:
        try:
            ld = LunarDate.from_solar_date(dt.year, dt.month, dt.day)
        except AttributeError:
            ld = LunarDate.fromSolarDate(dt.year, dt.month, dt.day)
        return int(ld.year), int(ld.month), int(ld.day)
    return dt.year, dt.month, dt.day


def shichen_index(hour):
    """小时 -> 时辰地支序 (子=1 ... 亥=12)。23~1 点为子时。"""
    return ((hour + 1) // 2) % 12 + 1


def year_zhi_index(lyear):
    """农历年 -> 年支序 (子=1 ... 亥=12)。"""
    return ((lyear - 4) % 12) + 1


def time_hexagram(dt):
    """梅花易数时间起卦: 返回上卦/下卦先天数与动爻。"""
    ly, lm, ld = solar_to_lunar(dt)
    yn = year_zhi_index(ly)
    hn = shichen_index(dt.hour)
    s = yn + lm + ld
    total = s + hn
    return {
        'year': ly, 'month': lm, 'day': ld, 'hour': dt.hour,
        'year_zhi': yn, 'month_num': lm, 'day_num': ld, 'hour_zhi': hn,
        'sum_ymd': s, 'sum_all': total,
        'upper': s % 8 or 8,
        'lower': total % 8 or 8,
        'moving': total % 6 or 6,
    }


# ============================================================
# 二、成卦: 本卦 / 互卦 / 变卦 / 错卦 / 综卦 / 体用
# ============================================================
def six_yao(upper, lower):
    """上/下卦(先天数) -> 六爻, 自下而上。"""
    return list(_BA[lower]['yao']) + list(_BA[upper]['yao'])


def gua_name(upper, lower):
    return cfg.GUA64.get((upper, lower), ('未知卦', 0))


def hexagram_changes(upper, lower, moving):
    """由本卦推 互卦 / 变卦 / 错卦 / 综卦 (均以 (上卦, 下卦) 表示)。"""
    six = six_yao(upper, lower)
    six_b = list(six)
    six_b[moving - 1] ^= 1                       # 变卦: 动爻阴阳互易
    bian = (YAO2NUM[tuple(six_b[3:6])], YAO2NUM[tuple(six_b[0:3])])
    hu = (YAO2NUM[tuple(six[2:5])], YAO2NUM[tuple(six[1:4])])   # 互卦: 3~5 爻为上, 2~4 爻为下
    six_c = [1 - y for y in six]                 # 错卦: 六爻全变
    cuo = (YAO2NUM[tuple(six_c[3:6])], YAO2NUM[tuple(six_c[0:3])])
    six_z = six[::-1]                            # 综卦: 六爻颠倒
    zong = (YAO2NUM[tuple(six_z[3:6])], YAO2NUM[tuple(six_z[0:3])])
    return {'six': six, 'bian': bian, 'hu': hu, 'cuo': cuo, 'zong': zong}


def wuxing_relation(ti_wx, other_wx):
    """'体' 与 '另一卦' 的五行关系。"""
    if ti_wx == other_wx:
        return '比和'
    if cfg.WUXING_SHENG[other_wx] == ti_wx:
        return '用生体'
    if cfg.WUXING_SHENG[ti_wx] == other_wx:
        return '体生用'
    if cfg.WUXING_KE[ti_wx] == other_wx:
        return '体克用'
    return '用克体'


def wang_shuai(gua_wx, month_wx):
    """卦气旺衰: 当令者旺, 令生者相, 生令者休, 克令者囚, 令克者死。"""
    if gua_wx == month_wx:
        return '旺'
    if cfg.WUXING_SHENG[month_wx] == gua_wx:
        return '相'
    if cfg.WUXING_SHENG[gua_wx] == month_wx:
        return '休'
    if cfg.WUXING_KE[gua_wx] == month_wx:
        return '囚'
    return '死'


def build_context(dt):
    """构建完整卦象上下文: 卦体、体用、旺衰与参与卦权重。"""
    h = time_hexagram(dt)
    upper, lower, moving = h['upper'], h['lower'], h['moving']
    ch = hexagram_changes(upper, lower, moving)
    ti, yong = (upper, lower) if moving <= 3 else (lower, upper)   # 动爻所在为"用"
    ti_wx, yong_wx = _BA[ti]['wuxing'], _BA[yong]['wuxing']
    month_wx = cfg.MONTH_WUXING[h['month']]

    guas = []
    def add(num):
        rel = wuxing_relation(ti_wx, _BA[num]['wuxing'])
        guas.append((num, rel, cfg.GUA_REL_WEIGHT[rel]))
    add(ti)
    add(yong)
    add(ch['hu'][1]); add(ch['hu'][0])          # 互下 / 互上
    add(ch['bian'][1]); add(ch['bian'][0])      # 变下 / 变上
    add(ch['cuo'][1]); add(ch['cuo'][0])        # 错下 / 错上
    add(ch['zong'][1]); add(ch['zong'][0])      # 综下 / 综上

    ctx = dict(h)
    ctx.update({
        'six': ch['six'], 'bian': ch['bian'], 'hu': ch['hu'],
        'cuo': ch['cuo'], 'zong': ch['zong'],
        'ti': ti, 'yong': yong, 'ti_wx': ti_wx, 'yong_wx': yong_wx,
        'ti_rel': wuxing_relation(ti_wx, yong_wx),
        'month_wx': month_wx, 'guas': guas,
        'ben_name': gua_name(upper, lower)[0],
        'hu_name': gua_name(ch['hu'][0], ch['hu'][1])[0],
        'bian_name': gua_name(ch['bian'][0], ch['bian'][1])[0],
        'ti_wang': wang_shuai(ti_wx, month_wx),
        'yong_wang': wang_shuai(yong_wx, month_wx),
    })
    return ctx


# ============================================================
# 三、卦数取号 / 打分
# ============================================================
@lru_cache(maxsize=None)
def num_family(n, hi):
    """先天数 n 的号族 {n, n+8, n+16, ...} ∩ [1, hi]。"""
    out, v = [], n
    while v <= hi:
        out.append(v)
        v += cfg.NUM_STRIDE
    return tuple(out)


def build_pool(ctx, last_fronts):
    """由参与卦的数族构建候选号池(确定性, 按权重裁剪 / 五行补号)。"""
    weight = {}
    for num, rel, w in ctx['guas']:
        for x in num_family(num, front_max()):
            weight[x] = weight.get(x, 0.0) + w
    for x in num_family(ctx['moving'], front_max()):
        weight[x] = weight.get(x, 0.0) + cfg.W_DONGYAO
    for n in (last_fronts or []):               # 上期号码邻号, 作"外应"轻加权
        for d in (-1, 1):
            v = n + d
            if 1 <= v <= front_max():
                weight[v] = weight.get(v, 0.0) + 0.3
    pool = sorted(weight.keys())
    if len(pool) > cfg.POOL_MAX:
        pool = sorted(sorted(pool, key=lambda x: (-weight[x], x))[:cfg.POOL_MAX])
    if len(pool) < cfg.MIN_POOL:                # 五行补号
        for wx in ('水', '火', '木', '金', '土'):
            if len(pool) >= cfg.MIN_POOL:
                break
            cand = [x for x in cfg.FRONT_ALL if cfg.HETU_WUXING[x % 10] == wx]
            cand.sort(key=lambda x: (x in pool, -weight.get(x, 0.0), x))
            if cand[0] not in pool:
                pool.append(cand[0])
                weight.setdefault(cand[0], 0.0)
        pool = sorted(set(pool))
    return pool, weight


def score_combo(combo, ctx):
    """一注前区的梅花易数评分: 卦数契合 + 动爻 + 五行调和 + 数理形态。"""
    combo = sorted(combo)
    cs = set(combo)
    gua_score = 0.0
    for num, rel, w in ctx['guas']:
        hit = len(cs & set(num_family(num, front_max())))
        if hit:
            gua_score += w * hit
    dong_hit = len(cs & set(num_family(ctx['moving'], front_max())))
    wx_counts = Counter(cfg.HETU_WUXING[n % 10] for n in combo)
    kinds_bonus = cfg.WUXING_KIND_BONUS.get(len(wx_counts), 0.0)
    sheng_ti = sum(cnt for wx, cnt in wx_counts.items()
                   if cfg.WUXING_SHENG[wx] == ctx['ti_wx'])
    odd = sum(1 for x in combo if x % 2)
    yy_bonus = cfg.YINYANG_BONUS.get(abs(odd - (cfg.FRONT_COUNT - odd)), 0.0)
    zones = [0, 0, 0]
    for x in combo:
        zones[0 if x <= cfg.ZONE_EDGE[0] else (1 if x <= cfg.ZONE_EDGE[1] else 2)] += 1
    zone_bonus = cfg.ZONE_BONUS.get(sum(1 for z in zones if z > 0), 0.0)
    span = combo[-1] - combo[0]
    span_bonus = cfg.SPAN_BONUS if cfg.SPAN_LO <= span <= cfg.SPAN_HI else -cfg.SPAN_BONUS
    total = gua_score + cfg.W_DONGYAO * dong_hit + kinds_bonus \
        + cfg.W_SHENG_TI * sheng_ti + yy_bonus + zone_bonus + span_bonus
    detail = {
        '卦数': round(gua_score, 2), '动爻命中': dong_hit,
        '五行': round(kinds_bonus + cfg.W_SHENG_TI * sheng_ti, 2),
        '阴阳': yy_bonus, '分区': zone_bonus, '跨度': span_bonus,
    }
    return round(total, 3), detail


def is_valid(combo, last_fronts):
    """数理形态硬约束: 和值 / 跨度 / 奇偶 / 三区 / 连号 / 重号。"""
    combo = sorted(combo)
    if len(combo) != cfg.FRONT_COUNT:
        return False
    if not (cfg.SUM_LO <= sum(combo) <= cfg.SUM_HI):
        return False
    if not (cfg.SPAN_LO <= combo[-1] - combo[0] <= cfg.SPAN_HI):
        return False
    odd = sum(1 for x in combo if x % 2)
    if not (cfg.ODD_LO <= odd <= cfg.ODD_HI):
        return False
    zones = [0, 0, 0]
    for x in combo:
        zones[0 if x <= cfg.ZONE_EDGE[0] else (1 if x <= cfg.ZONE_EDGE[1] else 2)] += 1
    if not all(cfg.ZONE_MIN <= z <= cfg.ZONE_MAX for z in zones):
        return False
    if sum(1 for i in range(len(combo) - 1) if combo[i + 1] - combo[i] == 1) > cfg.MAX_CONSEC:
        return False
    if last_fronts and len(set(combo) & set(last_fronts)) > cfg.MAX_REPEAT:
        return False
    return True


def generate_candidates(ctx, last_fronts, count=None):
    """候选池内全枚举 -> 硬约束剪枝 -> 易理打分排序。"""
    if count is None:
        count = cfg.PRED_CAND_COUNT
    pool, weight = build_pool(ctx, last_fronts)
    scored, n = [], 0
    for combo in combinations(pool, cfg.FRONT_COUNT):
        n += 1
        if n > cfg.ENUM_LIMIT:
            break
        c = list(combo)
        if not is_valid(c, last_fronts):
            continue
        s, bd = score_combo(c, ctx)
        scored.append((c, s, bd))
    scored.sort(key=lambda x: (-x[1], x[0]))
    return scored, pool


def score_back(b, ctx):
    """后区单号评分: 卦数契合 + 动爻 + 阴阳契合。"""
    s = 0.0
    for num, rel, w in ctx['guas']:
        if b in num_family(num, back_max()):
            s += w
    if b in num_family(ctx['moving'], back_max()):
        s += cfg.W_DONGYAO
    if (b % 2 == 1) == (sum(_BA[ctx['yong']]['yao']) >= 2):
        s += 0.6
    if (b % 2 == 1) == (ctx['six'][ctx['moving'] - 1] == 1):
        s += 0.4
    return round(s, 3)


def score_back_combo(items, ctx):
    """后区组合评分: 各号得分之和 + 组合形态加成。

    大乐透后区为两码(一奇一偶、有间距加分); 双色球蓝球只有一码, 只取单号分。
    """
    items = sorted(items)
    s = sum(score_back(x, ctx) for x in items)
    if len(items) >= 2:
        odd = sum(1 for x in items if x % 2)
        if odd == 1:
            s += 0.6
        if items[1] - items[0] >= 3:
            s += 0.3
    return round(s, 3)


def pick_back_combos(ctx, count=None):
    """后区/蓝球组合候选: 全枚举后按评分排序取前 N。

    大乐透为 C(12,2) 两码组合; 双色球蓝球为 16 个单号取前 N。
    """
    if count is None:
        count = cfg.BACK_TOP
    combos = [tuple(sorted(p)) for p in combinations(cfg.BACK_ALL, cfg.BACK_COUNT)]
    combos.sort(key=lambda p: (-score_back_combo(p, ctx), p))
    return combos[:count]


def select_cover(cands, k=None):
    """贪心覆盖: 在覆盖度与评分间取平衡, 选出 Top-k 注。"""
    if k is None:
        k = cfg.COVER_K
    pool = list(cands)
    chosen, covered = [], set()
    while pool and len(chosen) < k:
        best_i, best_obj = 0, -1e9
        for i, (c, s, bd) in enumerate(pool):
            gain = len(set(c) - covered)
            overlap = len(set(c) & covered)
            obj = 2.2 * gain - 1.0 * overlap + 0.8 * s
            if obj > best_obj:
                best_i, best_obj = i, obj
        c, s, bd = pool.pop(best_i)
        chosen.append((c, s, bd))
        covered |= set(c)
    return chosen


# ============================================================
# 四、开奖数据抓取
# ============================================================
def norm_code(value):
    """期号归一化为 5 位字符串 (兼容 Excel 里被存成数字后丢失前导零的情况)。"""
    s = str(value).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s.zfill(5) if s.isdigit() else s


def _strip_tags(cell_html):
    txt = re.sub(r'<[^>]+>', '', cell_html)
    txt = txt.replace('&nbsp;', '').replace('&#160;', '').replace(',', '')
    return txt.strip()


def parse_history_html(html):
    """解析 500 网开奖历史接口 HTML 表格 -> 标准化开奖记录列表。

    各字段所在列由当前玩法的 cfg.FETCH_SPEC['COLS'] 给出, 两种玩法通用:
        大乐透: 期号 + 前区5 + 后区2 + 奖池/一二等奖/销售额 + 开奖日期
        双色球: 期号 + 红球6 + 蓝球1 + 奖池/一二等奖/销售额 + 开奖日期
    """
    spec = cfg.FETCH_SPEC
    cols = spec['COLS']
    m = re.search(r'<tbody[^>]*>(.*?)</tbody>', html, re.S)
    seg = m.group(1) if m else html
    rows = re.findall(r'<tr[^>]*>(.*?)</tr>', seg, re.S)
    records = []
    code_i, date_i = cols['CODE'], cols['DATE']
    f0, f1 = cols['FRONT']
    b0, b1 = cols['BACK']
    need = max(code_i, date_i, f1 - 1, b1 - 1, cols['SALES'], cols['POOL']) + 1
    for row in rows:
        tds = re.findall(r'<td[^>]*>(.*?)</td>', row, re.S)
        if len(tds) < need:
            continue
        cells = [_strip_tags(x) for x in tds]
        code = cells[code_i]
        if not re.match(r'^\d{5}$', code):
            continue
        front = [x for x in cells[f0:f1] if x.isdigit()]
        backs = [x for x in cells[b0:b1] if x.isdigit()]
        if len(front) != cfg.FRONT_COUNT or len(backs) != cfg.BACK_COUNT:
            continue
        front_nums = sorted(int(x) for x in front)
        back_nums = sorted(int(x) for x in backs)
        if not all(cfg.FRONT_ALL[0] <= x <= front_max() for x in front_nums):
            continue
        if not all(cfg.BACK_ALL[0] <= x <= back_max() for x in back_nums):
            continue
        if len(set(front_nums)) != cfg.FRONT_COUNT or len(set(back_nums)) != cfg.BACK_COUNT:
            continue
        date = cells[date_i]
        if spec.get('CHECK_DRAWDAY') and date:
            try:
                if int(date[:4]) >= spec.get('CHECK_FROM_YEAR', 0):
                    weekdays = spec.get('WEEKDAYS', cfg.DRAW_WEEKDAYS)
                    if datetime.strptime(date, '%Y-%m-%d').weekday() not in weekdays:
                        continue
            except ValueError:
                pass
        records.append({
            'code': code, 'date': date,
            'front': ' '.join('%02d' % x for x in front_nums),
            'back': ' '.join('%02d' % x for x in back_nums),
            'prizegrades': [
                {'type': '1', 'typenum': cells[cols['P1N']], 'typemoney': cells[cols['P1M']]},
                {'type': '2', 'typenum': cells[cols['P2N']], 'typemoney': cells[cols['P2M']]},
            ],
            'sales': cells[cols['SALES']], 'poolmoney': cells[cols['POOL']],
        })
    return records


def fetch_history_data(known_codes=None, incremental=True):
    """抓取当前玩法的开奖数据(500 网历史接口, GBK 编码 HTML); 失败返回空列表。"""
    spec = cfg.FETCH_SPEC
    label = cfg.GAME_LABEL.get(cfg.CURRENT_GAME, '')
    if cfg.OFFLINE_MODE:
        _log("[Crawler] 离线模式已开启：跳过网络抓取，仅使用本地已有数据")
        return []
    session = requests.Session()
    headers = dict(cfg.FETCH_HEADERS)
    headers['Referer'] = spec['REFERER']
    session.headers.update(headers)
    known = set(str(x).strip() for x in (known_codes or []) if x is not None)
    _log("[Crawler] 开始抓取%s开奖数据（本地已有 %d 期）..." % (label, len(known)))
    html, last_error = None, None
    for retry in range(cfg.FETCH_MAX_RETRIES):
        try:
            resp = session.get(spec['URL'], params={"start": spec['START'], "end": spec['END']},
                               timeout=cfg.FETCH_TIMEOUT)
            resp.raise_for_status()
            resp.encoding = 'gbk'
            html = resp.text
            break
        except Exception as e:
            last_error = e
            wait_time = (2 ** retry) * 0.5
            _log("[Crawler] 第%d次请求失败：%s，%.1fs后重试..." % (retry + 1, e, wait_time))
            time.sleep(wait_time)
    if html is None:
        _log("[Crawler Error] 抓取失败（%s），将使用本地已有数据继续" % last_error)
        return []
    records = parse_history_html(html)
    records.sort(key=lambda r: r['code'], reverse=True)
    _log("[Crawler] 抓取完成，共解析有效记录 %d 条（最新 %s 期）"
          % (len(records), records[0]['code'] if records else '-'))
    return records


# ============================================================
# 五、Excel 读写
# ============================================================
def parse_money_to_yuan(value):
    if value is None or value == '':
        return None
    try:
        return float(value)
    except (ValueError, TypeError):
        pass
    s = str(value).replace(',', '').strip()
    try:
        if '亿' in s:
            return float(s.replace('亿', '')) * 1e8
        if '万' in s:
            return float(s.replace('万', '')) * 1e4
    except ValueError:
        return None
    return None


def to_yuan_int(value):
    """金额统一口径: 一律折算成「元」(整数), 避免同一列里亿 / 万混用。

    数据源(500 彩票网)的奖池 / 奖金 / 销售额原本就是「元」为单位的整数,
    仅带千分位逗号; 个别字段若含"亿""万"字样, 也在此统一折算为元。
    """
    yuan = parse_money_to_yuan(value)
    if yuan is None:
        return None
    return int(round(yuan))


def to_int(value):
    if value is None:
        return None
    try:
        return int(value)
    except (ValueError, TypeError):
        return str(value)


def _thin():
    return Border(left=Side(style='thin'), right=Side(style='thin'),
                  top=Side(style='thin'), bottom=Side(style='thin'))


def apply_cell_style(cell, col_idx, is_header=False):
    if is_header:
        cell.font = Font(bold=True, size=11, color='FFFFFF')
        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    else:
        if col_idx in front_cols():          # 前区 / 红球: 红字
            cell.font = Font(size=11, color='FF0000', bold=True)
            cell.number_format = '00'
        elif col_idx in back_cols():         # 后区 / 蓝球: 蓝字
            cell.font = Font(size=11, color='0000FF', bold=True)
            cell.number_format = '00'
        else:
            cell.font = Font(size=11)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = _thin()


def _draw_headers():
    """开奖记录表表头: 期号 + 开奖日期 + 号码列 + 金额列(按当前玩法生成)。"""
    heads = ['期号', '开奖日期']
    heads += ['%s%d' % (cfg.NUM_LABEL_FRONT, i + 1) for i in range(cfg.FRONT_COUNT)]
    if cfg.BACK_COUNT == 1:
        heads.append(cfg.NUM_LABEL_BACK)
    else:
        heads += ['%s%d' % (cfg.NUM_LABEL_BACK, i + 1) for i in range(cfg.BACK_COUNT)]
    heads += list(cfg.MONEY_HEADERS)
    return heads


def setup_new_file(filename):
    wb = Workbook()
    ws = wb.active
    ws.title = cfg.SHEET_DRAW
    ws.append(_draw_headers())
    for col in range(1, cfg.TOTAL_COLS + 1):
        apply_cell_style(ws.cell(row=1, column=col), col, is_header=True)
    widths = {'A': 10, 'B': 16, 'C': 6, 'D': 6, 'E': 6, 'F': 6, 'G': 6,
              'H': 6, 'I': 6, 'J': 12, 'K': 16, 'L': 12, 'M': 16,
              'N': 18, 'O': 18}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = 'A2'
    wb.save(filename)


def write_record(ws, record, row_num):
    front = [num.strip() for num in str(record.get('front', '')).split() if num.strip()]
    back = [num.strip() for num in str(record.get('back', '')).split() if num.strip()]
    p1n = p1m = p2n = p2m = ''
    for p in record.get('prizegrades', []):
        if str(p.get('type')) == '1':
            p1n, p1m = str(p.get('typenum', '')), str(p.get('typemoney', ''))
        elif str(p.get('type')) == '2':
            p2n, p2m = str(p.get('typenum', '')), str(p.get('typemoney', ''))
    p1_yuan = to_yuan_int(p1m)
    p2_yuan = to_yuan_int(p2m)
    sales_yuan = to_yuan_int(record.get('sales', ''))
    pool_yuan = to_yuan_int(record.get('poolmoney', ''))
    row_data = [str(record.get('code', '')), str(record.get('date', ''))]
    row_data += [to_int(front[i]) if i < len(front) else None for i in range(cfg.FRONT_COUNT)]
    row_data += [to_int(back[i]) if i < len(back) else None for i in range(cfg.BACK_COUNT)]
    row_data += [to_int(p1n), p1_yuan, to_int(p2n), p2_yuan, sales_yuan, pool_yuan]
    row_formats = ['General', 'General'] + ['00'] * (cfg.FRONT_COUNT + cfg.BACK_COUNT)
    row_formats += ['0', '#,##0', '0', '#,##0', '#,##0', '#,##0']
    for col_idx, (value, fmt) in enumerate(zip(row_data, row_formats), 1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        cell.number_format = fmt
        apply_cell_style(cell, col_idx, is_header=False)


def _col_number_format(col_idx):
    """开奖记录表各列数字格式: 号码两位、注数整数、金额千分位(单位: 元)。"""
    money = cfg.MONEYCOL_START
    if cfg.NUMCOL_START <= col_idx < money:
        return '00'
    if col_idx in (money, money + 2):
        return '0'
    if col_idx in (money + 1, money + 3, money + 4, money + 5):
        return '#,##0'
    return 'General'


def sort_and_rewrite_excel(ws):
    total = cfg.TOTAL_COLS
    data_rows = [[ws.cell(row=r, column=c).value for c in range(1, total + 1)]
                 for r in range(2, ws.max_row + 1)]

    def _key(x):
        try:
            return int(str(x[0]).strip()) if x[0] is not None else 0
        except (ValueError, TypeError):
            return 0

    data_rows.sort(key=_key, reverse=True)      # 倒序: 最新期在最上, 越往下越早
    for r in range(2, ws.max_row + 1):
        for c in range(1, total + 1):
            ws.cell(row=r, column=c).value = None
    for r_idx, row_data in enumerate(data_rows, start=2):
        for c_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.number_format = _col_number_format(c_idx)
    for col in range(1, total + 1):
        apply_cell_style(ws.cell(row=1, column=col), col, is_header=True)
    for r in range(2, ws.max_row + 1):
        for col in range(1, total + 1):
            apply_cell_style(ws.cell(row=r, column=col), col, is_header=False)


def read_records_ascending(ws):
    rows = []
    fs = cfg.NUMCOL_START - 1                   # 转成 0 基索引
    fb = fs + cfg.FRONT_COUNT
    fe = fb + cfg.BACK_COUNT
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        issue = row[0]
        fronts = [int(r) for r in row[fs:fb] if r is not None]
        backs = [int(b) for b in row[fb:fe] if b is not None]
        date = str(row[1]) if row[1] is not None else ''
        if len(fronts) == cfg.FRONT_COUNT and len(backs) == cfg.BACK_COUNT and issue is not None:
            rows.append({'issue': norm_code(issue), 'date': date, 'fronts': fronts, 'backs': backs})

    def _key(r):
        try:
            return int(r['issue'])
        except (ValueError, TypeError):
            return 0

    rows.sort(key=_key)
    return ([r['fronts'] for r in rows], [r['backs'] for r in rows],
            [r['issue'] for r in rows], [r['date'] for r in rows])


# ============================================================
# 五·B、按期号固定的起卦时刻 (保证同一期可复现)
# ============================================================
def parse_dt_str(value):
    """把单元格/字符串解析成 datetime(分钟精度)。"""
    if isinstance(value, datetime):
        return value.replace(second=0, microsecond=0)
    if value is None:
        return None
    s = str(value).strip()
    for fmt in ('%Y-%m-%d %H:%M', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
        try:
            return datetime.strptime(s, fmt).replace(second=0, microsecond=0)
        except ValueError:
            continue
    return None


def load_time_map(wb):
    """读取工作簿中的 '期号 -> (起卦时刻, 来源)' 映射。"""
    tmap = {}
    if cfg.SHEET_TIME not in wb.sheetnames:
        return tmap
    ws = wb[cfg.SHEET_TIME]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        issue = norm_code(row[0])
        dt = parse_dt_str(row[1]) if len(row) > 1 else None
        src = str(row[2]) if len(row) > 2 and row[2] is not None else ''
        if dt is not None:
            tmap[issue] = (dt, src)
    return tmap


def save_time_map(wb, tmap):
    """把 '期号 -> 起卦时刻' 映射写入独立工作表, 供下次运行复用。"""
    if cfg.SHEET_TIME in wb.sheetnames:
        del wb[cfg.SHEET_TIME]
    ws = wb.create_sheet(cfg.SHEET_TIME)
    ws.append(cfg.TIME_HEADERS)
    center = Alignment(horizontal='center', vertical='center')
    for c in range(1, len(cfg.TIME_HEADERS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True, size=11, color='FFFFFF')
        cell.fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
        cell.alignment = center
        cell.border = _thin()
    for col_letter, width in {'A': 12, 'B': 20, 'C': 22}.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = 'A2'

    def _key(kv):
        try:
            return int(kv[0])
        except (ValueError, TypeError):
            return 0

    for issue, (dt, src) in sorted(tmap.items(), key=_key):
        ws.append([issue, dt.strftime('%Y-%m-%d %H:%M'), src])
        for c in range(1, 4):
            cell = ws.cell(row=ws.max_row, column=c)
            cell.alignment = center
            cell.border = _thin()
            cell.font = Font(size=10)


def resolve_draw_time(issue, tmap, draw_date=None, run_now=None):
    """按期号取"固定"的起卦时刻。

    · 表中已有该期号 -> 直接复用(同一期永远同一卦象);
    · 表中没有:
        - 目标期(未开奖, draw_date 为 None): 首次运行时刻 now();
        - 历史期(已开奖, 见 cfg.HISTORY_TIME_MODE):
              'draw_date' -> 该期开奖日 21:25;  'runtime' -> 首次运行时刻。
    返回 (起卦时刻, 来源说明, 是否本次新建)。
    """
    key = norm_code(issue)
    rec = tmap.get(key)
    if rec is not None:
        return rec[0], rec[1], False
    if draw_date is None:
        dt = (run_now or datetime.now()).replace(second=0, microsecond=0)
        src = '目标期·首次运行时刻'
    elif cfg.HISTORY_TIME_MODE == 'runtime':
        dt = (run_now or datetime.now()).replace(second=0, microsecond=0)
        src = '历史期·首次运行时刻'
    else:
        try:
            base = datetime.strptime(str(draw_date)[:10], '%Y-%m-%d')
            dt = base.replace(hour=cfg.DRAW_HOUR, minute=cfg.DRAW_MINUTE,
                              second=0, microsecond=0)
        except (ValueError, TypeError):
            dt = (run_now or datetime.now()).replace(second=0, microsecond=0)
        src = '历史期·开奖日时刻'
    tmap[key] = (dt, src)
    return dt, src, True


# ============================================================
# 六、推演主流程
# ============================================================
def next_draw_datetime(last_date_str):
    """由最近一期开奖日期推算下一期的开奖时刻(周一/周三/周六 21:25)。

    起卦基准 = 目标期(下一期)开奖日期的固定时刻, 取自 config 的
    DRAW_HOUR / DRAW_MINUTE; 与程序运行时刻完全无关 ——
    同一期号无论在什么时辰 / 哪一天运行, 起卦时刻都相同, 卦象可稳定复现。
    """
    if not last_date_str:
        return None
    try:
        base = datetime.strptime(str(last_date_str)[:10], '%Y-%m-%d')
    except (ValueError, TypeError):
        return None
    d = base + timedelta(days=1)
    for _ in range(8):
        if d.weekday() in cfg.DRAW_WEEKDAYS:
            break
        d += timedelta(days=1)
    return d.replace(hour=cfg.DRAW_HOUR, minute=cfg.DRAW_MINUTE, second=0, microsecond=0)


def _ctx_line(ctx):
    """把卦象上下文压成一行可读文字。"""
    return ("{u}上{l}下 {ben} 动爻{mov} | 互:{hu} 变:{bian} | "
            "体{tw}({twx}) 用{yw}({ywx}) {rel} | 体卦{wang}").format(
        u=_BA[ctx['upper']]['name'], l=_BA[ctx['lower']]['name'],
        ben=ctx['ben_name'], mov=ctx['moving'], hu=ctx['hu_name'], bian=ctx['bian_name'],
        tw=_BA[ctx['ti']]['name'], twx=ctx['ti_wx'],
        yw=_BA[ctx['yong']]['name'], ywx=ctx['yong_wx'],
        rel=cfg.GUA_REL_TEXT[ctx['ti_rel']], wang=ctx['ti_wang'])


def predict_one(dt, prior_fronts):
    """对某一期(给定起卦时刻)做一次完整推演, 返回 (ctx, 预测列表)。"""
    ctx = build_context(dt)
    cands, _pool = generate_candidates(ctx, prior_fronts)
    top = select_cover(cands, cfg.COVER_K)
    backs = pick_back_combos(ctx, cfg.BACK_TOP)
    preds = []
    for j, (c, s, bd) in enumerate(top):
        bp = backs[j] if j < len(backs) else backs[0]
        preds.append({'rank': j + 1, 'fronts': c, 'backs': list(bp),
                      'score': s, 'detail': bd})
    return ctx, preds


def backfill_history(all_fronts, all_backs, all_issues, all_dates, count, tmap,
                     run_now=None):
    rows = []
    start = max(3, len(all_fronts) - count)
    for i in range(start, len(all_fronts)):
        date_str = str(all_dates[i]) if i < len(all_dates) else ''
        dt, src, _new = resolve_draw_time(all_issues[i], tmap, date_str, run_now)
        ctx, preds = predict_one(dt, all_fronts[i - 1])
        rows.append({'issue': all_issues[i], 'ctx': ctx, 'preds': preds,
                     'actual_f': all_fronts[i], 'actual_b': all_backs[i],
                     'dt': dt, 'src': src})
    return rows


# ============================================================
# 七、Excel 输出
# ============================================================
def _front_text(nums, hits=None):
    hit = set(hits) if hits else set()
    return ' '.join(('%02d' % n) + ('*' if n in hit else '') for n in nums)


def _back_text(nums, hits=None):
    hit = set(hits) if hits else set()
    return '+ ' + ' '.join(('%02d' % n) + ('*' if n in hit else '') for n in nums)


def _prize(hit_f, hit_b):
    hit = cfg.PRIZE_LEVELS.get((hit_f, hit_b))
    if not hit:
        return '未中奖'
    name, fixed = hit
    return name if fixed is None else '%s %d元' % (name, fixed)


def write_prediction_sheet(wb, next_issue, dt, ctx, preds, dt_src=''):
    if cfg.SHEET_PRED in wb.sheetnames:
        del wb[cfg.SHEET_PRED]
    ws = wb.create_sheet(cfg.SHEET_PRED)
    center = Alignment(horizontal='center', vertical='center')
    for col, width in {'A': 14, 'B': 8, 'C': 8, 'D': 8, 'E': 8, 'F': 8, 'G': 8,
                       'H': 8, 'I': 10, 'J': 10, 'K': 10, 'L': 28}.items():
        ws.column_dimensions[col].width = width

    ws.merge_cells('A1:L1')
    t = ws['A1']
    t.value = '梅花易数推演  预测第%d期' % next_issue
    t.font = Font(bold=True, size=14, color='FFFFFF')
    t.fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    t.alignment = center
    ws.row_dimensions[1].height = 32

    # 起卦信息
    info = [
        ('起卦时刻', dt.strftime('%Y-%m-%d %H:%M'), '起卦时刻来源', dt_src or '按期号固定'),
        ('开奖时辰', '%s时' % cfg.DIZHI[ctx['hour_zhi'] - 1], '年支序', ctx['year_zhi']),
        ('起卦口径', '农历(干支)' if _HAS_LUNAR else '公历(回退)',
         '历法日期', '%d年%d月%d日' % (ctx['year'], ctx['month'], ctx['day'])),
        ('年月日合', ctx['sum_ymd'], '开奖日期', dt.strftime('%Y-%m-%d')),
        ('上卦', '%s(%s)' % (_BA[ctx['upper']]['name'], _BA[ctx['upper']]['symbol']),
         '下卦', '%s(%s)' % (_BA[ctx['lower']]['name'], _BA[ctx['lower']]['symbol'])),
        ('本卦', ctx['ben_name'], '动爻', '第%d爻' % ctx['moving']),
        ('互卦', ctx['hu_name'], '变卦', ctx['bian_name']),
        ('体卦', '%s(%s)' % (_BA[ctx['ti']]['name'], ctx['ti_wx']),
         '用卦', '%s(%s)' % (_BA[ctx['yong']]['name'], ctx['yong_wx'])),
        ('体用', cfg.GUA_REL_TEXT[ctx['ti_rel']], '卦气', '体卦%s / 用卦%s' % (ctx['ti_wang'], ctx['yong_wang'])),
    ]
    r = 2
    for k1, v1, k2, v2 in info:
        ws.cell(row=r, column=1, value=k1).font = Font(bold=True, size=10)
        ws.cell(row=r, column=2, value=v1).alignment = center
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.cell(row=r, column=5, value=k2).font = Font(bold=True, size=10)
        ws.cell(row=r, column=6, value=v2).alignment = center
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        r += 1

    r += 1
    if not preds:
        ws.cell(row=r, column=1, value='候选不足，无法给出推荐').font = Font(color='C00000')
        return
    lead = preds[0]
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.cell(row=r, column=1, value='【首选推荐】').font = Font(bold=True, size=12, color='FFFFFF')
    ws.cell(row=r, column=1).fill = PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')
    r += 1
    ws.cell(row=r, column=1, value='前区').font = Font(bold=True)
    ws.cell(row=r, column=2, value=_front_text(lead['fronts'])).font = Font(size=12, color='FF0000', bold=True)
    ws.cell(row=r, column=8, value='后区').font = Font(bold=True)
    ws.cell(row=r, column=9, value=_back_text(lead['backs'])).font = Font(size=12, color='0000FF', bold=True)
    r += 2

    # Top5 排行
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.cell(row=r, column=1, value='【Top5 推演排行】').font = Font(bold=True, size=12, color='FFFFFF')
    ws.cell(row=r, column=1).fill = PatternFill(start_color='385723', end_color='385723', fill_type='solid')
    r += 1
    heads = ['排名', '前1', '前2', '前3', '前4', '前5', '和值', '跨度', '奇偶', '评分', '后区']
    for c_idx, h in enumerate(heads, 1):
        cell = ws.cell(row=r, column=c_idx, value=h)
        cell.font = Font(bold=True, size=10, color='FFFFFF')
        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        cell.alignment = center
        cell.border = _thin()
    for i, p in enumerate(preds[:5]):
        r += 1
        f = p['fronts']
        odd = sum(1 for x in f if x % 2)
        row = [i + 1] + list(f) + [sum(f), f[-1] - f[0], '%d:%d' % (odd, cfg.FRONT_COUNT - odd),
                                   p['score'], '+'.join('%02d' % b for b in p['backs'])]
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.alignment = center
            cell.border = _thin()
            if 2 <= c_idx <= 6:
                cell.font = Font(size=10, color='FF0000', bold=True)
            elif c_idx == 11:
                cell.font = Font(size=10, color='0000FF', bold=True)
    _log('  >> 起卦: %s' % _ctx_line(ctx))
    _log('  >> 首选: [%s] %s (评分 %.2f)'
          % (_front_text(lead['fronts']),
             '+'.join('%02d' % b for b in lead['backs']), lead['score']))


def write_history_sheet(wb, hist_rows, next_issue, dt, ctx, preds):
    if cfg.SHEET_HISTORY in wb.sheetnames:
        del wb[cfg.SHEET_HISTORY]
    ws = wb.create_sheet(cfg.SHEET_HISTORY)
    heads = ['预测期号', '起卦时刻', '推荐#', '前区推荐', '后区推荐', '评分', '本卦',
             '互卦', '变卦', '体用·吉凶', '动爻', '实际前区', '实际后区',
             '中前区', '中后区', '中奖情况']
    ws.append(heads)
    widths = {'A': 10, 'B': 18, 'C': 6, 'D': 24, 'E': 9, 'F': 7, 'G': 12, 'H': 12,
              'I': 12, 'J': 14, 'K': 7, 'L': 24, 'M': 9, 'N': 6, 'O': 6, 'P': 12}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    for c in range(1, len(heads) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True, size=10, color='FFFFFF')
        cell.fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = _thin()
    ws.freeze_panes = 'A2'

    blocks = []
    for row in hist_rows:                       # 历史回填(按期号升序 -> 反序展示)
        blocks.append((str(row['issue']), row.get('dt'), row['ctx'], row['preds'],
                       row['actual_f'], row['actual_b']))
    blocks.append((str(next_issue), dt, ctx, preds, None, None))
    blocks.reverse()

    r = 2
    fill_a = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
    fill_b = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    for idx, (issue, c_dt, c_ctx, c_preds, af, ab) in enumerate(blocks):
        fill = fill_a if idx % 2 == 0 else fill_b
        n = max(1, len(c_preds))
        for i in range(n):
            rr = r + i
            if i < len(c_preds):
                p = c_preds[i]
                pf, pb, sc = p['fronts'], p['backs'], p['score']
                if af:
                    hits = sorted(set(pf) & set(af))
                    hit_f = len(hits)
                    hit_b = len(set(pb) & set(ab))
                    prize = _prize(hit_f, hit_b)
                    front_txt = _front_text(pf, hits)
                    back_txt = _back_text(pb, set(pb) & set(ab))
                else:
                    hit_f = hit_b = None
                    prize = '待开奖'
                    front_txt = _front_text(pf)
                    back_txt = _back_text(pb)
            else:
                sc, front_txt, back_txt = '', '', ''
                hit_f = hit_b = None
                prize = ''
            f_txt = _front_text(af) if af else ''
            b_txt = _back_text(ab) if ab else ''
            vals = [issue if i == 0 else '',
                    c_dt.strftime('%Y-%m-%d %H:%M') if (i == 0 and c_dt) else '',
                    '#%d' % (i + 1), front_txt, back_txt, sc,
                    c_ctx['ben_name'] if i == 0 else '',
                    c_ctx['hu_name'] if i == 0 else '',
                    c_ctx['bian_name'] if i == 0 else '',
                    cfg.GUA_REL_TEXT[c_ctx['ti_rel']] if i == 0 else '',
                    '第%d爻' % c_ctx['moving'] if i == 0 else '',
                    f_txt if i == 0 else '', b_txt if i == 0 else '',
                    hit_f if hit_f is not None else '',
                    hit_b if hit_b is not None else '',
                    prize]
            for c_idx, val in enumerate(vals, 1):
                cell = ws.cell(row=rr, column=c_idx, value=val)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = _thin()
                cell.fill = fill
                if c_idx in (4, 12):
                    cell.font = Font(size=10, color='FF0000')
                elif c_idx in (5, 13):
                    cell.font = Font(size=10, color='0000FF')
                elif c_idx == 14 and isinstance(hit_f, int) and hit_f >= 3:
                    cell.font = Font(size=10, color='FF0000', bold=True)
                elif c_idx == 15 and isinstance(hit_b, int) and hit_b >= 1:
                    cell.font = Font(size=10, color='00B050', bold=True)
                elif c_idx == 16 and isinstance(prize, str) and '等奖' in prize:
                    cell.font = Font(size=10, color='C00000', bold=True)
                else:
                    cell.font = Font(size=10)
        if n > 1:
            for col in (1, 2, 7, 8, 9, 10, 11, 12, 13):
                ws.merge_cells(start_row=r, start_column=col, end_row=r + n - 1, end_column=col)
                ws.cell(row=r, column=col).alignment = Alignment(horizontal='center', vertical='center')
        r += n


# ============================================================
# 八、完整流程(供界面调用)
# ============================================================
def run_full_pipeline(game=None, progress=None):
    """执行一次完整推演, 返回结构化结果供界面渲染。

    game: 'dlt'(大乐透) / 'ssq'(双色球); 传 None 表示沿用当前已激活的玩法。

    返回 dict:
        ok      是否成功
        msg     失败原因(ok=False 时)
        game    玩法标识
        label   玩法名称
        issue   目标期号
        dt      起卦时刻(datetime)
        dt_src  起卦时刻来源
        ctx     卦象上下文
        preds   推荐号列表
        hist    历史回填列表
        periods 本地总期数
        span    本地数据期号范围
        excel   结果文件路径
    """
    if game:
        cfg.use_game(game)

    def p(msg):
        _log(msg)
        if progress is not None:
            try:
                progress(msg)
            except Exception:
                pass

    filename = cfg.EXCEL_FILE
    folder = os.path.dirname(os.path.abspath(filename))
    if folder and not os.path.isdir(folder):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception:
            pass

    if os.path.exists(filename):
        wb = load_workbook(filename)
        ws = wb[cfg.SHEET_DRAW]
        existing = set()
        for row in range(2, ws.max_row + 1):
            v = ws.cell(row=row, column=1).value
            if v is not None:
                existing.add(norm_code(v))
        records = fetch_history_data(known_codes=existing, incremental=True)
        if records:
            new_records = [x for x in records
                           if norm_code(x.get('code', '')) not in existing]
            if new_records:
                p('[Main] 本地新增 %d 期开奖' % len(new_records))
                start_row = ws.max_row + 1
                for i, rec in enumerate(new_records):
                    write_record(ws, rec, start_row + i)
            else:
                p('[Main] 本地数据已是最新，未发现新开奖')
        sort_and_rewrite_excel(ws)
    else:
        p('[Main] 首次运行，正在建立数据文件...')
        setup_new_file(filename)
        wb = load_workbook(filename)
        ws = wb[cfg.SHEET_DRAW]
        records = fetch_history_data(incremental=False)
        for i, rec in enumerate(records):
            write_record(ws, rec, 2 + i)
        sort_and_rewrite_excel(ws)

    all_fronts, all_backs, all_issues, all_dates = read_records_ascending(ws)
    p('[Main] 本地共 %d 期数据（%s ~ %s）'
      % (len(all_fronts), all_issues[0] if all_issues else '-',
         all_issues[-1] if all_issues else '-'))
    if len(all_fronts) < 4:
        wb.save(filename)
        return {'ok': False, 'msg': '数据不足(至少需 4 期)，请检查手机网络后重试'}

    next_issue = int(all_issues[-1]) + 1 if str(all_issues[-1]).isdigit() else 0

    run_now = datetime.now().replace(second=0, microsecond=0)
    tmap = load_time_map(wb)
    dt, dt_src, _dt_new = resolve_draw_time(next_issue, tmap, None, run_now)
    p('[Main] 目标期第 %d 期 起卦时刻: %s [%s]'
      % (next_issue, dt.strftime('%Y-%m-%d %H:%M'), dt_src))

    ctx, preds = predict_one(dt, all_fronts[-1])
    p('[Main] 卦象: %s' % _ctx_line(ctx))

    hist_rows = backfill_history(all_fronts, all_backs, all_issues, all_dates,
                                 cfg.BACKFILL_COUNT, tmap, run_now)
    p('[Main] 历史回填 %d 期完成' % len(hist_rows))

    write_prediction_sheet(wb, next_issue, dt, ctx, preds, dt_src)
    write_history_sheet(wb, hist_rows, next_issue, dt, ctx, preds)
    save_time_map(wb, tmap)
    wb.active = wb[cfg.SHEET_DRAW]
    wb.save(filename)
    p('[Main] 结果已写入 %s' % os.path.basename(filename))

    return {
        'ok': True,
        'game': cfg.CURRENT_GAME,
        'label': cfg.GAME_LABEL.get(cfg.CURRENT_GAME, ''),
        'issue': next_issue,
        'dt': dt,
        'dt_src': dt_src,
        'ctx': ctx,
        'preds': preds,
        'hist': hist_rows,
        'periods': len(all_fronts),
        'span': '%s ~ %s' % (all_issues[0] if all_issues else '-',
                             all_issues[-1] if all_issues else '-'),
        'excel': filename,
    }


if __name__ == '__main__':
    import sys
    _g = sys.argv[1] if len(sys.argv) > 1 else 'dlt'
    _r = run_full_pipeline(_g)
    print('OK' if _r.get('ok') else _r.get('msg'))
