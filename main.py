# -*- coding: utf-8 -*-
"""大乐透 / 双色球 · 梅花易数推演 —— 安卓 App 入口(Kivy)

页面: 推演结果 / 历史回填 / 使用说明
顶部可切换玩法(大乐透 / 双色球), 两种玩法各自维护一份开奖数据与结果文件。
点「开始推演」后在后台线程完成: 抓最新开奖 -> 时间起卦 -> 生成推荐号码 -> 写 Excel。
⚠️ 开奖为独立随机事件, 本程序仅供代码学习与传统文化演练, 不能提高中奖概率。
"""
import os
import re
import shutil
import threading
import traceback

from kivy.app import App
from kivy.clock import Clock
from kivy.core.text import LabelBase
from kivy.metrics import dp, sp
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.scrollview import ScrollView
from kivy.utils import platform

try:
    from kivy.core.clipboard import Clipboard
except Exception:
    Clipboard = None

import config as cfg
import lottery_core as core

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ============================================================
# 中文字体: 打包时随 fonts/ 一起进包, 找不到则退回系统字体
# ============================================================
FONT_CANDIDATES = [
    os.path.join(BASE_DIR, 'fonts', 'wqy-microhei.ttc'),
    os.path.join(BASE_DIR, 'fonts', 'NotoSansCJK-Regular.ttc'),
    '/system/fonts/NotoSansCJK-Regular.ttc',
    '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
]
CN_FONT = 'Roboto'
for _fp in FONT_CANDIDATES:
    if os.path.exists(_fp):
        try:
            LabelBase.register(name='CN', fn_regular=_fp)
            CN_FONT = 'CN'
            break
        except Exception:
            pass


def Lbl(text='', halign='left', **kw):
    """统一中文字体、自动宽高的标签。"""
    kw.setdefault('font_name', CN_FONT)
    kw.setdefault('font_size', sp(13))
    lb = Label(text=text, halign=halign, valign='middle', size_hint_y=None, **kw)
    lb.bind(width=lambda *_: setattr(lb, 'text_size', (lb.width, None)))
    lb.bind(texture_size=lambda *_: setattr(lb, 'height', max(lb.texture_size[1], dp(22))))
    return lb


def Btn(text='', **kw):
    kw.setdefault('font_name', CN_FONT)
    kw.setdefault('font_size', sp(14))
    return Button(text=text, **kw)


def make_page():
    box = BoxLayout(orientation='vertical', size_hint_y=None,
                    spacing=dp(3), padding=(dp(6), dp(6)))
    box.bind(minimum_height=box.setter('height'))
    return box


def wrap_scroll(inner):
    sv = ScrollView(do_scroll_x=False, bar_width=dp(3))
    sv.add_widget(inner)
    return sv


# 玩法切换按钮配色(选中 / 未选中)
GAME_BTN_SEL = {'background_color': (0.20, 0.45, 0.85, 1), 'color': (1, 1, 1, 1)}
GAME_BTN_UNSEL = {'background_color': (0.86, 0.89, 0.96, 1), 'color': (0.15, 0.22, 0.42, 1)}


class LotteryApp(App):
    # ---------------- 构建界面 ----------------
    def build(self):
        self.game = 'dlt'
        self.running = False
        self.res = None
        self.cur = 0
        cfg.use_game(self.game, self._data_dir())
        self.title = '%s梅花易数推演' % cfg.GAME_LABEL[self.game]

        core.set_logger(self._on_core_log)

        if platform == 'android':
            try:
                from android.permissions import request_permissions, Permission
                request_permissions([Permission.WRITE_EXTERNAL_STORAGE,
                                     Permission.READ_EXTERNAL_STORAGE])
            except Exception:
                pass

        root = BoxLayout(orientation='vertical', padding=dp(8), spacing=dp(6))
        self.title_lbl = Lbl('%s · 梅花易数推演' % cfg.GAME_LABEL[self.game],
                             halign='center', font_size=sp(19), color=(0.12, 0.25, 0.55, 1))
        root.add_widget(self.title_lbl)
        root.add_widget(Lbl('开奖为独立随机事件，术数推演不能提高中奖概率，仅供娱乐',
                            halign='center', font_size=sp(11), color=(0.75, 0.25, 0.25, 1)))

        # 玩法切换: 大乐透 / 双色球
        game_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        self.game_btns = {}
        for key in cfg.GAME_KEYS:
            b = Btn('%s' % cfg.GAME_LABEL[key], font_size=sp(15),
                    background_normal='', background_down='')
            b.bind(on_release=lambda w, k=key: self.switch_game(k))
            self.game_btns[key] = b
            game_row.add_widget(b)
        root.add_widget(game_row)

        bar = BoxLayout(size_hint_y=None, height=dp(46), spacing=dp(6))
        self.btn_run = Btn('开始推演')
        self.btn_run.bind(on_release=self.on_run)
        self.btn_exp = Btn('导出 Excel')
        self.btn_exp.bind(on_release=self.on_export)
        self.btn_cp = Btn('复制号码')
        self.btn_cp.bind(on_release=self.on_copy)
        for b in (self.btn_run, self.btn_exp, self.btn_cp):
            bar.add_widget(b)
        root.add_widget(bar)

        tabs = BoxLayout(size_hint_y=None, height=dp(38), spacing=dp(4))
        for i, name in enumerate(('推演结果', '历史回填', '使用说明')):
            b = Btn(name, font_size=sp(13))
            b.bind(on_release=lambda w, idx=i: self.switch(idx))
            tabs.add_widget(b)
        root.add_widget(tabs)

        self.status = Lbl('当前玩法：%s。点「开始推演」获取最新开奖并起卦。'
                          % cfg.GAME_LABEL[self.game], font_size=sp(11),
                          color=(0.2, 0.35, 0.6, 1))
        root.add_widget(self.status)

        self.inner = [make_page(), make_page(), make_page()]
        self.pages = [wrap_scroll(p) for p in self.inner]
        self.holder = BoxLayout(orientation='vertical')
        root.add_widget(self.holder)

        self._reset_pages()
        self._mark_game_buttons()
        self.switch(0)
        return root

    def _data_dir(self):
        try:
            return self.user_data_dir
        except Exception:
            return ''

    # ---------------- 玩法切换 ----------------
    def switch_game(self, name):
        if name == self.game or name not in cfg.GAME_KEYS:
            return
        if self.running:
            self.set_status('正在推演中，请等本次完成后切换玩法。')
            return
        self.game = name
        cfg.use_game(name, self._data_dir())
        self.title = '%s梅花易数推演' % cfg.GAME_LABEL[name]
        try:
            self.title_lbl.text = '%s · 梅花易数推演' % cfg.GAME_LABEL[name]
        except Exception:
            pass
        self.res = None
        self._mark_game_buttons()
        self._reset_pages()
        self.set_status('已切换到%s。点「开始推演」获取最新开奖并起卦。'
                        % cfg.GAME_LABEL[name])
        self.switch(0)

    def _mark_game_buttons(self):
        for key, b in self.game_btns.items():
            style = GAME_BTN_SEL if key == self.game else GAME_BTN_UNSEL
            for attr, val in style.items():
                try:
                    setattr(b, attr, val)
                except Exception:
                    pass

    def _reset_pages(self):
        label = cfg.GAME_LABEL[self.game]
        self.inner[0].clear_widgets()
        self.inner[1].clear_widgets()
        self.inner[2].clear_widgets()
        self.inner[0].add_widget(Lbl('已选择%s。点上方「开始推演」开始。\n'
                                     '首次运行会下载全部历史开奖数据，请保证手机联网。'
                                     % label))
        self.inner[1].add_widget(Lbl('推演完成后，这里显示最近 30 期的历史回填比对。'))
        self._fill_help()

    # ---------------- 页面切换 ----------------
    def switch(self, idx):
        self.cur = idx
        self.holder.clear_widgets()
        self.holder.add_widget(self.pages[idx])

    # ---------------- 线程安全更新 ----------------
    def ui(self, fn, *a, **kw):
        Clock.schedule_once(lambda dt: fn(*a, **kw), 0)

    def _on_core_log(self, msg):
        """核心层日志转成状态栏文字: 去掉 [Main]/[Crawler] 等内部标签。"""
        try:
            msg = re.sub(r'^\[[^\]]*\]\s*', '', str(msg))
        except Exception:
            pass
        self.ui(self.set_status, msg)

    def set_status(self, text):
        try:
            self.status.text = text
        except Exception:
            pass

    # ---------------- 开始推演 ----------------
    def on_run(self, *_):
        if self.running:
            return
        self.running = True
        self.btn_run.disabled = True
        self.set_status('正在抓取最新开奖数据并推演，请稍候…（首次运行需下载历史数据）')
        threading.Thread(target=self._work, daemon=True).start()

    def _work(self):
        try:
            res = core.run_full_pipeline(game=self.game,
                                         progress=lambda m: self.ui(self.set_status, m))
        except Exception:
            self.ui(self._fail, traceback.format_exc())
            return
        self.ui(self._done, res)

    def _done(self, res):
        self.running = False
        self.btn_run.disabled = False
        if not res or not res.get('ok'):
            self.set_status('推演未完成：%s' % ((res or {}).get('msg', '未知错误')))
            return
        self.res = res
        self.render_pred(res)
        self.render_hist(res)
        self.set_status('完成：%s本地共 %s 期数据（%s），结果已写入 Excel。'
                        % (res.get('label', ''), res['periods'], res['span']))
        self.switch(0)

    def _fail(self, tb):
        self.running = False
        self.btn_run.disabled = False
        self.set_status('出错：%s' % tb.strip().splitlines()[-1])
        self.inner[0].clear_widgets()
        self.inner[0].add_widget(Lbl('运行出错，请检查手机网络后重试。详情：\n%s' % tb,
                                     font_size=sp(10)))
        self.switch(0)

    # ---------------- 渲染: 推演结果 ----------------
    def render_pred(self, res):
        box = self.inner[0]
        box.clear_widgets()
        ctx = res['ctx']
        dt = res['dt']
        ba = cfg.BAGUA
        cal = '农历(干支)' if getattr(core, '_HAS_LUNAR', False) else '公历(回退)'
        fl, bl = cfg.NUM_LABEL_FRONT, cfg.NUM_LABEL_BACK

        box.add_widget(Lbl('【起卦信息】', font_size=sp(15), color=(0.12, 0.25, 0.55, 1)))
        box.add_widget(Lbl('玩法：%s　目标期号：第 %s 期' % (res.get('label', ''), res['issue'])))
        box.add_widget(Lbl('起卦时刻：%s（%s）' % (dt.strftime('%Y-%m-%d %H:%M'), res['dt_src'])))
        box.add_widget(Lbl('起卦日期：%s　起卦时辰：%s时'
                           % (dt.strftime('%Y-%m-%d'), cfg.DIZHI[ctx['hour_zhi'] - 1])))
        box.add_widget(Lbl('起卦历法：%s　%d年%d月%d日'
                           % (cal, ctx['year'], ctx['month'], ctx['day'])))
        box.add_widget(Lbl('上卦：%s　下卦：%s'
                           % (ba[ctx['upper']]['name'], ba[ctx['lower']]['name'])))
        box.add_widget(Lbl('本卦：%s　动爻：第%d爻' % (ctx['ben_name'], ctx['moving'])))
        box.add_widget(Lbl('互卦：%s　变卦：%s' % (ctx['hu_name'], ctx['bian_name'])))
        box.add_widget(Lbl('体卦：%s(%s)　用卦：%s(%s)'
                           % (ba[ctx['ti']]['name'], ctx['ti_wx'],
                              ba[ctx['yong']]['name'], ctx['yong_wx'])))
        box.add_widget(Lbl('体用：%s　卦气：体卦%s / 用卦%s'
                           % (cfg.GUA_REL_TEXT[ctx['ti_rel']], ctx['ti_wang'], ctx['yong_wang'])))

        preds = res.get('preds') or []
        box.add_widget(Lbl('　'))
        box.add_widget(Lbl('【首选推荐】', font_size=sp(15), color=(0.8, 0.1, 0.1, 1)))
        if preds:
            lead = preds[0]
            box.add_widget(Lbl('%s　%s' % (fl, ' '.join('%02d' % n for n in lead['fronts'])),
                               font_size=sp(21), color=(0.85, 0.1, 0.1, 1)))
            box.add_widget(Lbl('%s　%s' % (bl, ' '.join('%02d' % n for n in lead['backs'])),
                               font_size=sp(21), color=(0.1, 0.25, 0.8, 1)))
            box.add_widget(Lbl('综合评分：%.2f' % lead['score']))
        else:
            box.add_widget(Lbl('候选不足，未能给出推荐。'))

        box.add_widget(Lbl('　'))
        box.add_widget(Lbl('【Top5 推演排行】', font_size=sp(15), color=(0.15, 0.4, 0.2, 1)))
        cols = [('排名', 32), (fl, 116), ('和值', 34), ('跨度', 34),
                ('奇偶', 42), ('评分', 44), (bl, 52)]
        g = GridLayout(cols=len(cols), size_hint_y=None, spacing=dp(1))
        g.bind(minimum_height=g.setter('height'))
        for h, w in cols:
            g.add_widget(self._cell(h, w, sp(10)))
        for i, p in enumerate(preds[:5]):
            f = p['fronts']
            odd = sum(1 for x in f if x % 2)
            vals = [str(i + 1), ' '.join('%02d' % n for n in f), str(sum(f)),
                    str(f[-1] - f[0]), '%d:%d' % (odd, len(f) - odd),
                    '%.1f' % p['score'], '+'.join('%02d' % b for b in p['backs'])]
            for (_, w), v in zip(cols, vals):
                g.add_widget(self._cell(v, w, sp(10)))
        box.add_widget(g)

    def _cell(self, text, width, fs):
        return Lbl(text, halign='center', size_hint_x=None, width=dp(width), font_size=fs)

    # ---------------- 渲染: 历史回填 ----------------
    def render_hist(self, res):
        box = self.inner[1]
        box.clear_widgets()
        hist = res.get('hist') or []
        box.add_widget(Lbl('【最近 %d 期历史回填】每期取覆盖法首选 1 注与开奖结果比对' % len(hist),
                           font_size=sp(13), color=(0.12, 0.25, 0.55, 1)))
        if not hist:
            box.add_widget(Lbl('无历史回填数据。'))
            return
        for row in reversed(hist):
            preds = row.get('preds') or []
            lead = preds[0] if preds else None
            pf = lead['fronts'] if lead else []
            pb = lead['backs'] if lead else []
            af = row.get('actual_f') or []
            ab = row.get('actual_b') or []
            hit_f = len(set(pf) & set(af))
            hit_b = len(set(pb) & set(ab))
            try:
                prize = core._prize(hit_f, hit_b)
            except Exception:
                prize = ''
            txt = '第%s期  荐%s+%s  实%s+%s  中%s+%s %s' % (
                row['issue'],
                ' '.join('%02d' % n for n in pf), '+'.join('%02d' % n for n in pb),
                ' '.join('%02d' % n for n in af), '+'.join('%02d' % n for n in ab),
                hit_f, hit_b, prize)
            box.add_widget(Lbl(txt, font_size=sp(10)))

    # ---------------- 使用说明 ----------------
    def _fill_help(self):
        box = self.inner[2]
        game = self.game
        fl, bl = cfg.NUM_LABEL_FRONT, cfg.NUM_LABEL_BACK
        if game == 'ssq':
            rule_a = '按先天八卦数配号族、河图五行配号性，转成红球 1~33 选 6、蓝球 1~16 选 1 的候选。'
            draw_rule = '双色球每周二、四、日 21:15 开奖；奖级按常规规则（一/二等奖浮动，三~六等奖固定）。'
            risk = '双色球开奖是独立均匀随机事件，任何推演都无法提高中奖概率。'
        else:
            rule_a = '按先天八卦数配号族、河图五行配号性，转成前区 1~35 选 5、后区 1~12 选 2 的候选。'
            draw_rule = '大乐透每周一、三、六 21:25 开奖；奖级按 2026 年 2 月起施行的新规（共 7 个奖级）。'
            risk = '大乐透开奖是独立均匀随机事件，任何推演都无法提高中奖概率。'
        lines = [
            '【怎么用】',
            '1. 顶部「大乐透 / 双色球」按钮切换玩法，两种玩法各自独立统计与保存结果。',
            '2. 手机联网，点「开始推演」，程序自动抓取最新开奖数据并完成时间起卦。',
            '3. 「推演结果」看目标期卦象与推荐号码；「历史回填」看最近 30 期的实际比对。',
            '4. 「导出 Excel」把完整结果复制到手机 Download 目录；',
            '   「复制号码」把首选号码复制到剪贴板，方便粘贴到任何地方。',
            '',
            '【起卦口径】',
            '以目标期开奖日期的农历年月日与开奖时辰起卦：',
            '上卦 =(年支序 + 农历月 + 农历日) mod 8，下卦再加时支序后 mod 8，动爻取 mod 6；',
            '由此推本卦、互卦、变卦、错卦、综卦，分体用、论五行生克与旺衰，',
            rule_a,
            '',
            '【当前玩法】',
            '%s：%s' % (cfg.GAME_LABEL[game], draw_rule),
            '号码口径：%s为 %d 个号，%s为 %d 个号。' % (
                fl, cfg.FRONT_COUNT, bl, cfg.BACK_COUNT),
            '',
            '【数据与文件】',
            '开奖数据来自 500 彩票网历史接口，每次推演自动增量更新。',
            '结果文件保存在应用私有目录，点「导出 Excel」会复制到手机 Download 目录。',
            '',
            '【重要提示】',
            risk,
            '本程序仅用于代码学习与传统文化演练，请理性购彩、量力而行。',
        ]
        for t in lines:
            box.add_widget(Lbl(t, font_size=sp(12)))

    # ---------------- 导出 / 复制 ----------------
    def on_export(self, *_):
        src = cfg.EXCEL_FILE
        if not os.path.exists(src):
            self.set_status('还没有结果文件，请先点「开始推演」。')
            return
        name = os.path.basename(src)
        if platform == 'android':
            for d in ('/storage/emulated/0/Download', '/sdcard/Download',
                      '/storage/emulated/0/Documents', '/storage/emulated/0'):
                try:
                    if os.path.isdir(d):
                        shutil.copyfile(src, os.path.join(d, name))
                        self.set_status('已导出到：%s/%s' % (d, name))
                        return
                except Exception:
                    continue
            self.set_status('已保存在应用目录（无写入公共目录权限）：%s' % src)
        else:
            self.set_status('文件位置：%s' % src)

    def on_copy(self, *_):
        if Clipboard is None:
            self.set_status('当前环境不支持剪贴板。')
            return
        res = self.res
        if not res or not (res.get('preds') or []):
            self.set_status('还没有推演结果。')
            return
        lead = res['preds'][0]
        fl, bl = cfg.NUM_LABEL_FRONT, cfg.NUM_LABEL_BACK
        txt = ('%s第%s期 梅花易数推演\n%s：%s\n%s：%s\n'
               '（术数推演不能提高中奖概率，仅供娱乐）' % (
                   cfg.GAME_LABEL.get(self.game, ''),
                   res['issue'],
                   fl, ' '.join('%02d' % n for n in lead['fronts']),
                   bl, ' '.join('%02d' % n for n in lead['backs'])))
        try:
            Clipboard.copy(txt)
            self.set_status('首选号码已复制到剪贴板。')
        except Exception as e:
            self.set_status('复制失败：%s' % e)


if __name__ == '__main__':
    if platform != 'android':
        try:
            from kivy.core.window import Window
            Window.size = (420, 860)
        except Exception:
            pass
    LotteryApp().run()
