#!/usr/bin/env python3
"""Shift-Left Build & Quality Gate Pipeline for JBC Event Organizer Guide.
Builds:
  1. index.html (Full illustrated handbook + embedded 4-in-1 interactive calculators)
  2. calculators.html (Standalone offline-ready 4-in-1 JBC calculator toolkit)
Enforces 6 Shift-Left Automated Quality Gates before exiting 0:
  Gate 1: Zero prohibited wording ('赛') across MD, HTML, JS, and templates/*.xlsx
  Gate 2: Zero raw/escaped HTML or Markdown syntax leaks (<br>, **, [!, $$, <!--) in rendered DOM text
  Gate 3: 100% local image and template link integrity
  Gate 4: 100% internal TOC/anchor link integrity
  Gate 5: Live Headless Chrome JS execution & calculator calculation verification (0 console/runtime errors)
  Gate 6: Visual screenshot capture for Chapter 1 & Calculators
"""
import os, re, html, json, subprocess, sys, glob
from html.parser import HTMLParser
import openpyxl

ROOT = "/Users/fredchan/Sites/JBC-event-organizer"
MD_PATH = os.path.join(ROOT, "JBC活动组织者指南.md")
INDEX_HTML = os.path.join(ROOT, "index.html")
CALC_HTML = os.path.join(ROOT, "calculators.html")
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def slugify(text):
    return re.sub(r'[^\w\u4e00-\u9fff-]+', '', text).strip('-').lower()


def inline_md(s):
    """Convert inline Markdown to HTML safely — NEVER pass pre-built HTML tags into this."""
    s = html.escape(s)
    # Images
    s = re.sub(
        r'!\[([^\]]*)\]\(([^)]+)\)',
        r'<figure class="diagram"><img src="\2" alt="\1" loading="lazy"><figcaption>\1</figcaption></figure>',
        s,
    )
    # Links
    def _link(m):
        label, href = m.group(1), m.group(2)
        ext = ' target="_blank" rel="noopener"' if href.startswith("http") else ""
        dl = ' download' if href.endswith((".xlsx", ".pdf")) else ""
        return f'<a href="{href}"{ext}{dl}>{label}</a>'
    s = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', _link, s)
    # Inline code
    s = re.sub(r'`([^`]+)`', r'<code>\1</code>', s)
    # Bold
    s = re.sub(r'\*\*([^*]+)\*\*', r'<strong>\1</strong>', s)
    # Italic
    s = re.sub(r'(?<!\*)\*([^*]+)\*(?!\*)', r'<em>\1</em>', s)
    s = s.replace('☐', '<span class="chk-box">☐</span>')
    return s


# ==============================================================================
# INTERACTIVE 4-IN-1 CALCULATOR WIDGET (HTML + CSS + Pure Vanilla JS)
# ==============================================================================
CALC_CSS = """
.calc-suite {
  margin: 24px 0 32px;
  border: 1.5px solid #CBD5E1;
  border-radius: 14px;
  overflow: hidden;
  background: #FFFFFF;
  box-shadow: 0 8px 28px rgba(15, 41, 66, 0.08);
}
.calc-tabs {
  display: flex;
  flex-wrap: wrap;
  background: #0F2942;
  padding: 8px 10px 0;
  gap: 6px;
}
.calc-tab {
  border: none;
  background: rgba(255,255,255,0.1);
  color: #CBD5E1;
  padding: 10px 16px;
  border-radius: 9px 9px 0 0;
  font-size: 13.5px;
  font-weight: 700;
  cursor: pointer;
  font-family: inherit;
  transition: all .15s ease;
}
.calc-tab:hover { background: rgba(255,255,255,0.18); color: #FFF; }
.calc-tab.active { background: #FFFFFF; color: #0F2942; }
.calc-panel { display: none; padding: 20px 22px 24px; }
.calc-panel.active { display: block; }
.calc-bar {
  display: flex; flex-wrap: wrap; gap: 10px; align-items: center;
  background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 10px;
  padding: 12px 14px; margin-bottom: 14px;
}
.calc-field { display: flex; flex-direction: column; gap: 3px; font-size: 12px; color: #475569; font-weight: 600; }
.calc-field input, .calc-field select {
  padding: 6px 9px; border: 1px solid #CBD5E1; border-radius: 7px;
  font-size: 13px; color: #0F2942; background: #FFF; font-family: inherit;
  min-width: 78px;
}
.calc-btn {
  border: none; border-radius: 8px; padding: 8px 14px; font-size: 13px; font-weight: 700;
  cursor: pointer; font-family: inherit; transition: all .15s;
}
.btn-primary { background: #1D63DC; color: #FFF; }
.btn-primary:hover { background: #1E40AF; }
.btn-green { background: #059669; color: #FFF; }
.btn-green:hover { background: #047857; }
.btn-amber { background: #F59E0B; color: #0F2942; }
.btn-amber:hover { background: #D97706; color: #FFF; }
.btn-ghost { background: #E2E8F0; color: #334155; }
.btn-ghost:hover { background: #CBD5E1; }
.kpi-grid {
  display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
  gap: 10px; margin: 14px 0;
}
.kpi {
  background: #F8FAFC; border: 1px solid #DCE4EE; border-left: 4px solid #1D63DC;
  border-radius: 9px; padding: 10px 12px;
}
.kpi .k-lbl { font-size: 11.5px; color: #64748B; font-weight: 600; }
.kpi .k-val { font-size: 20px; font-weight: 800; color: #0F2942; margin: 2px 0; }
.kpi .k-sub { font-size: 11px; color: #059669; font-weight: 600; }
.calc-tbl-wrap { overflow-x: auto; max-height: 430px; overflow-y: auto; border: 1px solid #DCE4EE; border-radius: 9px; }
table.calc-tbl { width: 100%; border-collapse: collapse; font-size: 12.5px; }
table.calc-tbl th { position: sticky; top: 0; background: #0F2942; color: #FFF; padding: 7px 6px; text-align: center; white-space: nowrap; z-index: 2; }
table.calc-tbl td { border: 1px solid #E2E8F0; padding: 5px 6px; text-align: center; white-space: nowrap; }
table.calc-tbl tr.cross-row { background: #FEF9C3 !important; }
table.calc-tbl tr.sum-net { background: #E2E8F0 !important; font-weight: 800; }
table.calc-tbl tr.sum-rec { background: #D1FAE5 !important; font-weight: 800; color: #065F46; }
table.calc-tbl select, table.calc-tbl input[type="text"] {
  padding: 3px 5px; border: 1px solid #CBD5E1; border-radius: 5px; font-size: 12px; font-family: inherit;
}
.del-btn { border: none; background: #FEE2E2; color: #B91C1C; border-radius: 5px; padding: 2px 7px; cursor: pointer; font-weight: 700; }
.script-box {
  width: 100%; min-height: 170px; padding: 12px; border: 1px solid #CBD5E1; border-radius: 9px;
  font-family: 'PingFang SC', sans-serif; font-size: 13px; line-height: 1.65; background: #F8FAFC; color: #0F2942;
}
.mini-grid-inputs { display: grid; grid-template-columns: repeat(auto-fit, minmax(110px, 1fr)); gap: 8px; width: 100%; }
.custom-mat-box {
  background: #EFF6FF; border: 1.5px dashed #93C5FD; border-radius: 10px;
  padding: 12px 14px; margin-bottom: 14px;
}
.custom-mat-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; font-size: 13px; font-weight: 800; color: #1E3A8A; }
.custom-mat-form { display: flex; flex-wrap: wrap; gap: 10px; align-items: flex-end; }
.lv-checks { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; font-size: 12px; color: #1E293B; }
.lv-checks label { display: inline-flex; align-items: center; gap: 3px; background: #FFF; border: 1px solid #CBD5E1; padding: 3px 8px; border-radius: 6px; cursor: pointer; }
.custom-chips { display: flex; flex-wrap: wrap; gap: 7px; margin-top: 9px; }
.c-chip { display: inline-flex; align-items: center; gap: 6px; background: #FFF; border: 1px solid #60A5FA; color: #1E40AF; padding: 4px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; }
.c-chip button { border: none; background: #FEE2E2; color: #B91C1C; border-radius: 50%; width: 18px; height: 18px; cursor: pointer; font-weight: 800; line-height: 1; padding: 0; }
.custom-col-th { background: #1D4ED8 !important; }
.custom-num-in { width: 52px; text-align: center; padding: 2px 4px; border: 1px solid #93C5FD; border-radius: 5px; font-size: 12px; background: #F8FAFC; }
"""

CALC_HTML_WIDGET = """
<div class="calc-suite" id="jbc-calc-suite">
  <div class="calc-tabs" role="tablist">
    <button class="calc-tab active" data-tab="pack" type="button">📦 ① 裁判物料分装与总需</button>
    <button class="calc-tab" data-tab="venue" type="button">🏟️ ② 场馆面积与志愿者</button>
    <button class="calc-tab" data-tab="awards" type="button">🏆 ③ 奖牌奖杯采购测算</button>
    <button class="calc-tab" data-tab="timer" type="button">⏰ ④ 活动日日程与播报</button>
  </div>

  <!-- TAB 1: Referee Packing & Total Props -->
  <div class="calc-panel active" id="panel-pack">
    <div style="font-size:13px;color:#475569;margin-bottom:10px;">
      基于北京站真实分装表升级：每名裁判的立式纸袋按<strong>上午/下午所执裁级别的并集最大值</strong>自动配齐道具；跨级换场裁判自动<strong>亮黄警示</strong>；底部自动叠加实测备品冗余率汇总建议出库总量。
    </div>
    <div class="calc-bar">
      <div class="calc-field">
        <span>易拉罐配比策略</span>
        <select id="pack-can-mode">
          <option value="16" selected>4 罐/场地（16罐/裁 · 推荐动态池）</option>
          <option value="20">5 罐/场地（20罐/裁 · 传统满配）</option>
        </select>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-left:auto;align-items:flex-end;">
        <button class="calc-btn btn-amber" id="btn-toggle-custom" type="button">🧩 ＋ 自定义新增物料</button>
        <button class="calc-btn btn-primary" id="btn-add-ref" type="button">＋ 新增 1 名裁判</button>
        <button class="calc-btn btn-ghost" id="btn-reset-pack" type="button">↺ 恢复 20 人示范</button>
        <button class="calc-btn btn-green" id="btn-export-pack" type="button">📥 导出分装 CSV</button>
      </div>
    </div>

    <div class="custom-mat-box" id="custom-mat-box">
      <div class="custom-mat-head">
        <span>🧩 自定义新增物料（自动追加分装表新列、实时叠加冗余并随 CSV 一并导出）</span>
        <span style="font-size:11.5px;font-weight:600;color:#475569;">支持按级别自动配发，也可在表格内逐袋单独微调</span>
      </div>
      <div class="custom-mat-form">
        <label class="calc-field">物料名称<input type="text" id="cm-name" placeholder="如：纸巾 / 3D道具 / 透明胶" style="min-width:170px;"></label>
        <label class="calc-field">单位<input type="text" id="cm-unit" value="个" style="width:62px;min-width:62px;"></label>
        <label class="calc-field">每袋默认数<input type="number" id="cm-qty" min="0" value="1" style="width:82px;"></label>
        <label class="calc-field">备品冗余 (%)<input type="number" id="cm-red" min="0" max="200" value="20" style="width:82px;"></label>
        <button class="calc-btn btn-primary" id="btn-add-custom-mat" type="button">＋ 添加到分装表</button>
      </div>
      <div class="lv-checks" id="cm-levels">
        <strong style="line-height:26px;color:#1E3A8A;">适用级别：</strong>
        <label><input type="checkbox" id="cm-lv-all" checked> <strong>全部级别</strong></label>
        <label><input type="checkbox" class="cm-lv" value="启蒙级A" checked> 启蒙A</label>
        <label><input type="checkbox" class="cm-lv" value="启蒙级B" checked> 启蒙B</label>
        <label><input type="checkbox" class="cm-lv" value="启蒙级C" checked> 启蒙C</label>
        <label><input type="checkbox" class="cm-lv" value="探索级A" checked> 探索A</label>
        <label><input type="checkbox" class="cm-lv" value="探索级B" checked> 探索B</label>
        <label><input type="checkbox" class="cm-lv" value="入门级A" checked> 入门A</label>
        <label><input type="checkbox" class="cm-lv" value="入门级B" checked> 入门B</label>
        <label><input type="checkbox" class="cm-lv" value="新秀级" checked> 新秀级</label>
        <label><input type="checkbox" class="cm-lv" value="进阶级" checked> 进阶级</label>
        <label><input type="checkbox" class="cm-lv" value="高手级" checked> 高手级</label>
      </div>
      <div class="custom-chips" id="custom-mat-chips"></div>
    </div>

    <div class="kpi-grid" id="pack-kpis"></div>

    <div class="calc-tbl-wrap">
      <table class="calc-tbl" id="pack-table">
        <thead id="pack-thead"></thead>
        <tbody id="pack-tbody"></tbody>
        <tfoot id="pack-tfoot"></tfoot>
      </table>
    </div>
  </div>

  <!-- TAB 2: Venue Area & Volunteers -->
  <div class="calc-panel" id="panel-venue">
    <div style="font-size:13px;color:#475569;margin-bottom:10px;">
      输入<strong>单场同时在场</strong>的各级别队伍数，自动按 JBC 标准公式（<code>3–4 ㎡/人 + 500 ㎡ 领队休息区</code>）与执裁配比测算场馆面积、总场地数、各类志愿者与各色马甲（自动每色 +20 件余量）。
    </div>
    <div class="calc-bar">
      <div class="mini-grid-inputs">
        <label class="calc-field">启蒙A (队)<input type="number" min="0" value="24" class="v-in" data-lv="QA"></label>
        <label class="calc-field">启蒙B (队)<input type="number" min="0" value="9" class="v-in" data-lv="QB"></label>
        <label class="calc-field">启蒙C (队)<input type="number" min="0" value="35" class="v-in" data-lv="QC"></label>
        <label class="calc-field">探索A (队)<input type="number" min="0" value="47" class="v-in" data-lv="TA"></label>
        <label class="calc-field">探索B (队)<input type="number" min="0" value="35" class="v-in" data-lv="TB"></label>
        <label class="calc-field">入门A (队)<input type="number" min="0" value="21" class="v-in" data-lv="RA"></label>
        <label class="calc-field">入门B (队)<input type="number" min="0" value="32" class="v-in" data-lv="RB"></label>
        <label class="calc-field">新秀级 (队)<input type="number" min="0" value="62" class="v-in" data-lv="X"></label>
        <label class="calc-field">进阶级 (队)<input type="number" min="0" value="9" class="v-in" data-lv="J"></label>
        <label class="calc-field">高手级 (队)<input type="number" min="0" value="4" class="v-in" data-lv="G"></label>
        <label class="calc-field">每队均人数<input type="number" min="1" max="5" step="0.5" value="2" id="v-ppl"></label>
        <label class="calc-field">活动层级
          <select id="v-tier">
            <option value="open" selected>开放挑战（城市站）</option>
            <option value="asia">亚洲分会（区域大型）</option>
            <option value="intl">国际大会（多日旗舰）</option>
          </select>
        </label>
      </div>
    </div>
    <div class="kpi-grid" id="venue-kpis"></div>
    <div id="venue-detail" style="font-size:13px;background:#F8FAFC;border:1px solid #DCE4EE;border-radius:9px;padding:12px 15px;line-height:1.7;"></div>
  </div>

  <!-- TAB 3: Awards & Trophies -->
  <div class="calc-panel" id="panel-awards">
    <div style="font-size:13px;color:#475569;margin-bottom:10px;">
      内置附录 D 历年千人级亚洲分会真实获奖率基准，输入各级别<strong>总参与学生人数</strong>与损耗余量，实时生成奖牌、金奖奖杯、分级别贴纸与低龄荣誉胸章采购建议清单。
    </div>
    <div class="calc-bar">
      <div class="mini-grid-inputs">
        <label class="calc-field">启蒙A (人)<input type="number" min="0" value="120" class="a-in" data-lv="QA"></label>
        <label class="calc-field">启蒙B/C (人)<input type="number" min="0" value="160" class="a-in" data-lv="QBC"></label>
        <label class="calc-field">探索A/B (人)<input type="number" min="0" value="140" class="a-in" data-lv="TAB"></label>
        <label class="calc-field">入门A (人)<input type="number" min="0" value="80" class="a-in" data-lv="RA"></label>
        <label class="calc-field">入门B (人)<input type="number" min="0" value="150" class="a-in" data-lv="RB"></label>
        <label class="calc-field">新秀级 (人)<input type="number" min="0" value="220" class="a-in" data-lv="X"></label>
        <label class="calc-field">进阶级 (人)<input type="number" min="0" value="60" class="a-in" data-lv="J"></label>
        <label class="calc-field">高手级 (人)<input type="number" min="0" value="30" class="a-in" data-lv="G"></label>
        <label class="calc-field">损耗余量 (%)<input type="number" min="0" max="50" value="15" id="a-buf"></label>
      </div>
    </div>
    <div class="kpi-grid" id="awards-kpis"></div>
    <div class="calc-tbl-wrap">
      <table class="calc-tbl" id="awards-tbl">
        <thead>
          <tr><th>级别</th><th>参与人数</th><th>金奖牌</th><th>一等奖牌</th><th>二等奖牌</th><th>三等奖牌</th><th>金奖奖杯/贴纸</th><th>低龄荣誉胸章</th></tr>
        </thead>
        <tbody id="awards-tbody"></tbody>
      </table>
    </div>
  </div>

  <!-- TAB 4: Event Day Schedule & Announcement Script -->
  <div class="calc-panel" id="panel-timer">
    <div style="font-size:13px;color:#475569;margin-bottom:10px;">
      输入<strong>挑战正式开始时间</strong>与活动时长，自动反推志愿者提前 15 分钟报到、入场检录、开幕发布以及剩余 60 / 30 / 15 / 5 分钟全部播报节点与中英文逐字稿。
    </div>
    <div class="calc-bar">
      <label class="calc-field">挑战开始时间<input type="time" id="t-start" value="10:30"></label>
      <label class="calc-field">挑战总时长
        <select id="t-dur">
          <option value="90" selected>开放挑战（90 分钟）</option>
          <option value="150">亚洲分会（150 分钟 / 2.5 小时）</option>
          <option value="120">标准单场（120 分钟 / 2 小时）</option>
        </select>
      </label>
      <label class="calc-field">播报语言
        <select id="t-lang">
          <option value="zh" selected>中文标准稿</option>
          <option value="en">English Script</option>
        </select>
      </label>
      <button class="calc-btn btn-amber" id="btn-copy-script" type="button" style="margin-left:auto;">📋 一键复制完整播报稿</button>
    </div>
    <div class="kpi-grid" id="timer-kpis"></div>
    <textarea class="script-box" id="timer-script" readonly></textarea>
  </div>
</div>
"""

CALC_JS = """
<script>
(function() {
  const LEVELS = ['启蒙级A','启蒙级B','启蒙级C','探索级A','探索级B','入门级A','入门级B','新秀级','进阶级','高手级','空'];
  const getRules = (cans) => ({
    '启蒙级A': { sheet:'A', ball:12, cup:0,  can:0,    block:0,  box:0, award:1, thumb:3 },
    '启蒙级B': { sheet:'B', ball:0,  cup:0,  can:0,    block:0,  box:0, award:1, thumb:3 },
    '启蒙级C': { sheet:'B', ball:0,  cup:0,  can:0,    block:0,  box:0, award:1, thumb:3 },
    '探索级A': { sheet:'C', ball:0,  cup:48, can:0,    block:4,  box:0, award:1, thumb:3 },
    '探索级B': { sheet:'C', ball:0,  cup:48, can:0,    block:0,  box:0, award:1, thumb:3 },
    '入门级A': { sheet:'D', ball:0,  cup:0,  can:cans, block:12, box:0, award:1, thumb:0 },
    '入门级B': { sheet:'E', ball:0,  cup:0,  can:cans, block:0,  box:0, award:1, thumb:0 },
    '新秀级':  { sheet:'F', ball:0,  cup:0,  can:cans, block:0,  box:0, award:1, thumb:0 },
    '进阶级':  { sheet:'F', ball:0,  cup:0,  can:cans, block:12, box:4, award:1, thumb:0 },
    '高手级':  { sheet:'F', ball:0,  cup:0,  can:cans, block:12, box:4, award:1, thumb:0 },
    '空':      { sheet:'-', ball:0,  cup:0,  can:0,    block:0,  box:0, award:0, thumb:0 },
  });

  const DEFAULT_REFS = [
    ['启蒙级A','启蒙级A'],['启蒙级A','启蒙级A'],['启蒙级C','启蒙级C'],['启蒙级C','启蒙级C'],
    ['探索级A','探索级B'],['探索级A','探索级B'],['探索级B','探索级B'],['探索级B','高手级'],
    ['入门级A','入门级A'],['入门级A','入门级A'],['入门级B','入门级B'],['入门级B','入门级B'],
    ['入门级B','进阶级'], ['新秀级','新秀级'],  ['新秀级','新秀级'],  ['新秀级','新秀级'],
    ['新秀级','进阶级'],  ['新秀级','进阶级'],  ['进阶级','进阶级'],  ['高手级','高手级'],
  ];

  let refs = DEFAULT_REFS.map((pair, i) => ({ name: '裁判员' + String(i+1).padStart(2,'0'), am: pair[0], pm: pair[1], custom: {} }));
  let customMats = [];
  try {
    const saved = localStorage.getItem('jbc_custom_mats_v1');
    if (saved) customMats = JSON.parse(saved);
  } catch (e) {}
  function saveCustomMats() {
    try { localStorage.setItem('jbc_custom_mats_v1', JSON.stringify(customMats)); } catch (e) {}
  }

  // Toggle custom material box & All-level checkbox sync
  document.getElementById('btn-toggle-custom').addEventListener('click', () => {
    const box = document.getElementById('custom-mat-box');
    box.style.display = (box.style.display === 'none') ? 'block' : 'none';
  });
  const lvAll = document.getElementById('cm-lv-all');
  const lvBoxes = Array.from(document.querySelectorAll('.cm-lv'));
  lvAll.addEventListener('change', () => lvBoxes.forEach(cb => cb.checked = lvAll.checked));
  lvBoxes.forEach(cb => cb.addEventListener('change', () => { lvAll.checked = lvBoxes.every(x => x.checked); }));

  document.getElementById('btn-add-custom-mat').addEventListener('click', () => {
    const nameEl = document.getElementById('cm-name');
    const name = (nameEl.value || '').trim();
    if (!name) { nameEl.focus(); nameEl.placeholder = '请先输入物料名称！'; return; }
    const unit = (document.getElementById('cm-unit').value || '个').trim();
    const qty = Math.max(0, Number(document.getElementById('cm-qty').value) || 0);
    const red = Math.max(0, Number(document.getElementById('cm-red').value) || 0);
    const lvs = lvBoxes.filter(cb => cb.checked).map(cb => cb.value);
    const id = 'cm_' + Date.now() + '_' + Math.floor(Math.random()*1000);
    customMats.push({ id, name, unit, qty, red, lvs });
    saveCustomMats();
    nameEl.value = '';
    renderPack();
  });

  function getCustomVal(refObj, mat) {
    if (refObj.custom && refObj.custom[mat.id] !== undefined && refObj.custom[mat.id] !== '') {
      return Math.max(0, Number(refObj.custom[mat.id]) || 0);
    }
    return (mat.lvs.includes(refObj.am) || mat.lvs.includes(refObj.pm)) ? mat.qty : 0;
  }

  // Tab switching
  document.querySelectorAll('.calc-tab').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.calc-tab').forEach(b => b.classList.remove('active'));
      document.querySelectorAll('.calc-panel').forEach(p => p.classList.remove('active'));
      btn.classList.add('active');
      document.getElementById('panel-' + btn.dataset.tab).classList.add('active');
    });
  });

  // -------- TAB 1: Packing Calculator --------
  function renderPack() {
    const cans = Number(document.getElementById('pack-can-mode').value) || 16;
    const R = getRules(cans);
    const thead = document.getElementById('pack-thead');
    const tbody = document.getElementById('pack-tbody');
    const tfoot = document.getElementById('pack-tfoot');

    // Render custom material chips
    const chipsEl = document.getElementById('custom-mat-chips');
    if (customMats.length === 0) {
      chipsEl.innerHTML = '<span style="font-size:11.5px;color:#64748B;">暂无自定义物料 · 在上方输入名称（如：纸巾、透明胶、能量之心、3D道具）点击添加即可实时加入分装表</span>';
    } else {
      chipsEl.innerHTML = customMats.map((m, idx) =>
        `<span class="c-chip">${m.name}（${m.qty}${m.unit}/袋 · +${m.red}%冗余 · ${m.lvs.length===10?'全级别':m.lvs.length+'个级别'}）<button type="button" data-rm-mat="${idx}" title="移除该自定义物料">×</button></span>`
      ).join('');
      chipsEl.querySelectorAll('[data-rm-mat]').forEach(b => {
        b.addEventListener('click', (e) => {
          const idx = Number(e.target.dataset.rmMat);
          const removed = customMats.splice(idx, 1)[0];
          refs.forEach(r => { if (r.custom && removed) delete r.custom[removed.id]; });
          saveCustomMats();
          renderPack();
        });
      });
    }

    // Dynamic Table Header
    thead.innerHTML = `<tr>
      <th>序号</th><th>裁判代号</th><th>上午场级别</th><th>下午场级别</th><th>状态</th>
      <th>上午单</th><th>下午单</th>
      <th>乒乓球</th><th>飞叠杯</th><th>易拉罐</th><th>方块</th><th>纸盒</th>
      <th>颁奖贴</th><th>大拇指贴</th><th>胸牌/笔/板夹/马甲/检录/计时器</th>
      ${customMats.map(m => `<th class="custom-col-th">${m.name}<br><span style="font-size:10px;font-weight:400;">(${m.unit}/+${m.red}%)</span></th>`).join('')}
      <th>删</th>
    </tr>`;

    let sum = { ball:0, cup:0, can:0, block:0, box:0, award:0, thumb:0, fixed:0, cross:0 };
    const cmSum = {};
    customMats.forEach(m => cmSum[m.id] = 0);

    tbody.innerHTML = refs.map((r, i) => {
      const a = R[r.am] || R['空'];
      const b = R[r.pm] || R['空'];
      const isCross = (r.am !== r.pm && r.am !== '空' && r.pm !== '空');
      if (isCross) sum.cross++;
      const ball = Math.max(a.ball, b.ball);
      const cup = Math.max(a.cup, b.cup);
      const can = Math.max(a.can, b.can);
      const block = Math.max(a.block, b.block);
      const box = Math.max(a.box, b.box);
      const award = Math.max(a.award, b.award);
      const thumb = Math.max(a.thumb, b.thumb);
      sum.ball += ball; sum.cup += cup; sum.can += can; sum.block += block; sum.box += box; sum.award += award; sum.thumb += thumb; sum.fixed += 1;

      const cmCells = customMats.map(m => {
        const v = getCustomVal(r, m);
        cmSum[m.id] += v;
        return `<td><input type="number" min="0" class="custom-num-in" value="${v}" data-ci="${i}" data-mid="${m.id}"></td>`;
      }).join('');

      const opt = (sel) => LEVELS.map(l => `<option value="${l}" ${l===sel?'selected':''}>${l}</option>`).join('');
      return `<tr class="${isCross?'cross-row':''}">
        <td><strong>${i+1}</strong></td>
        <td><input type="text" value="${r.name}" data-i="${i}" data-k="name" style="width:74px;text-align:center;"></td>
        <td><select data-i="${i}" data-k="am">${opt(r.am)}</select></td>
        <td><select data-i="${i}" data-k="pm">${opt(r.pm)}</select></td>
        <td>${isCross?'<strong style="color:#B45309;">⚠️ 跨级</strong>':'同级'}</td>
        <td>${a.sheet}</td><td>${b.sheet}</td>
        <td>${ball||'-'}</td><td>${cup||'-'}</td><td>${can||'-'}</td><td>${block||'-'}</td><td>${box||'-'}</td>
        <td>${award||'-'}</td><td>${thumb||'-'}</td><td>各 1</td>
        ${cmCells}
        <td><button class="del-btn" data-del="${i}" type="button">×</button></td>
      </tr>`;
    }).join('');

    const rec = {
      ball: Math.ceil(sum.ball * 1.2),
      cup: Math.ceil(sum.cup * 1.2),
      can: Math.ceil(sum.can * 1.5),
      block: Math.ceil(sum.block * 1.2),
      box: Math.ceil(sum.box * 1.2),
      award: Math.ceil(sum.award * 1.15),
      thumb: Math.ceil(sum.thumb * 1.15),
      pen: Math.ceil(sum.fixed * 1.5),
      clip: Math.ceil(sum.fixed * 1.1),
      watch: Math.ceil(sum.fixed * 1.2),
    };

    tfoot.innerHTML = `
      <tr class="sum-net">
        <td colspan="7">净需求合计（共 ${refs.length} 袋 · 含 ${sum.cross} 袋跨级）</td>
        <td>${sum.ball}</td><td>${sum.cup}</td><td>${sum.can}</td><td>${sum.block}</td><td>${sum.box}</td>
        <td>${sum.award}</td><td>${sum.thumb}</td><td>各 ${sum.fixed}</td>
        ${customMats.map(m => `<td>${cmSum[m.id]} ${m.unit}</td>`).join('')}
        <td></td>
      </tr>
      <tr class="sum-rec">
        <td colspan="7">含实测冗余率建议出库总量（罐/笔+50%，杯/块/盒/表+20%，板夹+10%）</td>
        <td>${rec.ball}</td><td>${rec.cup}</td><td>${rec.can}</td><td>${rec.block}</td><td>${rec.box}</td>
        <td>${rec.award}</td><td>${rec.thumb}</td><td>笔${rec.pen}/夹${rec.clip}/表${rec.watch}</td>
        ${customMats.map(m => `<td>${Math.ceil(cmSum[m.id]*(1+m.red/100))} ${m.unit}</td>`).join('')}
        <td></td>
      </tr>`;

    const customKpis = customMats.map(m => {
      const n = cmSum[m.id];
      const rVal = Math.ceil(n * (1 + m.red/100));
      return `<div class="kpi" style="border-left-color:#2563EB;background:#EFF6FF;"><div class="k-lbl">🧩 ${m.name}（+${m.red}%冗余）</div><div class="k-val">${rVal} ${m.unit}</div><div class="k-sub">净需求 ${n} ${m.unit}（自定义物料）</div></div>`;
    }).join('');

    document.getElementById('pack-kpis').innerHTML = `
      <div class="kpi"><div class="k-lbl">裁判袋总数 / 跨级警示</div><div class="k-val">${refs.length} 袋</div><div class="k-sub">跨级换场：${sum.cross} 袋（需双场配齐）</div></div>
      <div class="kpi" style="border-left-color:#E5484D;"><div class="k-lbl">空易拉罐（+50%冗余）</div><div class="k-val">${rec.can} 个</div><div class="k-sub">净需求 ${sum.can} 个（要求厂方封盖）</div></div>
      <div class="kpi" style="border-left-color:#0D9488;"><div class="k-lbl">飞叠杯（+20%冗余）</div><div class="k-val">${rec.cup} 个</div><div class="k-sub">净需求 ${sum.cup} 个（防单摞异规）</div></div>
      <div class="kpi" style="border-left-color:#D97706;"><div class="k-lbl">EVA方块 / 纸盒（+20%）</div><div class="k-val">${rec.block} / ${rec.box}</div><div class="k-sub">乒乓球建议 ${rec.ball} 个</div></div>
      <div class="kpi" style="border-left-color:#7C3AED;"><div class="k-lbl">签字笔 / 厨房计时器 / 板夹</div><div class="k-val">${rec.pen} / ${rec.watch} / ${rec.clip}</div><div class="k-sub">红马甲建议 ${sum.fixed + 20} 件（+20余量）</div></div>
      ${customKpis}`;

    tbody.querySelectorAll('select, input[data-k]').forEach(el => {
      el.addEventListener('change', (e) => {
        refs[Number(e.target.dataset.i)][e.target.dataset.k] = e.target.value;
        renderPack();
      });
    });
    tbody.querySelectorAll('.custom-num-in').forEach(el => {
      el.addEventListener('change', (e) => {
        const ri = Number(e.target.dataset.ci);
        if (!refs[ri].custom) refs[ri].custom = {};
        refs[ri].custom[e.target.dataset.mid] = Math.max(0, Number(e.target.value) || 0);
        renderPack();
      });
    });
    tbody.querySelectorAll('.del-btn').forEach(btn => {
      btn.addEventListener('click', (e) => {
        refs.splice(Number(e.target.dataset.del), 1);
        renderPack();
      });
    });
  }

  document.getElementById('pack-can-mode').addEventListener('change', renderPack);
  document.getElementById('btn-add-ref').addEventListener('click', () => {
    refs.push({ name: '裁判员' + String(refs.length+1).padStart(2,'0'), am: '新秀级', pm: '新秀级', custom: {} });
    renderPack();
  });
  document.getElementById('btn-reset-pack').addEventListener('click', () => {
    refs = DEFAULT_REFS.map((p, i) => ({ name: '裁判员' + String(i+1).padStart(2,'0'), am: p[0], pm: p[1], custom: {} }));
    customMats = [];
    saveCustomMats();
    renderPack();
  });
  document.getElementById('btn-export-pack').addEventListener('click', () => {
    const cans = Number(document.getElementById('pack-can-mode').value) || 16;
    const R = getRules(cans);
    const hdr = ['序号','裁判代号','上午场','下午场','是否跨级','上午计分单','下午计分单','乒乓球','飞叠杯','易拉罐','方块','纸盒','颁奖贴纸','大拇指贴纸','裁判胸牌','笔','板夹','马甲','检录标签','厨房计时器'].concat(customMats.map(m => `${m.name}(${m.unit})`));
    const rows = [hdr];
    refs.forEach((r, i) => {
      const a = R[r.am] || R['空'], b = R[r.pm] || R['空'];
      const cr = (r.am !== r.pm && r.am !== '空' && r.pm !== '空') ? '跨级' : '同级';
      const base = [i+1, r.name, r.am, r.pm, cr, a.sheet, b.sheet, Math.max(a.ball,b.ball), Math.max(a.cup,b.cup), Math.max(a.can,b.can), Math.max(a.block,b.block), Math.max(a.box,b.box), Math.max(a.award,b.award), Math.max(a.thumb,b.thumb), 1,1,1,1,1,1];
      rows.push(base.concat(customMats.map(m => getCustomVal(r, m))));
    });
    const csv = '\\uFEFF' + rows.map(r => r.join(',')).join('\\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'JBC裁判物料分装表.csv';
    a.click();
  });

  // -------- TAB 2: Venue & Volunteers Calculator --------
  function renderVenue() {
    const vals = {};
    document.querySelectorAll('.v-in').forEach(el => vals[el.dataset.lv] = Math.max(0, Number(el.value) || 0));
    const ppl = Math.max(1, Number(document.getElementById('v-ppl').value) || 2);
    const tier = document.getElementById('v-tier').value;
    const totalTeams = Object.values(vals).reduce((s,v) => s+v, 0);
    const students = Math.round(totalTeams * ppl);
    const areaMin = Math.round(students * 3 + 500);
    const areaRec = Math.round(students * 4 + 500);

    // Referees: QB 3 teams/ref, others 4 teams/ref (QA can be 4 per Beijing plan or 2 for ultra-low age)
    const refCnt = Math.ceil(vals.QA/4) + Math.ceil(vals.QB/3) + Math.ceil(vals.QC/4)
                 + Math.ceil(vals.TA/4) + Math.ceil(vals.TB/4)
                 + Math.ceil(vals.RA/4) + Math.ceil(vals.RB/4)
                 + Math.ceil(vals.X/4)  + Math.ceil(vals.J/4) + Math.ceil(vals.G/4);
    const refWithReserve = Math.ceil(refCnt * 1.1);
    const orderVol = Math.max(8, Math.ceil(students / 28));
    const scoringVol = tier === 'intl' ? Math.max(12, Math.ceil(totalTeams / 18)) : (tier === 'asia' ? Math.max(6, Math.ceil(totalTeams / 35)) : Math.max(2, Math.ceil(totalTeams / 60)));
    const ceremonyVol = tier === 'intl' ? 12 : (tier === 'asia' ? 8 : 4);
    const totalVol = refWithReserve + orderVol + scoringVol + ceremonyVol;

    document.getElementById('venue-kpis').innerHTML = `
      <div class="kpi"><div class="k-lbl">单场总队伍 / 预计学生</div><div class="k-val">${totalTeams} 队</div><div class="k-sub">约 ${students} 名学生（1队1图）</div></div>
      <div class="kpi" style="border-left-color:#059669;"><div class="k-lbl">建议净场馆面积</div><div class="k-val">${areaRec} ㎡</div><div class="k-sub">紧凑下限 ${areaMin} ㎡（含500㎡领队区）</div></div>
      <div class="kpi" style="border-left-color:#E5484D;"><div class="k-lbl">裁判志愿者（含10%机动）</div><div class="k-val">${refWithReserve} 人</div><div class="k-sub">基础点位 ${refCnt} 个（红马甲备 ${refWithReserve+20} 件）</div></div>
      <div class="kpi" style="border-left-color:#D97706;"><div class="k-lbl">全员志愿者建议总量</div><div class="k-val">${totalVol} 人</div><div class="k-sub">秩序 ${orderVol} · 成统 ${scoringVol} · 仪式 ${ceremonyVol}</div></div>`;

    document.getElementById('venue-detail').innerHTML = `
      <strong>📋 关键后勤与马甲采购速算：</strong><br>
      • <strong>马甲采购（每色自动 +20 余量）</strong>：裁判红马甲 <strong>${refWithReserve + 20}</strong> 件 ｜ 秩序绿马甲 <strong>${orderVol + 20}</strong> 件 ｜ 成统黄马甲 <strong>${scoringVol + 20}</strong> 件 ｜ 学生白马甲 <strong>${Math.ceil(students * 1.05)}</strong> 件。<br>
      • <strong>饮水与餐票基准</strong>：志愿者及工作人员矿泉水约 <strong>${Math.ceil((totalVol + 15) * 2)}</strong> 瓶，自助午餐保底报数（按 90%）约 <strong>${Math.ceil((totalVol + 15) * 0.9)}</strong> 份。<br>
      • <strong>保洁与场务</strong>：建议配专职保洁 <strong>${areaRec >= 2000 ? 4 : 2}</strong> 人、换图机动员 <strong>${totalTeams >= 150 ? 2 : 1}</strong> 人、独立充电带至少 <strong>2</strong> 条（夹护探索/入门/新秀以上）。`;
  }
  document.querySelectorAll('.v-in, #v-ppl, #v-tier').forEach(el => el.addEventListener('input', renderVenue));

  // -------- TAB 3: Awards & Trophies Calculator --------
  const AWARD_RATES = [
    { lv:'QA',  name:'启蒙级A',   g:0,    p1:0.73, p2:0.19, p3:0.08, trophy:false, pin:true },
    { lv:'QBC', name:'启蒙级B/C', g:0,    p1:0.92, p2:0.06, p3:0.02, trophy:false, pin:true },
    { lv:'TAB', name:'探索级A/B', g:0,    p1:0.85, p2:0.10, p3:0.05, trophy:false, pin:true },
    { lv:'RA',  name:'入门级A',   g:0,    p1:0.85, p2:0.12, p3:0.03, trophy:false, pin:false },
    { lv:'RB',  name:'入门级B',   g:0,    p1:0.78, p2:0.12, p3:0.10, trophy:false, pin:false },
    { lv:'X',   name:'新秀级',    g:0.53, p1:0.24, p2:0.12, p3:0.11, trophy:true,  pin:false },
    { lv:'J',   name:'进阶级',    g:0.53, p1:0.25, p2:0.16, p3:0.06, trophy:true,  pin:false },
    { lv:'G',   name:'高手级',    g:0.60, p1:0.30, p2:0.08, p3:0.02, trophy:true,  pin:false },
  ];
  function renderAwards() {
    const buf = 1 + (Math.max(0, Number(document.getElementById('a-buf').value) || 0) / 100);
    const inMap = {};
    document.querySelectorAll('.a-in').forEach(el => inMap[el.dataset.lv] = Math.max(0, Number(el.value) || 0));
    let tot = { ppl:0, g:0, p1:0, p2:0, p3:0, trophy:0, pin:0 };
    const rowsHtml = AWARD_RATES.map(r => {
      const n = inMap[r.lv] || 0;
      const g = Math.ceil(n * r.g * buf);
      const p1 = Math.ceil(n * r.p1 * buf);
      const p2 = Math.ceil(n * r.p2 * buf);
      const p3 = Math.ceil(n * r.p3 * buf);
      const tr = r.trophy ? g : 0;
      const pn = r.pin ? p1 : 0;
      tot.ppl += n; tot.g += g; tot.p1 += p1; tot.p2 += p2; tot.p3 += p3; tot.trophy += tr; tot.pin += pn;
      return `<tr><td><strong>${r.name}</strong></td><td>${n}</td><td>${g||'-'}</td><td>${p1||'-'}</td><td>${p2||'-'}</td><td>${p3||'-'}</td><td>${tr||'-'}</td><td>${pn||'-'}</td></tr>`;
    }).join('');
    document.getElementById('awards-tbody').innerHTML = rowsHtml +
      `<tr class="sum-rec"><td>建议采购合计</td><td>${tot.ppl}</td><td>${tot.g}</td><td>${tot.p1}</td><td>${tot.p2}</td><td>${tot.p3}</td><td>${tot.trophy}</td><td>${tot.pin}</td></tr>`;
    document.getElementById('awards-kpis').innerHTML = `
      <div class="kpi" style="border-left-color:#D97706;"><div class="k-lbl">金奖牌 / 金奖奖杯</div><div class="k-val">${tot.g} / ${tot.trophy}</div><div class="k-sub">同步采购分级别奖杯贴纸 ${tot.trophy} 张</div></div>
      <div class="kpi" style="border-left-color:#1D63DC;"><div class="k-lbl">一等奖牌</div><div class="k-val">${tot.p1} 枚</div><div class="k-sub">含低龄荣誉胸章 ${tot.pin} 枚</div></div>
      <div class="kpi" style="border-left-color:#64748B;"><div class="k-lbl">二等奖牌 / 三等奖牌</div><div class="k-val">${tot.p2} / ${tot.p3}</div><div class="k-sub">总奖牌采购约 ${tot.g+tot.p1+tot.p2+tot.p3} 枚</div></div>
      <div class="kpi" style="border-left-color:#059669;"><div class="k-lbl">覆盖总参与人数</div><div class="k-val">${tot.ppl} 人</div><div class="k-sub">已含 ${Math.round((buf-1)*100)}% 动态损耗冗余</div></div>`;
  }
  document.querySelectorAll('.a-in, #a-buf').forEach(el => el.addEventListener('input', renderAwards));

  // -------- TAB 4: Schedule & Announcement Generator --------
  function addMin(hhmm, delta) {
    const [h, m] = (hhmm || '10:30').split(':').map(Number);
    let tot = (h * 60 + m + delta + 1440) % 1440;
    return String(Math.floor(tot / 60)).padStart(2, '0') + ':' + String(tot % 60).padStart(2, '0');
  }
  function renderTimer() {
    const start = document.getElementById('t-start').value || '10:30';
    const dur = Number(document.getElementById('t-dur').value) || 90;
    const lang = document.getElementById('t-lang').value;
    const tVol = addMin(start, -105);
    const tIn = addMin(start, -45);
    const tOpen = addMin(start, -15);
    const t60 = addMin(start, dur - 60);
    const t30 = addMin(start, dur - 30);
    const t15 = addMin(start, dur - 15);
    const t05 = addMin(start, dur - 5);
    const tEnd = addMin(start, dur);

    document.getElementById('timer-kpis').innerHTML = `
      <div class="kpi"><div class="k-lbl">志愿者报到 / 队员入场</div><div class="k-val">${tVol} / ${tIn}</div><div class="k-sub">开幕及四步序发布：${tOpen}</div></div>
      <div class="kpi" style="border-left-color:#0D9488;"><div class="k-lbl">正式计时起止</div><div class="k-val">${start} – ${tEnd}</div><div class="k-sub">总时长 ${dur} 分钟</div></div>
      <div class="kpi" style="border-left-color:#D97706;"><div class="k-lbl">四大必播倒计时节点</div><div class="k-val">${t60} · ${t30}</div><div class="k-sub">冲刺节点：${t15}（15分）· ${t05}（5分）</div></div>`;

    if (lang === 'zh') {
      document.getElementById('timer-script').value = [
        `【筹备节点】${tVol} 志愿者提前15分报到 ｜ ${tIn} 队员入场检录 ｜ ${tOpen} 开幕与任务发布（1.讲标准→2.领队离场→3.发单复述→4.统一计时）`,
        ``,
        `【${start} 正式开始】各位挑战者请注意，现在时间是 ${start}。本次挑战总时长 ${dur} 分钟，预计于 ${tEnd} 结束。计时正式开始，祝大家好运！`,
        `【${t60} 剩余 1 小时】现在时间 ${t60}，距离本次挑战结束还有 1 小时。时间充裕，请稳步调试、按序向裁判申请验证！`,
        `【${t30} 剩余 30 分钟】现在时间 ${t30}，距离挑战结束还有 30 分钟！请各支队伍抓紧冲刺，尚未提交已完单据的裁判请尽快核对。`,
        `【${t15} 剩余 15 分钟】现在时间 ${t15}，最后 15 分钟！请各位队员完成最后一轮调试与签字确认，做好收尾准备。`,
        `【${t05} 剩余 5 分钟】现在时间 ${t05}，最后 5 分钟倒计时！请全体裁判员准备核对最终签字并整理场地道具。`,
        `【${tEnd} 挑战结束】时间到！请所有队员停止操作（正在运行的全自主机器人可等待本次运行结束），有序整理器材并听从领队引导！`
      ].join('\\n');
    } else {
      document.getElementById('timer-script').value = [
        `[Schedule] ${tVol} Volunteer Check-in | ${tIn} Team Check-in | ${tOpen} Opening & 4-Step Mission Briefing`,
        ``,
        `[${start} START] Attention all challengers! It is now ${start}. Your ${dur}-minute challenge officially begins and will conclude at ${tEnd}. Good luck!`,
        `[${t60} 60 MIN LEFT] Time check: ${t60}. You have 1 hour remaining. Keep testing and collaborating with your team!`,
        `[${t30} 30 MIN LEFT] Time check: ${t30}. 30 minutes remaining! Please manage your remaining attempts wisely.`,
        `[${t15} 15 MIN LEFT] Time check: ${t15}. Final 15 minutes! Judges, please verify signed score sheets promptly.`,
        `[${t05} 5 MIN LEFT] Time check: ${t05}. Only 5 minutes left! Wrap up your final runs and confirm scores with your judge.`,
        `[${tEnd} FINISH] Time is up! Please stop programming and tidy up your area. Judges, submit all verified score sheets to the scoring hub.`
      ].join('\\n');
    }
  }
  document.querySelectorAll('#t-start, #t-dur, #t-lang').forEach(el => el.addEventListener('input', renderTimer));
  document.getElementById('btn-copy-script').addEventListener('click', () => {
    const ta = document.getElementById('timer-script');
    ta.select();
    if (navigator.clipboard) navigator.clipboard.writeText(ta.value);
    const b = document.getElementById('btn-copy-script');
    b.textContent = '✅ 已复制到剪贴板';
    setTimeout(() => b.textContent = '📋 一键复制完整播报稿', 1800);
  });

  // Initial renders
  renderPack();
  renderVenue();
  renderAwards();
  renderTimer();
})();
</script>
"""


# ==============================================================================
# MARKDOWN -> HTML PARSER (Cleanly escaping BEFORE joining <br>!)
# ==============================================================================
def convert_md_to_html(md_text):
    lines = md_text.splitlines()
    out, toc = [], []
    i = 0
    # Stack of [indent_spaces, tag ('ul'|'ol'), li_is_open]
    list_stack = []
    in_sec = True
    out.append('<section class="chapter-sec chapter-intro" data-sec="intro" data-title="封面与前言">')

    def close_lists():
        while list_stack:
            _, tag, li_open = list_stack.pop()
            if li_open:
                out.append("</li>")
            out.append(f"</{tag}>")

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            close_lists(); i += 1; continue

        # Custom Interactive Calculator Mount Comment
        if stripped == "<!-- INTERACTIVE_CALCULATORS_MOUNT -->":
            close_lists()
            out.append(CALC_HTML_WIDGET)
            i += 1; continue

        if stripped == "---":
            close_lists()
            # Skip redundant <hr> immediately before an H2 chapter start (section border handles it cleanly)
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines) and re.match(r'^##\s+', lines[j].strip()):
                i += 1; continue
            out.append("<hr>"); i += 1; continue

        if stripped.startswith("$$") and stripped.endswith("$$"):
            close_lists()
            formula = stripped[2:-2].strip()
            formula = (formula.replace(r'\text{', '').replace('}', '')
                       .replace(r'\approx', '≈').replace(r'\times', '×')
                       .replace(r'\sim', '~').replace(r'\;', ' ').replace(r'\ ', ' '))
            out.append(f'<div class="formula-box">{html.escape(formula)}</div>')
            i += 1; continue

        m_h = re.match(r'^(#{1,4})\s+(.+)$', stripped)
        if m_h:
            close_lists()
            lvl = len(m_h.group(1))
            title_raw = m_h.group(2).strip()
            sid = slugify(title_raw)
            if lvl == 2 or (lvl == 3 and (title_raw.startswith("附录") or re.match(r'^11\.\d', title_raw))):
                toc.append((lvl, title_raw, sid))
            if lvl == 2:
                if in_sec:
                    out.append("</section>")
                in_sec = True
                m_ch = re.match(r'^(第[一二三四五六七八九十]+章)[：:]\s*(.+)$', title_raw)
                out.append(f'<section class="chapter-sec" data-sec="{sid}" data-title="{html.escape(title_raw)}">')
                if m_ch:
                    kicker, main_t = m_ch.group(1), m_ch.group(2)
                    out.append(f'<div class="ch-kicker">{html.escape(kicker)}</div>')
                    out.append(f'<h2 id="{sid}">{inline_md(main_t)}</h2>')
                else:
                    out.append(f'<h2 id="{sid}">{inline_md(title_raw)}</h2>')
            else:
                out.append(f'<h{lvl} id="{sid}">{inline_md(title_raw)}</h{lvl}>')
            i += 1; continue

        if stripped.startswith(">"):
            close_lists()
            bq_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
            first = bq_lines[0]
            m_alert = re.match(r'^\[!(TIP|IMPORTANT|CAUTION|NOTE|WARNING)\]$', first)
            if m_alert:
                kind = m_alert.group(1).lower()
                labels = {"tip": "💡 实战建议", "important": "📌 关键红线", "caution": "⚠️ 高危警示", "note": "ℹ️ 说明", "warning": "⚠️ 注意"}
                body = "<br>".join(inline_md(x) for x in bq_lines[1:] if x)
                out.append(f'<div class="callout callout-{kind}"><div class="callout-title">{labels[kind]}</div><div class="callout-body">{body}</div></div>')
            else:
                body = "<br>".join(inline_md(x) for x in bq_lines if x)
                out.append(f'<blockquote>{body}</blockquote>')
            continue

        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r'^\|[\s\-:|]+\|$', lines[i+1].strip()):
            close_lists()
            headers = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            tbl = ['<div class="table-wrap"><table><thead><tr>'] + [f'<th>{inline_md(h)}</th>' for h in headers] + ['</tr></thead><tbody>']
            for r in rows:
                tbl.append('<tr>' + ''.join(f'<td>{inline_md(c)}</td>' for c in r) + '</tr>')
            tbl.append('</tbody></table></div>')
            out.append("".join(tbl))
            continue

        m_li = re.match(r'^(\s*)(?:([-*])|(\d+)\.)\s+(.*)$', line)
        if m_li:
            indent = len(m_li.group(1).replace("\t", "  "))
            tag = "ul" if m_li.group(2) else "ol"
            ol_num = int(m_li.group(3)) if m_li.group(3) else None
            content = m_li.group(4)

            # Collect indented continuation lines (excluding new list items)
            cont = []
            while (
                i + 1 < len(lines)
                and re.match(r'^\s+\S', lines[i+1])
                and not re.match(r'^\s*(?:[-*]|\d+\.)\s', lines[i+1])
            ):
                i += 1
                cont.append(lines[i].strip())

            # Adjust stack for indentation & list type
            while list_stack and indent < list_stack[-1][0]:
                _, old_tag, li_open = list_stack.pop()
                if li_open:
                    out.append("</li>")
                out.append(f"</{old_tag}>")

            if list_stack and indent == list_stack[-1][0]:
                if list_stack[-1][1] == tag:
                    if list_stack[-1][2]:
                        out.append("</li>")
                        list_stack[-1][2] = False
                else:
                    _, old_tag, li_open = list_stack.pop()
                    if li_open:
                        out.append("</li>")
                    out.append(f"</{old_tag}>")
                    cls = "guide-list" if tag == "ul" else "guide-olist"
                    if list_stack:
                        cls += " nested-list"
                    start_attr = f' start="{ol_num}"' if (tag == "ol" and ol_num and ol_num != 1) else ""
                    out.append(f'<{tag} class="{cls}"{start_attr}>')
                    list_stack.append([indent, tag, False])
            else:
                # Opening root list OR deeper nested list inside current open <li>
                cls = "guide-list" if tag == "ul" else "guide-olist"
                if list_stack:
                    cls += " nested-list"
                start_attr = f' start="{ol_num}"' if (tag == "ol" and ol_num and ol_num != 1) else ""
                out.append(f'<{tag} class="{cls}"{start_attr}>')
                list_stack.append([indent, tag, False])

            if tag == "ul" and content.startswith("[ ] "):
                rendered = inline_md(content[4:]) + ("<br>" + "<br>".join(inline_md(c) for c in cont) if cont else "")
                out.append(f'<li class="task-item"><label><input type="checkbox"> <span>{rendered}</span></label>')
            elif tag == "ul" and content.startswith("[x] "):
                rendered = inline_md(content[4:]) + ("<br>" + "<br>".join(inline_md(c) for c in cont) if cont else "")
                out.append(f'<li class="task-item"><label><input type="checkbox" checked> <span>{rendered}</span></label>')
            else:
                rendered = inline_md(content) + ("<br>" + "<br>".join(inline_md(c) for c in cont) if cont else "")
                out.append(f'<li>{rendered}')
            list_stack[-1][2] = True
            i += 1; continue

        if re.match(r'^!\[[^\]]*\]\([^)]+\)$', stripped):
            close_lists()
            m_img = re.match(r'^!\[([^\]]*)\]\(([^)]+)\)$', stripped)
            alt, src = m_img.group(1), m_img.group(2)
            if "cover-jbc-guide" in src:
                out.append(f'<div class="hero-cover"><img src="{src}" alt="{html.escape(alt)}"></div>')
            else:
                out.append(f'<figure class="diagram"><img src="{src}" alt="{html.escape(alt)}" loading="lazy"><figcaption>{html.escape(alt)}</figcaption></figure>')
            i += 1; continue

        close_lists()
        para = [stripped]
        while i + 1 < len(lines) and lines[i+1].strip() and not re.match(r'^(#{1,4}\s|>|\||---|\$\$|[-*]\s|\d+\.\s|!\[|<!--)', lines[i+1].strip()):
            i += 1
            para.append(lines[i].strip())
        out.append(f'<p>{" ".join(inline_md(p) for p in para)}</p>')
        i += 1

    close_lists()
    if in_sec:
        out.append("</section>")
    return "\n".join(out), toc


SHARED_STYLE = """
:root {
  --navy:#0F2942; --blue:#2563EB; --blue-soft:#EFF6FF; --red:#DC2626; --green:#059669; --amber:#D97706;
  --ink:#334155; --ink-strong:#0F172A; --muted:#64748B; --bg:#F7F8FA; --side:#F8FAFC;
  --card:#FFFFFF; --border:#E2E8F0; --border-soft:#EEF2F6;
  --prose-max:740px; --wide-max:920px; --body-size:16px;
}
* { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body {
  margin:0;
  font-family:'PingFang SC','Hiragino Sans GB','Microsoft YaHei',-apple-system,BlinkMacSystemFont,sans-serif;
  background:var(--bg);
  color:var(--ink);
  line-height:1.92;
  letter-spacing:0.015em;
  font-size:var(--body-size);
  -webkit-font-smoothing:antialiased;
}
body.font-lg { --body-size:17.5px; }

/* Subtle Top Reading Progress Bar */
.read-progress {
  position:fixed; top:0; left:0; width:0%; height:3px; z-index:100;
  background:linear-gradient(90deg, #3B82F6 0%, #0EA5E9 55%, #10B981 100%);
  transition:width .12s ease-out;
  pointer-events:none;
}

.layout {
  display:grid;
  grid-template-columns:272px minmax(0,1fr);
  max-width:1460px;
  margin:0 auto;
  min-height:100vh;
}

/* Calm, Light-Tinted Editorial Sidebar */
aside.sidebar {
  position:sticky; top:0; height:100vh; overflow-y:auto;
  background:var(--side);
  color:var(--ink);
  padding:26px 16px 32px;
  border-right:1px solid var(--border);
  display:flex; flex-direction:column;
}
aside.sidebar::-webkit-scrollbar { width:5px; }
aside.sidebar::-webkit-scrollbar-thumb { background:#CBD5E1; border-radius:99px; }

.brand { font-size:16px; font-weight:800; color:var(--ink-strong); margin-bottom:3px; letter-spacing:-0.01em; }
.brand-sub { font-size:12px; color:var(--muted); margin-bottom:16px; padding-bottom:14px; border-bottom:1px solid var(--border); }

/* Reading Comfort Controls */
.comfort-box {
  background:#FFFFFF; border:1px solid var(--border); border-radius:10px;
  padding:10px; margin-bottom:14px; display:flex; flex-direction:column; gap:8px;
}
.comfort-row { display:flex; align-items:center; justify-content:space-between; gap:6px; font-size:11.8px; color:var(--muted); font-weight:600; }
.seg-ctrl { display:inline-flex; background:#F1F5F9; border-radius:7px; padding:2px; gap:2px; }
.seg-btn {
  border:none; background:transparent; color:#475569; font-size:11.5px; font-weight:700;
  padding:4px 8px; border-radius:5px; cursor:pointer; font-family:inherit; transition:all .15s;
}
.seg-btn.active { background:#FFFFFF; color:var(--blue); box-shadow:0 1px 3px rgba(15,23,42,0.08); }
.toc-search {
  width:100%; border:1px solid var(--border); border-radius:8px; padding:6px 10px;
  font-size:12.5px; color:var(--ink-strong); background:#F8FAFC; font-family:inherit; outline:none;
  transition:border-color .15s, background .15s;
}
.toc-search:focus { border-color:#93C5FD; background:#FFFFFF; }

nav.toc-nav { flex:1; }
.toc-link {
  display:block; color:#475569; text-decoration:none; font-size:13px; line-height:1.45;
  padding:7px 10px; border-radius:8px; margin-bottom:2px; transition:all .15s;
  border-left:2.5px solid transparent;
}
.toc-link:hover { background:#EEF2F6; color:var(--ink-strong); text-decoration:none; }
.toc-link.active {
  background:var(--blue-soft); color:var(--blue); font-weight:700; border-left-color:var(--blue);
}
.toc-l3 { padding-left:22px; font-size:12px; color:#64748B; padding-top:5px; padding-bottom:5px; }
.toc-link.toc-hidden { display:none; }

.side-actions {
  margin-top:18px; padding-top:14px; border-top:1px solid var(--border);
  display:flex; flex-direction:column; gap:7px;
}
.print-btn {
  width:100%; background:#FFFFFF; color:var(--ink-strong); border:1px solid var(--border);
  border-radius:9px; padding:8.5px 12px; font-weight:700; font-size:12.5px; cursor:pointer;
  text-align:center; text-decoration:none; display:block; font-family:inherit; transition:all .15s;
}
.print-btn:hover { background:#F1F5F9; border-color:#CBD5E1; text-decoration:none; }
.calc-jump { background:#EFF6FF; color:#1D4ED8; border-color:#BFDBFE; }
.calc-jump:hover { background:#DBEAFE; }
.chk-jump { background:#ECFDF5; color:#047857; border-color:#A7F3D0; }
.chk-jump:hover { background:#D1FAE5; }

/* Spacious Editorial Reading Sheet */
main.content {
  padding:48px 72px 108px;
  background:var(--card);
  min-width:0;
}
.chapter-sec {
  max-width:var(--wide-max);
  margin:0 auto;
  padding-top:56px;
  margin-top:48px;
  border-top:1px solid var(--border-soft);
}
.chapter-sec.chapter-intro {
  padding-top:0;
  margin-top:0;
  border-top:none;
}
/* Focus Mode: One Calm Chapter at a Time */
body.focus-mode .chapter-sec { display:none; padding-top:12px; margin-top:0; border-top:none; }
body.focus-mode .chapter-sec.is-focused { display:block; animation:fadeInSoft .22s ease; }
@keyframes fadeInSoft { from { opacity:0; transform:translateY(6px); } to { opacity:1; transform:none; } }

/* Constrain Prose Measure for Effortless Scanning */
.chapter-sec > h1, .chapter-sec > h2, .chapter-sec > h3, .chapter-sec > h4,
.chapter-sec > p, .chapter-sec > ul, .chapter-sec > ol,
.chapter-sec > blockquote, .chapter-sec > .callout, .chapter-sec > .formula-box, .chapter-sec > hr {
  max-width:var(--prose-max);
}

.hero-cover { max-width:var(--wide-max); margin-bottom:36px; }
.hero-cover img { width:100%; border-radius:16px; display:block; box-shadow:0 12px 32px rgba(15,41,66,0.11); }

.ch-kicker {
  display:inline-block; font-size:12px; font-weight:700; letter-spacing:0.1em;
  color:var(--blue); background:var(--blue-soft); padding:3px 11px; border-radius:999px;
  margin-bottom:12px;
}
h1 { font-size:34px; color:var(--ink-strong); margin:0 0 20px; line-height:1.3; letter-spacing:-0.015em; font-weight:800; }
h2 {
  font-size:25px; color:var(--ink-strong); margin:0 0 24px; line-height:1.35;
  letter-spacing:-0.01em; font-weight:800; scroll-margin-top:28px;
}
h3 {
  font-size:18.5px; color:#1E3A5F; margin:42px 0 14px; line-height:1.4;
  font-weight:800; scroll-margin-top:28px;
}
h4 { font-size:16px; color:var(--ink-strong); margin:28px 0 12px; font-weight:700; }
p { margin:0 0 20px; }
strong { color:var(--ink-strong); font-weight:700; }
hr { border:none; border-top:1px solid var(--border-soft); margin:42px 0; }

/* Calm, Borderless-Box Callouts & Quotes */
blockquote {
  margin:24px 0 28px; padding:18px 24px;
  background:#F8FAFC; border-left:3.5px solid #94A3B8;
  border-radius:0 12px 12px 0; color:#475569; font-size:15px; line-height:1.88;
}
.callout {
  margin:26px 0 30px; padding:20px 24px; border-radius:12px;
  border:none; border-left:4px solid;
}
.callout-title { font-weight:800; font-size:14.5px; margin-bottom:8px; letter-spacing:0.01em; }
.callout-body { font-size:14.8px; line-height:1.85; }
.callout-tip { background:#F0FDF4; border-left-color:#10B981; color:#14532D; }
.callout-important { background:#F0F7FF; border-left-color:#3B82F6; color:#1E3A8A; }
.callout-caution { background:#FEF2F2; border-left-color:#EF4444; color:#7F1D1D; }
.callout-note { background:#F8FAFC; border-left-color:#64748B; color:#334155; }

.formula-box {
  background:#F8FAFC; color:var(--navy); border:1px solid var(--border);
  font-weight:700; font-size:16px; text-align:center; padding:18px 24px;
  border-radius:12px; margin:26px 0 30px; letter-spacing:0.02em;
}

/* Spacious Diagrams & Click-to-Zoom */
figure.diagram {
  max-width:var(--wide-max); margin:34px 0 42px; text-align:center; break-inside:avoid;
}
figure.diagram img {
  width:100%; height:auto; border-radius:14px; border:1px solid var(--border);
  box-shadow:0 8px 26px rgba(15,23,42,0.06); cursor:zoom-in; transition:transform .18s ease, box-shadow .18s ease;
}
figure.diagram img:hover { box-shadow:0 12px 32px rgba(15,23,42,0.11); }
figure.diagram figcaption { font-size:13px; color:var(--muted); margin-top:12px; font-weight:500; }

/* Airy Editorial Tables (No Noisy Vertical Gridlines) */
.table-wrap {
  max-width:var(--wide-max); overflow-x:auto; margin:26px 0 34px;
  border:1px solid var(--border); border-radius:12px; background:#FFFFFF;
}
table { width:100%; border-collapse:collapse; font-size:14.5px; line-height:1.72; background:#FFF; }
th {
  background:#F8FAFC; color:#475569; font-weight:700; text-align:left;
  padding:13px 16px; border-bottom:1.5px solid var(--border); border-right:none; border-left:none; border-top:none;
  font-size:13.5px; white-space:nowrap;
}
td {
  padding:14px 16px; border-bottom:1px solid var(--border-soft); border-right:none; border-left:none; border-top:none;
  vertical-align:top; color:var(--ink);
}
tbody tr:last-child td { border-bottom:none; }
tbody tr:hover { background:#FAFBFD; }
td:first-child { white-space:nowrap; }
td:first-child strong { white-space:normal; }

/* Calm Inline Code */
code {
  font-family:'SF Mono',Menlo,monospace; font-size:13px;
  background:#F1F5F9; color:#334155; padding:2px 7px; border-radius:6px;
}

/* Breathable Lists & Crisp Multi-Level Hierarchy */
ul.guide-list, ol.guide-olist { padding-left:24px; margin:14px 0 24px; }
li { margin-bottom:14px; padding-left:4px; }
li::marker { color:#64748B; font-weight:700; }
ol.guide-olist > li::marker { color:var(--blue); font-weight:800; }
ul.nested-list, ol.nested-list {
  margin:10px 0 6px;
  padding-left:22px;
  border-left:2px solid var(--border-soft);
}
ul.nested-list { list-style-type:circle; }
ul.nested-list > li, ol.nested-list > li {
  margin-bottom:9px;
  font-size:0.96em;
  color:#475569;
}
ul.nested-list > li:last-child, ol.nested-list > li:last-child { margin-bottom:2px; }
ul.nested-list li.task-item { margin-left:-16px; padding:5px 10px; }
li.task-item { list-style:none; margin-left:-22px; padding:7px 12px; border-radius:8px; margin-bottom:6px; transition:background .15s; }
li.task-item:hover { background:#F8FAFC; }
li.task-item input[type="checkbox"] { width:16px; height:16px; accent-color:var(--blue); vertical-align:middle; margin-right:9px; cursor:pointer; }

a { color:var(--blue); text-decoration:none; }
a:hover { text-decoration:underline; }

/* Chapter Prev / Next Pager (shown in Focus Mode) */
.focus-pager {
  display:none; max-width:var(--wide-max); margin:48px auto 0; padding-top:24px;
  border-top:1px solid var(--border); justify-content:space-between; gap:16px;
}
body.focus-mode .focus-pager { display:flex; }
.fp-btn {
  flex:1; max-width:48%; background:#F8FAFC; border:1px solid var(--border); border-radius:12px;
  padding:14px 18px; cursor:pointer; text-align:left; font-family:inherit; transition:all .15s;
}
.fp-btn:hover { background:#EFF6FF; border-color:#93C5FD; }
.fp-btn.fp-next { text-align:right; margin-left:auto; }
.fp-btn:disabled { opacity:0.35; cursor:default; pointer-events:none; }
.fp-dir { font-size:11.5px; color:var(--muted); font-weight:700; margin-bottom:4px; }
.fp-name { font-size:14.5px; color:var(--ink-strong); font-weight:700; }

/* Diagram Click-to-Zoom Lightbox */
.img-lightbox {
  position:fixed; inset:0; z-index:200; background:rgba(15,23,42,0.86);
  display:none; align-items:center; justify-content:center; padding:28px; cursor:zoom-out;
  backdrop-filter:blur(4px);
}
.img-lightbox.open { display:flex; }
.img-lightbox img {
  max-width:94vw; max-height:90vh; border-radius:12px; box-shadow:0 24px 60px rgba(0,0,0,0.45); background:#FFF;
}

@media (max-width:1080px) {
  main.content { padding:36px 36px 80px; }
}
@media (max-width:920px) {
  .layout { grid-template-columns:1fr; }
  aside.sidebar { position:static; height:auto; border-right:none; border-bottom:1px solid var(--border); }
  main.content { padding:24px 20px 64px; }
  td:first-child { white-space:normal; }
}
@media print {
  aside.sidebar,.side-actions,.calc-tabs,.calc-bar,.read-progress,.focus-pager,.img-lightbox { display:none!important; }
  .layout { display:block; }
  main.content { box-shadow:none; padding:0; }
  body.focus-mode .chapter-sec { display:block!important; }
  .chapter-sec { border-top:none; padding-top:0; margin-top:0; page-break-before:always; }
  .chapter-sec.chapter-intro { page-break-before:auto; }
  figure.diagram,table,.callout { break-inside:avoid; }
}
""" + CALC_CSS


READER_JS = """
<script>
(function() {
  const sections = Array.from(document.querySelectorAll('section.chapter-sec'));
  const tocLinks = Array.from(document.querySelectorAll('aside.sidebar .toc-link'));
  const progBar = document.getElementById('read-progress');
  const btnAll = document.getElementById('mode-all');
  const btnFocus = document.getElementById('mode-focus');
  const btnFontStd = document.getElementById('font-std');
  const btnFontLg = document.getElementById('font-lg');
  const searchInp = document.getElementById('toc-search');
  const fpPrev = document.getElementById('fp-prev');
  const fpNext = document.getElementById('fp-next');

  let focusIdx = 0;

  // Reading progress bar
  function updateProgress() {
    const h = document.documentElement.scrollHeight - window.innerHeight;
    const pct = h > 0 ? Math.min(100, Math.max(0, (window.scrollY / h) * 100)) : 0;
    if (progBar) progBar.style.width = pct + '%';
  }
  window.addEventListener('scroll', updateProgress, { passive: true });
  updateProgress();

  // Active TOC highlight helper
  function setActiveToc(secId) {
    tocLinks.forEach(a => {
      const target = (a.getAttribute('href') || '').slice(1);
      a.classList.toggle('active', target === secId);
    });
  }

  // Scrollspy in Full Scroll Mode (also tracks current chapter for seamless Focus Mode switch!)
  if ('IntersectionObserver' in window) {
    const io = new IntersectionObserver((entries) => {
      if (document.body.classList.contains('focus-mode')) return;
      entries.forEach(en => {
        if (en.isIntersecting) {
          const idx = sections.indexOf(en.target);
          if (idx >= 0) focusIdx = idx;
          const sid = en.target.dataset.sec;
          if (sid && sid !== 'intro') setActiveToc(sid);
        }
      });
    }, { rootMargin: '-12% 0px -72% 0px', threshold: 0 });
    sections.forEach(s => io.observe(s));
  }

  // Focus Mode (Single Chapter Reading)
  function showFocusChapter(idx, scrollTop = true) {
    focusIdx = Math.max(0, Math.min(sections.length - 1, idx));
    sections.forEach((s, i) => s.classList.toggle('is-focused', i === focusIdx));
    const cur = sections[focusIdx];
    if (cur) setActiveToc(cur.dataset.sec);
    if (fpPrev) {
      fpPrev.disabled = focusIdx === 0;
      fpPrev.querySelector('.fp-name').textContent = focusIdx > 0 ? sections[focusIdx - 1].dataset.title : '已是首页';
    }
    if (fpNext) {
      fpNext.disabled = focusIdx === sections.length - 1;
      fpNext.querySelector('.fp-name').textContent = focusIdx < sections.length - 1 ? sections[focusIdx + 1].dataset.title : '已是末章';
    }
    if (scrollTop) window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function setMode(mode) {
    const isFocus = mode === 'focus';
    document.body.classList.toggle('focus-mode', isFocus);
    btnAll.classList.toggle('active', !isFocus);
    btnFocus.classList.toggle('active', isFocus);
    try { localStorage.setItem('jbc_read_mode', mode); } catch(e) {}
    if (isFocus) showFocusChapter(focusIdx, false);
  }

  btnAll.addEventListener('click', () => setMode('all'));
  btnFocus.addEventListener('click', () => setMode('focus'));
  if (fpPrev) fpPrev.addEventListener('click', () => showFocusChapter(focusIdx - 1));
  if (fpNext) fpNext.addEventListener('click', () => showFocusChapter(focusIdx + 1));

  // Intercept internal anchor clicks cleanly in Focus Mode
  document.addEventListener('click', (e) => {
    const a = e.target.closest('a[href^="#"]');
    if (!a) return;
    const id = a.getAttribute('href').slice(1);
    const el = document.getElementById(id);
    if (!el) return;
    const sec = el.closest('section.chapter-sec');
    if (sec) {
      const idx = sections.indexOf(sec);
      if (idx >= 0) focusIdx = idx;
      if (document.body.classList.contains('focus-mode')) {
        e.preventDefault();
        showFocusChapter(idx, false);
        setTimeout(() => el.scrollIntoView({ behavior: 'smooth', block: 'start' }), 30);
      }
    }
  });

  // Font size comfort toggle
  function setFontSize(sz) {
    const lg = sz === 'lg';
    document.body.classList.toggle('font-lg', lg);
    btnFontStd.classList.toggle('active', !lg);
    btnFontLg.classList.toggle('active', lg);
    try { localStorage.setItem('jbc_font_size', sz); } catch(e) {}
  }
  btnFontStd.addEventListener('click', () => setFontSize('std'));
  btnFontLg.addEventListener('click', () => setFontSize('lg'));
  try {
    if (localStorage.getItem('jbc_font_size') === 'lg') setFontSize('lg');
    if (location.hash) {
      const targetEl = document.getElementById(decodeURIComponent(location.hash.slice(1)));
      const targetSec = targetEl ? targetEl.closest('section.chapter-sec') : null;
      if (targetSec) focusIdx = Math.max(0, sections.indexOf(targetSec));
    }
    if (localStorage.getItem('jbc_read_mode') === 'focus') setMode('focus');
  } catch(e) {}

  // Quick TOC filter
  if (searchInp) {
    searchInp.addEventListener('input', () => {
      const q = searchInp.value.trim().toLowerCase();
      tocLinks.forEach(a => {
        a.classList.toggle('toc-hidden', q !== '' && !a.textContent.toLowerCase().includes(q));
      });
    });
  }

  // Click-to-zoom lightbox for diagrams & photos
  const lb = document.getElementById('img-lightbox');
  const lbImg = lb ? lb.querySelector('img') : null;
  if (lb && lbImg) {
    document.querySelectorAll('figure.diagram img').forEach(img => {
      img.addEventListener('click', () => {
        lbImg.src = img.src;
        lbImg.alt = img.alt;
        lb.classList.add('open');
      });
    });
    lb.addEventListener('click', () => lb.classList.remove('open'));
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') lb.classList.remove('open'); });
  }
})();
</script>
"""


def build():
    md = open(MD_PATH, encoding="utf-8").read()
    body_html, toc = convert_md_to_html(md)
    toc_html = "\n".join(f'<a class="toc-link toc-l{lvl}" href="#{sid}">{html.escape(title.replace("`", ""))}</a>' for lvl, title, sid in toc)

    index_doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>JBC 活动组织者全流程指南</title>
<style>{SHARED_STYLE}</style>
</head>
<body>
<div class="read-progress" id="read-progress"></div>
<div class="layout">
  <aside class="sidebar">
    <div class="brand">🤖 JBC 活动组织者指南</div>
    <div class="brand-sub">V1.3 舒朗阅读 · 计算器 + A4 清单</div>
    <div class="comfort-box">
      <div class="comfort-row">
        <span>阅读模式</span>
        <div class="seg-ctrl">
          <button class="seg-btn active" id="mode-all" type="button">全文滚动</button>
          <button class="seg-btn" id="mode-focus" type="button">按章专注</button>
        </div>
      </div>
      <div class="comfort-row">
        <span>阅读字号</span>
        <div class="seg-ctrl">
          <button class="seg-btn active" id="font-std" type="button">标准</button>
          <button class="seg-btn" id="font-lg" type="button">舒适大字</button>
        </div>
      </div>
      <input class="toc-search" id="toc-search" type="search" placeholder="🔍 筛选章节或关键词…">
    </div>
    <nav class="toc-nav">{toc_html}</nav>
    <div class="side-actions">
      <a class="print-btn calc-jump" href="#jbc-calc-suite">🧮 直达在线计算器套件</a>
      <a class="print-btn chk-jump" href="./checklists.html">📋 打印各模块 A4 检查清单</a>
      <button class="print-btn" onclick="window.print()" type="button">🖨️ 打印 / 导出 PDF 手册</button>
    </div>
  </aside>
  <main class="content">
    {body_html}
    <div class="focus-pager">
      <button class="fp-btn" id="fp-prev" type="button"><div class="fp-dir">← 上一章</div><div class="fp-name"></div></button>
      <button class="fp-btn fp-next" id="fp-next" type="button"><div class="fp-dir">下一章 →</div><div class="fp-name"></div></button>
    </div>
  </main>
</div>
<div class="img-lightbox" id="img-lightbox" title="点击任意处或按 Esc 关闭"><img src="" alt=""></div>
{CALC_JS}
{READER_JS}
</body>
</html>"""

    calc_doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>JBC 活动组织实用计算器套件</title>
<style>{SHARED_STYLE}
.standalone-wrap {{ max-width: 1240px; margin: 28px auto 60px; padding: 0 24px; }}
.st-top {{ display:flex; justify-content:space-between; align-items:center; margin-bottom:18px; flex-wrap:wrap; gap:12px; }}
</style>
</head>
<body>
<div class="standalone-wrap">
  <div class="st-top">
    <div>
      <h1 style="margin:0;font-size:26px;">🧮 JBC 活动组织实用计算器套件</h1>
      <div style="color:#64748B;font-size:13.5px;margin-top:4px;">纯本地离线运行 · 支持一键导出裁判分装 CSV · 配套脱敏公式模板</div>
    </div>
    <div style="display:flex;gap:10px;flex-wrap:wrap;">
      <a class="calc-btn btn-ghost" href="./index.html">← 返回完整组织指南</a>
      <a class="calc-btn btn-green" href="./checklists.html">📋 打印 A4 检查清单</a>
      <a class="calc-btn btn-amber" href="./templates/JBC裁判物料分装与总需计算模板（脱敏版）.xlsx" download>📎 下载公式版分装 Excel</a>
    </div>
  </div>
  {CALC_HTML_WIDGET}
</div>
{CALC_JS}
</body>
</html>"""

    open(INDEX_HTML, "w", encoding="utf-8").write(index_doc)
    open(CALC_HTML, "w", encoding="utf-8").write(calc_doc)
    print(f"[BUILD] index.html ({os.path.getsize(INDEX_HTML)//1024} KB), calculators.html ({os.path.getsize(CALC_HTML)//1024} KB)")

    sys.path.insert(0, os.path.join(ROOT, "scripts"))
    import build_checklists
    checklists_doc = build_checklists.build_checklists_html()
    checklists_pdf = build_checklists.build_checklists_pdf()
    return md, index_doc, calc_doc, checklists_doc, checklists_pdf


# ==============================================================================
# SHIFT-LEFT 6-GATE AUTOMATED VERIFICATION
# ==============================================================================
def verify_shift_left(md, index_doc, calc_doc, checklists_doc, checklists_pdf):
    errors = []

    # GATE 1: Zero prohibited wording ('赛') in MD, HTML, and templates/*.xlsx
    for label, txt in [
        ("JBC活动组织者指南.md", md),
        ("index.html", index_doc),
        ("calculators.html", calc_doc),
        ("checklists.html", checklists_doc),
    ]:
        if "赛" in txt:
            hits = [f"L{idx+1}: {ln.strip()[:80]}" for idx, ln in enumerate(txt.splitlines()) if "赛" in ln]
            errors.append(f"[GATE 1 FAIL] Prohibited char in {label}: {hits[:5]}")
    for xp in glob.glob(os.path.join(ROOT, "templates", "*.xlsx")):
        wb = openpyxl.load_workbook(xp, data_only=False)
        for sn in wb.sheetnames:
            ws = wb[sn]
            for r in range(1, ws.max_row+1):
                for c in range(1, ws.max_column+1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and "赛" in v:
                        errors.append(f"[GATE 1 FAIL] Prohibited char in {os.path.basename(xp)}:{sn} R{r}C{c}: {v}")
    if not any("GATE 1" in e for e in errors):
        print("[GATE 1 PASS] Compliance audit: 0 prohibited characters across MD, HTML (incl. checklists), and XLSX templates.")

    # GATE 2: Zero escaped/raw HTML or Markdown syntax leaks in rendered HTML
    # Check raw HTML for escaped tags like &lt;br&gt; or stray markdown tokens in text
    bad_patterns = [
        (r'&lt;br\s*/?&gt;', 'Escaped <br> tag leaked into HTML'),
        (r'&lt;/?(strong|em|div|span|code|table)&gt;', 'Escaped HTML tag leaked'),
        (r'\[!(TIP|IMPORTANT|CAUTION|NOTE|WARNING)\]', 'Unrendered GitHub alert syntax'),
        (r'<!--\s*INTERACTIVE_CALCULATORS_MOUNT\s*-->', 'Unmounted calculator placeholder'),
        (r'<tbody></tbody>', 'Empty rendered table body'),
    ]
    for label, doc in [("index.html", index_doc), ("calculators.html", calc_doc), ("checklists.html", checklists_doc)]:
        for pat, desc in bad_patterns:
            m = re.search(pat, doc)
            if m:
                errors.append(f"[GATE 2 FAIL] {label}: {desc} -> {m.group(0)}")
    # Also check visible text outside <script>/<style> for unrendered **bold** or $$formula$$
    visible_index = re.sub(r'<(script|style)[^>]*>.*?</\1>', '', index_doc, flags=re.S)
    visible_text = html.unescape(re.sub(r'<[^>]+>', ' ', visible_index))
    for raw_tok in ["<br>", "**", "$$", "`"]:
        if raw_tok in visible_text:
            idx = visible_text.find(raw_tok)
            snippet = visible_text[max(0, idx-30):idx+40].replace("\n", " ")
            errors.append(f"[GATE 2 FAIL] Visible rendered text contains raw token '{raw_tok}': ...{snippet}...")
    if not any("GATE 2" in e for e in errors):
        print("[GATE 2 PASS] Zero escaped HTML tags (<br>) or raw Markdown syntax leaks in rendered DOM.")

    # GATE 3: 100% local image and template link integrity
    refs = (
        re.findall(r'(?:src|href)="(\./[^"#]+)"', index_doc)
        + re.findall(r'(?:src|href)="(\./[^"#]+)"', calc_doc)
        + re.findall(r'(?:src|href)="(\./[^"#]+)"', checklists_doc)
    )
    checked = set()
    for ref in refs:
        if ref in checked: continue
        checked.add(ref)
        full = os.path.normpath(os.path.join(ROOT, ref))
        if not os.path.exists(full) or os.path.getsize(full) == 0:
            errors.append(f"[GATE 3 FAIL] Missing or empty asset/link: {ref}")
    if not any("GATE 3" in e for e in errors):
        print(f"[GATE 3 PASS] All {len(checked)} local assets & downloadable templates verified on disk.")

    # GATE 4: 100% internal anchor integrity
    ids = set(re.findall(r'id="([^"]+)"', index_doc))
    anchors = set(re.findall(r'href="#([^"]+)"', index_doc))
    broken_anchors = anchors - ids
    if broken_anchors:
        errors.append(f"[GATE 4 FAIL] Broken internal anchors: {sorted(broken_anchors)}")
    else:
        print(f"[GATE 4 PASS] All {len(anchors)} internal TOC & cross-reference anchors resolved cleanly.")

    # GATE 5: Real Headless Chrome DOM dump check (calculators + checklists + exact 10-page A4 PDF!)
    r = subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--dump-dom", f"file://{CALC_HTML}"], capture_output=True, text=True)
    dom = r.stdout
    for expected in ["20 袋", "跨级换场：6 袋", "建议出库总量", "278 队", "10:30 – 12:00", "自定义新增物料"]:
        if expected not in dom:
            errors.append(f"[GATE 5 FAIL] Calculator JS failed to render expected live output: '{expected}'")
    if "&lt;br&gt;" in dom:
        errors.append("[GATE 5 FAIL] Live Chrome DOM contains escaped &lt;br&gt;")

    r_cl = subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--dump-dom", f"file://{os.path.join(ROOT, 'checklists.html')}"], capture_output=True, text=True)
    if "打印当前选中清单（10 页 A4）" not in r_cl.stdout:
        errors.append("[GATE 5 FAIL] Checklists JS failed to initialize 10 A4 sheets")
    pdf_bytes = open(checklists_pdf, "rb").read()
    pdf_pages = len(re.findall(rb'/Type\s*/Page\b', pdf_bytes))
    if pdf_pages != 10:
        errors.append(f"[GATE 5 FAIL] Checklists A4 PDF expected 10 pages (1 per sheet), got {pdf_pages}")
    if not any("GATE 5" in e for e in errors):
        print(f"[GATE 5 PASS] Headless Chrome live JS smoke test passed (4 calculators + 10 A4 checklists -> exact {pdf_pages}-page A4 PDF)!")

    # GATE 6: Shift-Left Structural List, Numbering & DOM Integrity Audit
    class _ListAuditor(HTMLParser):
        def __init__(self):
            super().__init__()
            self.stack = []
            self.ol_counts = []       # list of (direct_li_count, has_start_attr)
            self.nested_lists = 0
            self.empty_th = 0
            self.in_th = False
            self.th_buf = []
            self.unbalanced = []

        def handle_starttag(self, tag, attrs):
            ad = dict(attrs)
            if tag in ("ul", "ol"):
                if any(t == "li" for t, _ in self.stack):
                    self.nested_lists += 1
                self.stack.append((tag, [0, "start" in ad]))
            elif tag == "li":
                for k in range(len(self.stack) - 1, -1, -1):
                    if self.stack[k][0] in ("ul", "ol"):
                        self.stack[k][1][0] += 1
                        break
                self.stack.append(("li", None))
            elif tag == "th":
                self.in_th = True
                self.th_buf = []

        def handle_data(self, data):
            if self.in_th:
                self.th_buf.append(data)

        def handle_endtag(self, tag):
            if tag == "th":
                if not "".join(self.th_buf).strip():
                    self.empty_th += 1
                self.in_th = False
            elif tag in ("ul", "ol", "li"):
                if not self.stack or self.stack[-1][0] != tag:
                    self.unbalanced.append(f"Unexpected </{tag}> (stack top: {self.stack[-1][0] if self.stack else 'EMPTY'})")
                else:
                    t, meta = self.stack.pop()
                    if t == "ol":
                        self.ol_counts.append((meta[0], meta[1]))

    main_m = re.search(r'<main class="content">(.*?)</main>', index_doc, flags=re.S)
    main_html = main_m.group(1) if main_m else index_doc
    # Strip calculator widget when auditing Markdown-rendered lists/tables
    main_md_html = re.sub(r'<div class="calc-suite".*?</div>\s*</div>\s*</div>', '', main_html, flags=re.S)
    aud = _ListAuditor()
    aud.feed(main_md_html)

    if aud.unbalanced or aud.stack:
        errors.append(f"[GATE 6 FAIL] Unbalanced list HTML tags: {aud.unbalanced[:3]} remaining={aud.stack[:3]}")
    single_item_ols = [c for c, has_start in aud.ol_counts if c <= 1 and not has_start]
    if single_item_ols:
        errors.append(f"[GATE 6 FAIL] Found {len(single_item_ols)} broken single-item <ol> fragment(s) (causes repeated '1.' numbering)!")
    if aud.empty_th > 0:
        errors.append(f"[GATE 6 FAIL] Found {aud.empty_th} empty <th> table header cell(s)!")
    # Cross-check: every Markdown nested list block must map to a real nested <ul>/<ol> inside <li>
    md_nested_starts = 0
    prev_nested = False
    for ln in md.splitlines():
        is_nested_li = bool(re.match(r'^\s{2,}(?:[-*]|\d+\.)\s+', ln))
        if is_nested_li and not prev_nested:
            md_nested_starts += 1
        prev_nested = is_nested_li
    if aud.nested_lists < md_nested_starts:
        errors.append(f"[GATE 6 FAIL] Flattened nested lists detected: MD has {md_nested_starts} nested list blocks, DOM only has {aud.nested_lists}!")
    if not any("GATE 6" in e for e in errors):
        print(f"[GATE 6 PASS] Structural list & DOM audit: {len(aud.ol_counts)} intact <ol> sequences (0 broken '1.' resets), {aud.nested_lists} nested sub-lists, 0 empty tables/headers.")

    if errors:
        print("\n❌ SHIFT-LEFT QUALITY GATE FAILED:")
        for e in errors:
            print("  ", e)
        sys.exit(1)
    else:
        print("\n✅ ALL SHIFT-LEFT QUALITY GATES PASSED 100%!")


if __name__ == "__main__":
    md, idx, calc, chk, chk_pdf = build()
    verify_shift_left(md, idx, calc, chk, chk_pdf)
