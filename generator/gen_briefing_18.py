# -*- coding: utf-8 -*-
"""
趋势与全天候配置简报 · 第18期
数据截至：2026年12月10日收盘（A股）／12月10日美东收盘（美股）
           12月9日融资余额（交易所口径）、12月9日ETF资金流向（iFinD）
基于 generator/gen_briefing_17.py 模板改写。
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE_DIR, "editions", "briefing-18.docx")

RED = RGBColor(0xC0, 0x00, 0x00)      # 上涨红
GREEN = RGBColor(0x00, 0x80, 0x00)    # 下跌绿
BLACK = RGBColor(0x00, 0x00, 0x00)
GRAY = RGBColor(0x59, 0x59, 0x59)


def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tcPr.append(shd)


def set_cell_text(cell, text, size=10.5, bold=False, color=None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    run.font.name = "宋体"
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")
    return run


def add_table(doc, headers, rows, col_widths=None, header_fill="D9E2F3",
              font_size=10.5, align_center_cols=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = Cm(w)
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_text(hdr[i], h, size=font_size, bold=True,
                      align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_shading(hdr[i], header_fill)
    for r in rows:
        cells = table.add_row().cells
        for i, val in enumerate(r):
            align = None
            if align_center_cols and i in align_center_cols:
                align = WD_ALIGN_PARAGRAPH.CENTER
            color = None
            if isinstance(val, tuple):
                text, color = val
            else:
                text = val
            set_cell_text(cells[i], text, size=font_size, color=color, align=align)
    doc.add_paragraph()
    return table


def para(doc, text, size=11, bold=False, color=None, align=None,
         space_before=0, space_after=6, indent_first_line=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    if indent_first_line:
        p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    run.font.name = "宋体"
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")
    return p


def heading(doc, text, level=1):
    h = doc.add_heading(level=level)
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4)
    run = h.add_run(text)
    run.font.size = Pt(14 if level == 1 else 12)
    run.font.bold = True
    run.font.color.rgb = BLACK
    run.font.name = "宋体"
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")
    return h


def bullet(doc, text, size=11, bold_prefix=None, color=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.5)
    if bold_prefix:
        r = p.add_run(bold_prefix)
        r.font.size = Pt(size)
        r.font.bold = True
        r.font.name = "宋体"
        rPr = r._element.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rPr.append(rf)
        rf.set(qn("w:eastAsia"), "宋体")
    r = p.add_run(text)
    r.font.size = Pt(size)
    if color is not None:
        r.font.color.rgb = color
    r.font.name = "宋体"
    rPr = r._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.append(rf)
    rf.set(qn("w:eastAsia"), "宋体")
    return p


def build():
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(11)
    style.paragraph_format.space_after = Pt(6)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")

    # ---------- 标题 ----------
    para(doc, "趋势与全天候配置简报 · 第18期", size=18, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    para(doc, "2026年12月11日 ｜ 数据截至2026年12月10日收盘（A股）／12月10日美东收盘（美股）；"
              "12月9日融资余额（交易所口径）、12月9日ETF资金流向（iFinD）",
         size=10, color=GRAY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    para(doc, "说明：本期只写变化与新增信号，不重复第17期完整背景。第17期基线：2026年12月9日收盘，上证指数3,635.07点，"
              "趋势系统信号防御，仓位建议0%–5%。事实、推断、未知严格分开；未核实处明确标注未知。",
         size=10.5, color=GRAY, space_after=2)
    para(doc, "核实更新：中央经济工作会议已于12月9–10日在北京举行（见第二节（四））；"
              "510050复权站上MA20天数计数更正（见第四节、第六节）。",
         size=10.5, color=GRAY, space_after=6)

    # ---------- 一、结论 ----------
    heading(doc, "一、结论", level=1)
    bullet(doc, "防御 0%–5% → 中性 10%–15%。回防御的四项触发全部解除：沪指3,652.71点守住3,600点；"
                "沪深300 4,016.95点仍低于MA20参考值4,101.27点但高于52周低3,958.14点；上涨占比83.66%、跌停1–6只；"
                "两市成交16,672.76亿高于1.5万亿。重回中性的三项条件全部成立（见第四节）。",
           bold_prefix="信号上调：")
    bullet(doc, "沪指+0.49%至3,652.71点，创业板+1.52%领涨，科创50盘中一度+6.8%后回落至+0.44%；"
                "成交放量至16,672.76亿（+17.26%）；上涨家数4,670只，占比83.66%；情绪温度65°（偏暖，修复未确认）。",
           bold_prefix="A股普涨修复：")
    bullet(doc, "2027年财政更加积极有效、货币适度宽松（降准降息、流动性充裕），"
                "扩大内需与“人工智能+”为重点方向，完善资本市场稳市机制。",
           bold_prefix="中央经济工作会议：")
    bullet(doc, "道指-3.13%、标普500 -2.91%、纳指-3.03%、费城半导体-4.69%，VIX 26.23（+26.53%）；"
                "11月CPI符合预期（同比+3.7%、核心+2.9%），但FOMC点阵图转鹰后市场计价1月加息概率约80%，"
                "叠加Nscale暂停Anthropic数据中心引发AI融资担忧；黄金现货-3.91%、白银-8.18%、比特币约-6.6%。",
           bold_prefix="美股大跌：")
    bullet(doc, "仅两只ETF站上MA60，沪深300仍低于MA20参考值4,101.27点，成交未连续两日高于1.7万亿。"
                "无变化计数清零。",
           bold_prefix="未上调至偏多：")

    # ---------- 二、事实 ----------
    heading(doc, "二、事实", level=1)
    heading(doc, "（一）A股指数（2026年12月10日收盘）", level=2)
    add_table(doc,
              ["指数", "收盘", "涨跌", "12月9日收盘", "MA20（12-10）"],
              [
                  ["上证指数", "3,652.71", ("+0.49%", RED), "3,635.07", "3,598.70"],
                  ["深证成指", "10,795.10", ("+1.20%", RED), "10,667.45", "10,672.17"],
                  ["沪深300", "4,016.95", ("+0.53%", RED), "3,995.85", "4,001.94"],
                  ["创业板指", "2,339.31", ("+1.52%", RED), "2,304.29", "2,341.33"],
                  ["科创50", "1,387.14", ("+0.44%", RED), "1,381.00", "1,302.16"],
                  ["中证500*", "约6,561.8", ("+1.04%*", RED), "6,494.16", "未核实"],
                  ["中证1000*", "约6,185.2", ("+1.13%*", RED), "6,115.92", "未核实"],
                  ["上证50", "2,822.84", ("-0.03%", GREEN), "2,823.69", "未核实"],
                  ["北证50", "823.76", ("+0.98%", RED), "815.79", "未核实"],
              ],
              col_widths=[3.0, 3.0, 2.2, 3.2, 3.2],
              align_center_cols={1, 2, 3, 4})
    para(doc, "*中证500／中证1000精确收盘点位未核实，为据跟踪ETF涨幅推算（510500 +1.04%、159629 +1.13%），见第六节。",
         size=10, color=GRAY, space_after=6)
    bullet(doc, "两市成交16,672.76亿（沪8,037.81亿＋深8,634.95亿），较12月9日14,218亿放量2,454.54亿（+17.26%）；"
                "沪深北三市合计1.68万亿（北交所115.03亿）。",
           bold_prefix="成交放量：")
    bullet(doc, "沪指高开3,646.83点，盘中低3,628.20点、高3,679.27点，收3,652.71点；"
                "科创50盘中最高1,475.04点（较前收+6.8%），午间涨幅+4.15%，收盘回落至+0.44%。",
           bold_prefix="日内：")
    bullet(doc, "沪指站上MA5／MA10／MA20（3,598.70），MA60 3,710.02仍在上方；深成站上MA20（10,672.17），MA60 11,698.68；"
                "沪深300站上MA20（4,001.94），MA10 4,042.22在上方；创业板2,339.31仍在MA20（2,341.33）之下，贴线，MA60 2,699.47；"
                "科创50站上MA20（1,302.16），MA60 1,373.99。",
           bold_prefix="均线：")

    heading(doc, "（二）市场情绪（2026年12月10日）", level=2)
    bullet(doc, "4,670涨／786跌／126平（xu81，沪深北5,582只），上涨占比83.66%；"
                "看盘宝全市场口径4,558涨／722跌，红盘率84.63%——口径差异，见第六节。",
           bold_prefix="涨跌家数：")
    bullet(doc, "61／1（看盘宝口径）；指股网口径59／1，xu81口径62／6——口径差异，见第六节。",
           bold_prefix="涨停／跌停：")
    bullet(doc, "33.7%（指股网，真实炸板30家）；看盘宝口径31.46%（炸板28家）。",
           bold_prefix="炸板率：")
    bullet(doc, "+2.82%（指股网；红盘率62.3%，大面率1.9%，昨日涨停53家）。",
           bold_prefix="昨日涨停溢价：")
    bullet(doc, "最高4板（西安饮食、会稽山）；连板14只（4板2只、3板4只、2板7只、首板48只）；"
                "连板晋级率24.5%（13/53，指股网）；1进2晋级率17.95%、2进3晋级率44.44%、3进4晋级率66.67%（看盘宝）。",
           bold_prefix="连板：")
    bullet(doc, "65°（怎么赚钱网／xu81综合评分65/100，偏暖，修复未确认；ashare复盘尚未发布，ashare口径温度未核实，见第六节）。"
                "指股网情绪强度分2/10（中性），环境分55（中性）。",
           bold_prefix="情绪温度：")
    bullet(doc, "证监会行业口径：文化艺术业+6.07%、餐饮业+6.02%、公共设施管理业+5.59%、家具制造业+4.99%、住宿业+4.80%领涨；"
                "石油和天然气开采业-1.48%、建筑安装业-0.63%领跌；煤炭+0.49%、保险+0.42%、货币金融服务+0.40%垫底；"
                "超大盘指数-0.20%。概念：海上丝路+3.96%、水产品+3.70%、摘帽概念+3.55%、海南自贸+2.85%、电子支付+2.75%。",
           bold_prefix="板块：")
    bullet(doc, "外交部宣布对法国等49国单方面免签延长至2028年12月31日；“中餐”于12月1日列入联合国教科文组织"
                "人类非物质文化遗产代表作名录；元旦假期临近，同程“元旦”“跨年”搜索热度月环比+284%；"
                "海南板块+2.26%，珠免集团涨停，中国中免+5.93%。",
           bold_prefix="催化：")
    bullet(doc, "沪市主力净流入约116.8亿（xu81）；半导体+94.9亿居首，通信设备+21.1亿、黑色家电+17.5亿；"
                "另一口径（悟道路）半导体+45.84亿、半导体设备+29.94亿、数字芯片设计+15.01亿。"
                "全市场主力合计未核实（见第六节）。沪深股通合计成交2,126.74亿，占两市总成交12.76%。",
           bold_prefix="主力资金：")
    bullet(doc, "2026年12月9日，T+1，交易所口径，同花顺数据中心与xu81一致：融资21,972.55亿（+18.73亿），"
                "两融22,278.65亿（+18.41亿），融券306.09亿（-0.33亿）；融资买入1,357.36亿；占A股流通市值2.49%；"
                "杠杆连续三个交易日小幅加仓，但仍低于12月3日的22,381亿。",
           bold_prefix="两融：")
    bullet(doc, "2026年12月9日，iFinD，经第一财经／格隆汇：整体净流入6.65亿，股票型+3.25亿，宽基型+19.64亿；"
                "前三：588080 +62.54亿、159922 +42.58亿、159952 +18.59亿。中国基金报口径：债券ETF +25.43亿，"
                "宽基+20.65亿，行业主题-18.02亿；科创50相关ETF单日净流入40.57亿，中证1000相关ETF净流出-40.18亿；"
                "银河证券口径全市场股票ETF（含跨境）净流出11.22亿——口径差异，见第六节。12月10日ETF资金流向（T+1）尚未发布（见第六节）。",
           bold_prefix="ETF资金流向：")
    bullet(doc, "Wind／界面新闻：18只半导体主题ETF合计成交976.5亿；中韩半导体ETF华泰柏瑞（513310）成交456.1亿，"
                "刷新11月30日创下的433.0亿历史纪录，换手率424.46%，溢价率8.55%，盘后基金公司再度发布高溢价风险提示；"
                "科创半导体ETF华夏（588170）成交265.24亿、科创半导体设备ETF华泰柏瑞（588710）成交66.03亿，"
                "均刷新单只ETF单日成交额历史纪录。12月18只半导体ETF中有17只为资金净流入，588170份额增加58.86亿份、"
                "159516份额增加43.86亿份。",
           bold_prefix="半导体ETF爆量：")
    bullet(doc, "早盘文旅消费领涨，午后半导体接棒；臻宝科技+20%、北方华创+4.24%、中微公司+3.97%；量子科技未能延续。",
           bold_prefix="盘面：")

    heading(doc, "（三）近期调整对照（以2026年11月27日为第1天）", level=2)
    bullet(doc, "12月10日为本轮修复的第10个交易日。沪指自12月9日3,635.07点回升至3,652.71点，连续两日收于3,600点上方；"
                "创业板自2,304.29点回升至2,339.31点，但仍在MA20之下；成交由12月9日的14,218亿放量至16,672.76亿。",
           bold_prefix="修复第10天：")
    bullet(doc, "沪深300 4,016.95点仍低于11月9日MA20参考值4,101.27点约2.06%，距52周低3,958.14点约+1.49%；"
                "五只宽基ETF中仅588000与510050（复权口径）站上MA60，修复尚未扩展至中期均线；"
                "科创50盘中+6.8%后回落至+0.44%，显示追高意愿与兑现压力并存。",
           bold_prefix="对照：")

    heading(doc, "（四）外围与宏观", level=2)
    bullet(doc, "2026年12月10日收盘：道指49,148.59点（-3.13%，-1,586.58点）、标普500 7,046.57点（-2.91%，-211.50点）、"
                "纳指23,334.34点（-3.03%，-729.04点）、纳指100 25,980.12点（-3.25%）、罗素2000 2,653.03点（-2.99%）、"
                "费城半导体8,794.94点（-4.69%）、VIX 26.23（+26.53%）。标普500成份股94%下跌，11个板块全部下跌；"
                "科技板块XLK -4.15%。",
           bold_prefix="美股：")
    bullet(doc, "FOMC 12月9日加息25bp至4.00%–4.25%后点阵图转鹰（2027年底利率中位值4.6%，9月为4.1%），"
                "市场计价1月加息概率约80%；Nscale暂停一座Anthropic相关AI数据中心，引发AI融资担忧；"
                "英伟达CEO黄仁勋在众议院情报委员会闭门作证。",
           bold_prefix="下跌驱动：")
    bullet(doc, "英伟达-5.46%至125.57美元；AMD -6.94%；应用材料-8.88%；台积电ADR -5.03%；"
                "博通+2.0%至322.66美元（上调2027财年AI芯片收入指引）；微软-3.49%、苹果-3.01%、谷歌-3.64%、"
                "亚马逊-2.91%、Meta -0.25%、特斯拉-0.38%。",
           bold_prefix="个股：")
    bullet(doc, "BLS，北京时间12月10日21:30公布：总体环比-0.1%、同比+3.7%；核心环比+0.2%、同比+2.9%"
                "（为2025年9月以来最强），均符合预期；能源-4.6%（汽油-8.6%）、食品+0.5%、居住+0.4%。"
                "10月同比数据因2025年政府停摆未发布。",
           bold_prefix="美国11月CPI：")
    bullet(doc, "美国10年期国债收益率约4.92%（4.911%–4.93%，口径略异）；美元指数约105.5（+1.0%左右），"
                "彭博美元指数创年内最大单日涨幅。",
           bold_prefix="美债与美元：")
    bullet(doc, "恒生指数22,424.43点（-0.08%），恒生科技3,549.10点（+0.74%）；日经225期货-2.64%（kabutowire）；"
                "富时100 -0.99%（10,869.79点），欧洲斯托克50 -1.49%（6,117.95点）。",
           bold_prefix="港股与亚太：")
    bullet(doc, "10年期国债收益率ChinaBond 1.5245%（12月9日1.5368%，12月8日1.5461%），历史新低；"
                "活跃券260016盘中最低1.5180%，最新成交1.5220%（-1.3bp）；30年期活跃券2600006 1.9410%（-1.65bp），跌破1.95%。"
                "2年期国债收益率12月10日值未核实（12月7日为1.1275%）。",
           bold_prefix="中国利率：")
    bullet(doc, "人民币中间价6.7053（较12月9日6.7081升值28基点；路透预测6.6665，实际偏弱约388点）。"
                "在岸即期12月9日收6.6723（路透）；12月10日在岸即期收盘值未单独核实；离岸纽约收6.6831（较周三纽约收盘-87点）。",
           bold_prefix="汇率：")
    bullet(doc, "12月10日开展2,445亿隔夜逆回购（利率1.25%），到期2,425亿，净投放20亿。",
           bold_prefix="央行：")
    bullet(doc, "黄金现货-3.91%至3,682.70美元（纽约收盘）；COMEX期金-2.54%至3,705.40美元；"
                "现货白银-8.18%至43.13美元；COMEX白银-5.83%至43.22美元；COMEX铜-2.66%至5.5070美元/磅；"
                "WTI约81.0美元（-1.1%左右，快照口径略异）；布伦特2月合约区间89.70–91.13美元（12月9日结算89.70美元，-1.16%）；"
                "比特币约47,000美元（-6.6%左右）。",
           bold_prefix="商品（2026-12-10）：")
    bullet(doc, "12月9–10日在北京举行，习近平发表重要讲话，部署2027年经济工作。政策取向：实施更加积极有效的财政政策"
                "（保持适当的财政赤字、债务规模和财政支出强度，加大对地方转移支付，兜牢基层“三保”底线）；"
                "实施适度宽松的货币政策（综合运用降准降息等多种货币政策工具，保持流动性充裕，引导金融机构加大对科技创新、"
                "“六张网”建设、民营和中小微企业、服务消费等领域的支持力度，保持人民币汇率在合理均衡水平上基本稳定）；"
                "培育和激发内需潜力（推动消费扩容提质，促进投资止跌回稳，优化消费品以旧换新政策，加快培育银发经济、体验消费、"
                "文旅康养、家政服务等消费增长点，加快推进“十五五”规划109项重大工程项目和“六张网”规划建设）；"
                "推动经济转型发展（因地制宜发展新质生产力，深入推进“人工智能+”行动，深入整治“内卷式”竞争，"
                "出台实施全国统一大市场建设“一个条例、三张清单”，构建房地产发展新模式，坚定不移控增量、分类施策去库存）；"
                "统筹发展和安全（扎实有序化解地方政府债务风险，完善资本市场稳市机制，促进资本市场平稳健康发展）；"
                "推进高水平对外开放；加强民生保障（适当提高城乡居民基础养老金和退休人员基本养老金，"
                "年底前向几类困难群众发放一次性生活补助）。具体量化目标尚未公布，见第六节。",
           bold_prefix="中央经济工作会议：")
    bullet(doc, "工行1,000亿、农行1,600亿、人保150亿定增获证监会批复；商务部、科技部就修订"
                "《中国禁止出口限制出口技术目录》征求意见（涉AI、生物医药、光伏40项技术）。",
           bold_prefix="其他：")

    # ---------- 三、全天候参考组合对照 ----------
    heading(doc, "三、全天候参考组合对照", level=1)
    para(doc, "公开全天候参考组合：股票30%／长期债券40%／中期债券15%／黄金7.5%／大宗商品7.5%。"
              "股票锚定沪深300，债券锚定中国国债，黄金与商品锚定国际期货报价。", size=10.5, color=GRAY, space_after=6)
    bullet(doc, "沪深300 4,016.95点（+0.53%），12月10日站上MA20（4,001.94），但仍低于11月9日MA20参考值4,101.27约2.06%；"
                "距52周低3,958.14约+1.49%。",
           bold_prefix="股票（沪深300）：")
    bullet(doc, "10年期国债收益率1.5245%（历史新低），30年期活跃券1.9410%（跌破1.95%）——收益率下行，债券价格上行方向。",
           bold_prefix="长期债券（中国国债）：")
    bullet(doc, "2年期国债收益率12月10日值未核实（12月7日为1.1275%）。",
           bold_prefix="中期债券：")
    bullet(doc, "现货-3.91%至3,682.70美元，单日大幅回调；COMEX期金-2.54%至3,705.40美元。",
           bold_prefix="黄金：")
    bullet(doc, "铜-2.66%、WTI约-1.1%、布伦特区间89.70–91.13美元，工业品与能源同步回落。",
           bold_prefix="大宗商品：")
    bullet(doc, "12月10日股票端修复、债券端收益率新低（价格上行）、黄金与商品端大幅回落——"
                "全天候组合内部轮动明显，股债对冲方向与黄金拖累并存。",
           bold_prefix="对照小结：")

    # ---------- 四、趋势系统与仓位 ----------
    heading(doc, "四、趋势系统与仓位", level=1)
    para(doc, "系统输出：信号由防御上调至中性，股票仓位（占总资产）10%–15%，参考权重30%为满配基准。"
              "本信号为规则系统输出，非个性化投资建议。", size=11, bold=True, space_after=6)
    add_table(doc,
              ["ETF", "收盘", "MA20偏离", "MA60偏离", "MA250偏离", "站上MA20"],
              [
                  ["510300", "4.093（+0.59%）", ("+0.47%", RED), ("-3.32%", GREEN), ("-11.50%", GREEN), "第1天"],
                  ["588000", "1.470（+0.48%）", ("+6.69%", RED), ("+1.27%", RED), ("-8.97%", GREEN), "第10天"],
                  ["510500", "6.600（+1.04%）", ("+3.78%", RED), ("-3.51%", GREEN), ("-15.68%", GREEN), "第10天"],
                  ["159629", "2.588（+1.13%）", ("+2.59%", RED), ("-7.01%", GREEN), ("-18.65%", GREEN), "第3天"],
                  ["510050（复权）", "2.944（+0.03%）", ("+0.96%", RED), ("+0.95%", RED), ("-2.51%", GREEN), "第10天"],
              ],
              col_widths=[3.4, 3.4, 2.4, 2.4, 2.4, 2.4],
              align_center_cols={1, 2, 3, 4, 5})
    para(doc, "*510050未复权收盘2.892元（+0.03%），未复权MA20 2.8977元（-0.20%）、MA60 2.9103元（-0.63%）、MA250 3.0182元（-4.18%）；"
              "复权口径（除息日2026-12-02后收盘价+0.052元，方法A）收盘2.944元、MA20 2.9160元、MA60 2.9163元、MA250 3.0197元。"
              "信号判定以复权口径为准。均线为Finnhub日K线自算（2025-11-27–2026-12-10，简单平均），"
              "12月9日值与第17期所载完全复现（误差0.0000）。均线绝对值（2026-12-10）：510300 MA20 4.0739、MA60 4.2336、MA250 4.6250；"
              "588000 MA20 1.3779、MA60 1.4516、MA250 1.6148；510500 MA20 6.3595、MA60 6.8398、MA250 7.8274；"
              "159629 MA20 2.5225、MA60 2.7830、MA250 3.1811；510050复权 MA20 2.9160、MA60 2.9163、MA250 3.0197"
              "（未复权 MA20 2.8977、MA60 2.9103、MA250 3.0182）。",
         size=10, color=GRAY, space_after=6)
    bullet(doc, "沪指、深成、沪深300、科创50均站上各自MA20（创业板2,339.31仍在MA20 2,341.33之下，贴线）。",
           bold_prefix="指数层面：")
    bullet(doc, "上涨占比83.66%，涨停61只、跌停1只（看盘宝口径）。",
           bold_prefix="广度：")
    bullet(doc, "16,672.76亿放量至1.67万亿，高于1.5万亿但未到1.7万亿。",
           bold_prefix="成交：")
    bullet(doc, "VIX 26.23（+26.53%），美股波动率环境恶化；A股内部波动率指标未单独核实。",
           bold_prefix="波动率：")
    para(doc, "更正：第17期所载510050“复权后连续第3天站上MA20”与方法A重算不符。按方法A重算，510050复权收盘自2026年11月27日起"
              "连续站上MA20，12月10日为第10天；第17期数值（复权收盘2.943元、复权MA20 2.9129元）本身无误，仅天数计数有误。"
              "信号结论不受影响。",
         size=11, bold=False, space_before=6)
    para(doc, "回防御触发（四项均未触发）：", size=11, bold=True, space_before=6)
    bullet(doc, "沪指收盘跌破3,600点——3,652.71点，未触发。")
    bullet(doc, "沪深300跌破MA20参考值4,101.27点且跌破52周低3,958.14点——4,016.95点低于参考值但高于52周低，未触发。")
    bullet(doc, "上涨占比低于50%且跌停多于20只——83.66%、跌停1–6只，未触发。")
    bullet(doc, "两市成交低于1.5万亿——16,672.76亿，未触发。")
    para(doc, "重回中性条件（三项全部成立）：", size=11, bold=True, space_before=6)
    bullet(doc, "上涨占比回升至50%上方且跌停少于20只——83.66%、跌停1–6只，成立。")
    bullet(doc, "五只宽基ETF中至少四只重新站上MA20——五只全部站上（510300为当日重新站上第1天，其余为第3–10天），成立。")
    bullet(doc, "沪指守住3,600点且成交缩回1.7万亿以下——3,652.71点、16,672.76亿，成立。")
    para(doc, "上调至偏多触发（三项均未成立）：", size=11, bold=True, space_before=6)
    bullet(doc, "五只宽基ETF中至少四只站上MA60——仅588000与510050（复权口径）站上，不成立。")
    bullet(doc, "沪深300站上MA20参考值4,101.27点——4,016.95点，不成立。")
    bullet(doc, "成交连续两日高于1.7万亿——12月9日14,218亿、12月10日16,672.76亿，不成立。")
    para(doc, "无变化计数：0（信号变化，清零）。", size=11, space_before=6)

    # ---------- 五、推断 ----------
    heading(doc, "五、推断", level=1)
    para(doc, "1. A股12月10日普涨修复由成交放量与政策预期共同驱动：中央经济工作会议定调2027年财政更加积极有效、货币适度宽松，"
              "配合免签延长与文旅催化，消费与半导体成为两条主线；但科创50盘中+6.8%后回落至+0.44%，"
              "半导体ETF溢价率8.55%且换手率424%，显示追高资金拥挤、筹码博弈激烈，修复未确认。",
         size=11, indent_first_line=True)
    para(doc, "2. 美股大跌的主因是FOMC点阵图转鹰（2027年底利率中位值4.6%）叠加AI融资担忧（Nscale暂停Anthropic数据中心），"
              "而非11月CPI本身（CPI符合预期）。市场计价1月加息概率约80%，美元与美债收益率同步上行，"
              "黄金、白银、比特币同步大跌——典型的“鹰派紧缩交易”，对A股的风险偏好传导需观察12月11日开盘。",
         size=11, indent_first_line=True)
    para(doc, "3. 信号上调至中性是规则触发，不是趋势反转确认：五只ETF中仅两只站上MA60，沪深300仍低于MA20参考值4,101.27点，"
              "创业板仍在MA20之下；若12月11日A股受外围拖累回落且成交再度跌破1.5万亿，信号可能重新回落至防御。",
         size=11, indent_first_line=True)
    para(doc, "4. 债券收益率创历史新低（10年期1.5245%）与股市修复并存，反映资金对宽松预期的定价先于基本面验证；"
              "若12月金融数据与经济数据不及预期，股债可能再度分化。",
         size=11, indent_first_line=True)

    # ---------- 六、未知 ----------
    heading(doc, "六、未知", level=1)
    para(doc, "1. 中证500／中证1000指数2026年12月10日精确收盘点位未核实（本期为据跟踪ETF涨幅推算："
              "中证500约6,561.8点、中证1000约6,185.2点）。", size=11, indent_first_line=True)
    para(doc, "2. ashare 2026年12月10日复盘页与资金页尚未发布（12月11日09:00核查时站内最后构建时间为12月9日，"
              "最近复盘为12月9日），ashare口径情绪温度与12月10日板块／主力／两融ashare口径未核实；"
              "本期情绪温度65°为怎么赚钱网／xu81口径。", size=11, indent_first_line=True)
    para(doc, "3. 全市场主力资金合计（12月10日）未核实；仅沪市主力净流入约116.8亿（xu81）与半导体等板块口径可查。",
         size=11, indent_first_line=True)
    para(doc, "4. 涨停／跌停家数口径差异：看盘宝61／1、指股网59／1、xu81 62／6；炸板率口径差异："
              "指股网33.7%（真实炸板30家）、看盘宝31.46%（炸板28家）。", size=11, indent_first_line=True)
    para(doc, "5. ETF资金流向口径差异：iFinD整体+6.65亿（12月9日）vs银河证券全市场股票ETF（含跨境）净流出11.22亿（12月9日）；"
              "12月10日ETF资金流向（T+1）尚未发布。", size=11, indent_first_line=True)
    para(doc, "6. 美元指数、WTI、比特币精确收盘值未核实（快照口径冲突：美元指数约105.5、WTI约81.0–81.5美元、比特币约47,000美元）；"
              "在岸人民币即期12月10日收盘值未单独核实；美国10年期国债收益率精确值未核实（4.911%–4.93%区间）；"
              "中国2年期国债收益率12月10日值未核实。", size=11, indent_first_line=True)
    para(doc, "7. 中央经济工作会议部署细节：通稿已摘录主要政策取向（见第二节（四）），具体量化目标（如2027年GDP目标、赤字率）"
              "尚未公布，待后续官方披露。", size=11, indent_first_line=True)
    para(doc, "8. 510050分红官方来源（华夏基金公告／巨潮）仍未取得；复权方法A（除息日后收盘价+0.052元）为自算口径，待官方公告核对。",
         size=11, indent_first_line=True)
    para(doc, "9. 申万一级行业涨跌幅（12月10日）未单独核实；本期板块数据为证监会行业口径。",
         size=11, indent_first_line=True)
    para(doc, "10. A股内部波动率指标（12月10日）未单独核实。", size=11, indent_first_line=True)

    # ---------- 七、本周关注 ----------
    heading(doc, "七、本周关注", level=1)
    bullet(doc, "11月金融数据（社融、信贷）与11月经济数据公布（待公布）；12月LPR报价12月22日。")
    bullet(doc, "美联储1月议息会议（2027年1月26–27日），市场计价1月加息概率约80%；"
                "Nscale／Anthropic数据中心事件与英伟达作证后续。")
    bullet(doc, "A股：成交能否连续站稳1.7万亿、沪深300能否收复MA20参考值4,101.27点、创业板能否站上MA20（2,341.33点）；"
                "半导体ETF高溢价（513310溢价率8.55%）风险提示后续。")
    bullet(doc, "中央经济工作会议部署细节与后续政策文件；工行、农行、人保定增批复后的发行安排。")

    # ---------- 八、数据来源 ----------
    heading(doc, "八、数据来源", level=1)
    bullet(doc, "指数与成交：新浪财经／金融投资报、xu81、看盘宝、指股网、怎么赚钱网（交叉核对）", size=10.5)
    bullet(doc, "情绪与资金：xu81、看盘宝、指股网、怎么赚钱网、同花顺数据中心（两融，交易所口径）、"
                "iFinD（ETF资金流向，经第一财经／格隆汇／中国基金报）", size=10.5)
    bullet(doc, "ETF均线：Finnhub日K线自算（2025-11-27–2026-12-10，简单平均；510050方法A复权）", size=10.5)
    bullet(doc, "美股与宏观：BLS（11月CPI）、美联储（FOMC点阵图）、Finnhub、路透、ChinaBond、"
                "新华社／第一财经（中央经济工作会议通稿）", size=10.5)
    bullet(doc, "汇率与利率：央行（中间价、公开市场操作）、路透、ChinaBond", size=10.5)
    bullet(doc, "商品：COMEX、纽约现货金银、WTI／布伦特期货", size=10.5)
    para(doc, "本简报为规则系统输出与公开数据整理，非个性化投资建议。事实、推断、未知严格分开；未核实处已标注未知。",
         size=10.5, color=GRAY, space_before=6)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT)
    print("saved:", OUT)
if __name__ == "__main__":
    build()
