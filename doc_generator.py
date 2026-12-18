# -*- coding: utf-8 -*-
"""
doc_generator.py
負責地政報表 Word 文件 (.docx) 產製與即時文字預覽邏輯
包含三個範本：
1. 地政規費退還申請書 (14 欄標準表格)
2. 改期複丈簽呈 (標準公文簽呈 ss0005)
3. 南投縣草屯地政事務所溢繳地政規費退還簽辦單 (10 欄標準表格)
"""
import os
import sys
import docx
from docx import Document
from docx.shared import Pt, Inches, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

def num_to_chinese_currency(num_val):
    """將金額數字轉換為大寫中文金額（例如：4000 -> 肆仟元整）"""
    try:
        n = int(str(num_val).replace(',', '').strip())
    except:
        return ""
    if n == 0:
        return "零元整"
    digits = ["零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"]
    radices = ["", "拾", "佰", "仟"]
    s = str(n)
    l = len(s)
    res = ""
    zero = False
    for i, ch in enumerate(s):
        d = int(ch)
        pos = l - i - 1
        if d == 0:
            zero = True
        else:
            if zero:
                res += "零"
                zero = False
            res += digits[d] + radices[pos % 4]
        if pos == 4 and d != 0:
            res += "萬"
    return res + "元整"

def set_cell_font(cell, font_name="標楷體", size_pt=9.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
                  space_before_pt=1.0, space_after_pt=1.0, line_spacing=1.12):
    """設定儲存格中段落的字型、大小、粗體與對齊"""
    for p in cell.paragraphs:
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before_pt)
        p.paragraph_format.space_after = Pt(space_after_pt)
        p.paragraph_format.line_spacing = line_spacing
        for r in p.runs:
            r.font.name = font_name
            r.font.size = Pt(size_pt)
            r.bold = bold
            r._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

def set_cell_margins(cell, top=60, bottom=60, left=80, right=80):
    """設定儲存格內距 (twips: 1 pt = 20 twips)"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color="000000", sz="4", val="single"):
    """為表格設定全邊框"""
    tblPr = table._tbl.tblPr
    borders_xml = f"""
    <w:tblBorders {nsdecls('w')}>
      <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
      <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
      <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
      <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
      <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
      <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
    </w:tblBorders>
    """
    tblPr.append(parse_xml(borders_xml))

def set_table_transparent(table):
    """為表格設定透明無框線（保留對齊與空白陳核位置）"""
    tblPr = table._tbl.tblPr
    borders_xml = f"""
    <w:tblBorders {nsdecls('w')}>
      <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
    </w:tblBorders>
    """
    for child in list(tblPr):
        if child.tag.endswith('tblBorders'):
            tblPr.remove(child)
    tblPr.append(parse_xml(borders_xml))

def box_char(checked):
    """回傳核取符號 ☑ 或 □"""
    return "☑" if checked else "□"

def format_fee_item(chk, name, val_str, pad_name_len=5, blank_spaces="          "):
    """格式化溢繳退還種類單一項目，確保各行垂直精確對齊且絕不跨行折行"""
    box = "■" if chk else "□"
    pad_chars = pad_name_len - len(name)
    h = box + name + ("　" * pad_chars)
    if chk and val_str and str(val_str).strip() != '0':
        val_clean = str(val_str).strip()
        rem = 8 - len(val_clean)
        if rem < 1:
            rem = 1
        return h + "　" + val_clean + (" " * rem) + "元"
    else:
        return h + blank_spaces + "元"


# ==============================================================================
# 1. 地政規費退還申請書 (嚴格 14 欄表格版面)
# ==============================================================================
def preview_fee_refund_text(d):
    """產生退費申請書文字預覽"""
    lines = []
    lines.append("【地政規費退還申請書】".center(64))
    lines.append("=" * 68)
    lines.append(f"受文機關：{d.get('target_agency', '南投縣草屯地政事務所')}")
    lines.append(f"申請日期：中華民國 {d.get('apply_year','')} 年 {d.get('apply_month','')} 月 {d.get('apply_day','')} 日")
    ref_tot = d.get('total_refund', '').strip()
    ref_tot_str = f"新臺幣 {ref_tot} 元整" if ref_tot else "新臺幣            元整"
    lines.append(f"申請退費金額：總計{ref_tot_str}")
    
    reasons = []
    reasons.append(f"{box_char(d.get('reason_reject', False))} 案件駁回")
    reasons.append(f"{box_char(d.get('reason_withdraw', False))} 案件撤回")
    if d.get('reason_other'):
        reasons.append(f"☑ 其他依法令應予退還({d.get('reason_other_desc','')})")
    else:
        reasons.append("□ 其他依法令應予退還")
    lines.append(f"申請退費原因：{'    '.join(reasons)}")
    lines.append("-" * 68)
    
    c1 = box_char(d.get('case_type_soil', False))
    c2 = box_char(d.get('case_type_build', False))
    sy = d.get('case_rec_y', '').strip() if d.get('case_type_soil', False) else ''
    sm = d.get('case_rec_m', '').strip() if d.get('case_type_soil', False) else ''
    sd = d.get('case_rec_d', '').strip() if d.get('case_type_soil', False) else ''
    sno = d.get('case_no_soil', '').strip() if d.get('case_type_soil', False) else ''
    
    by = d.get('case_rec_y2', '').strip() if d.get('case_type_build', False) else ''
    bm = d.get('case_rec_m2', '').strip() if d.get('case_type_build', False) else ''
    bd = d.get('case_rec_d2', '').strip() if d.get('case_type_build', False) else ''
    bno = d.get('case_no_build', '').strip() if d.get('case_type_build', False) else ''
    
    lines.append(f"原申請案號：{c1} {sy} 年 {sm} 月 {sd} 日草土字第 {sno} 號")
    lines.append(f"            {c2} {by} 年 {bm} 月 {bd} 日草建字第 {bno} 號")
    
    d_rej = box_char(d.get('has_reject_date', False))
    d_sur = box_char(d.get('has_survey_date', False))
    ry = d.get('reject_y', '').strip() if d.get('has_reject_date', False) else ''
    rm = d.get('reject_m', '').strip() if d.get('has_reject_date', False) else ''
    rd = d.get('reject_d', '').strip() if d.get('has_reject_date', False) else ''
    uy = d.get('survey_y', '').strip() if d.get('has_survey_date', False) else ''
    um = d.get('survey_m', '').strip() if d.get('has_survey_date', False) else ''
    ud = d.get('survey_d', '').strip() if d.get('has_survey_date', False) else ''
    lines.append(f"            {d_rej} 駁（撤）回日期：{ry} 年 {rm} 月 {rd} 日")
    lines.append(f"            {d_sur} 已現場施測日期：{uy} 年 {um} 月 {ud} 日")
    lines.append("-" * 68)
    
    fee_items = [
        ('reg_fee', '登記費'), ('land_survey_fee', '土地複丈費'), ('supply_fee', '供應費（土地界標)'),
        ('cert_fee', '書狀費'), ('build_survey_fee', '建物測量費'), ('fine_fee', '罰鍰'), ('other_fee', '其他')
    ]
    f_parts = []
    for k, name in fee_items:
        v = d.get(k, '')
        has = bool(v and str(v) != '0')
        f_parts.append(f"{box_char(has)} {name} {v if has else ''}元")
    lines.append("退還種類：\n  " + "  ".join(f_parts[:3]) + "\n  " + "  ".join(f_parts[3:6]) + "\n  " + f_parts[6])
    lines.append("-" * 68)
    
    pay_cash = box_char(d.get('pay_cash', False))
    pay_check = box_char(d.get('pay_check', False))
    check_mail = box_char(d.get('check_mail', False))
    check_self = box_char(d.get('check_self', False))
    lines.append(f"退還方式：{pay_cash} 領取現金    {pay_check} 領取支票（{check_mail} 郵寄自行檢附回郵信封   {check_self} 親自領取）")
    
    doc_rec = box_char(d.get('doc_receipt', False))
    doc_id = box_char(d.get('doc_idcard', False))
    doc_oth = box_char(d.get('doc_other', False))
    rec_count_str = d.get('receipt_count', '').strip() or ' '
    idcard_count_str = d.get('idcard_count', '').strip() or ' '
    lines.append(f"附繳證件：{doc_rec} 收據第一聯正本，計 {rec_count_str} 張    {doc_oth} 其他    {doc_id} 申請人身分證明文件 {idcard_count_str} 張")
    lines.append("-" * 68)
    
    lines.append("申請人（繳款人）明細：")
    lines.append(f"  [申請人] 姓名：{d.get('app_name','')}   身分證：{d.get('app_id','')}   電話：{d.get('app_tel','')}")
    lines.append(f"           住址：{d.get('app_addr','')}")
    if d.get('agent_name'):
        lines.append(f"  [代理人] 姓名：{d.get('agent_name','')}   身分證：{d.get('agent_id','')}   電話：{d.get('agent_tel','')}")
        lines.append(f"           住址：{d.get('agent_addr','')}")
    del_agree = d.get('delegate_agree', '')
    if del_agree is True or del_agree in ('agree', 'True', 'true'):
        c_agree = "☑"
        c_disagree = "□"
    elif del_agree is False or del_agree in ('disagree', 'False', 'false'):
        c_agree = "□"
        c_disagree = "☑"
    else:
        c_agree = "□"
        c_disagree = "□"
    agent_p = f" {d.get('agent_name','').strip()} " if d.get('agent_name','').strip() else "（空格填寫空間）"
    lines.append(f"  [委任關係] 本案委任{agent_p}代理，{c_agree} 並同意  {c_disagree} 但不同意  以代理人為受領人。")
    lines.append("-" * 68)
    lines.append(f"說明：\n{d.get('desc_text','')}")
    lines.append("-" * 68)
    lines.append(f"核定退還規費總額：{ref_tot_str}")
    lines.append("-" * 68)
    lines.append("簽核會辦欄：承辦人  |  課長  |  會辦人員  |  核定  |  退費人員")
    lines.append("=" * 68)
    return "\n".join(lines)

def generate_fee_refund_doc(d, output_path):
    """產生標準 16 欄表格版面【地政規費退還申請書】（填滿 A4 紙張、基礎字體 12、重點字體 14，簽核 5 格均等分配欄寬）"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(10)
    sec.bottom_margin = Mm(10)
    sec.left_margin = Mm(12)
    sec.right_margin = Mm(12)

    table = doc.add_table(rows=17, cols=16)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # 16 欄網格精確寬度 (dxa)，總計 10410 dxa = 520.5 pt = 7.23 吋，簽核 5 格各 2082 dxa (104.1 pt) 均等分配
    col_dxas = [1584, 498, 654, 576, 852, 660, 475, 475, 475, 475, 475, 475, 657, 63, 792, 1227]
    tblGrid = table._tbl.tblGrid
    tblGrid.clear()
    for w in col_dxas:
        tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w}"/>'))

    # Row 0: 標題
    table.cell(0, 0).merge(table.cell(0, 15)).text = "地政規費退還申請書"

    # Row 1: 受文機關 & 申請日期
    table.cell(1, 0).text = "受文機關"
    table.cell(1, 1).merge(table.cell(1, 7)).text = d.get('target_agency', '南投縣草屯地政事務所')
    table.cell(1, 8).merge(table.cell(1, 10)).text = "申請日期"
    app_date_str = f"　　年　 　月　 　日"
    if d.get('apply_year'):
        app_date_str = f"{d.get('apply_year')} 年 {d.get('apply_month')} 月 {d.get('apply_day')} 日"
    table.cell(1, 11).merge(table.cell(1, 15)).text = app_date_str

    # Row 2: 申請退費金額 (重點字體 14 粗體置中)
    table.cell(2, 0).text = "申請退費金額"
    ref_tot = d.get('total_refund', '').strip()
    refund_disp = f"  {ref_tot}  " if ref_tot else "            "
    table.cell(2, 1).merge(table.cell(2, 15)).text = f"總計新臺幣{refund_disp}元整"

    # Row 3: 申請退費原因
    table.cell(3, 0).text = "申請退費原因"
    c_rej = box_char(d.get('reason_reject', False))
    c_wit = box_char(d.get('reason_withdraw', False))
    c_oth = box_char(d.get('reason_other', False))
    oth_desc = f" ({d.get('reason_other_desc','')})" if d.get('reason_other') else ""
    table.cell(3, 1).merge(table.cell(3, 15)).text = f"{c_rej} 案件駁回    {c_wit} 案件撤回    {c_oth} 其他依法令應予退還{oth_desc}"

    # Row 4: 原申請案號
    table.cell(4, 0).text = "原申請案號"
    c_soil = box_char(d.get('case_type_soil', False))
    c_build = box_char(d.get('case_type_build', False))
    
    if d.get('case_type_soil', False):
        sy = d.get('case_rec_y', '').strip() or '    '
        sm = d.get('case_rec_m', '').strip() or '  '
        sd = d.get('case_rec_d', '').strip() or '  '
        sno = d.get('case_no_soil', '').strip() or '        '
    else:
        sy, sm, sd, sno = '    ', '  ', '  ', '        '

    if d.get('case_type_build', False):
        by = d.get('case_rec_y2', '').strip() or '    '
        bm = d.get('case_rec_m2', '').strip() or '  '
        bd = d.get('case_rec_d2', '').strip() or '  '
        bno = d.get('case_no_build', '').strip() or '        '
    else:
        by, bm, bd, bno = '    ', '  ', '  ', '        '

    t_case = f"{c_soil} {sy} 年 {sm} 月 {sd} 日草土字第 {sno} 號\n"
    t_case += f"{c_build} {by} 年 {bm} 月 {bd} 日草建字第 {bno} 號"
    table.cell(4, 1).merge(table.cell(4, 8)).text = t_case

    c_rejd = box_char(d.get('has_reject_date', False))
    if d.get('has_reject_date', False):
        ry = d.get('reject_y', '').strip() or '   '
        rm = d.get('reject_m', '').strip() or '  '
        rd = d.get('reject_d', '').strip() or '  '
    else:
        ry, rm, rd = '   ', '  ', '  '
    t_rejd = f"{c_rejd} 駁（撤）回日期：\n{ry} 年 {rm} 月 {rd} 日"
    table.cell(4, 9).merge(table.cell(4, 13)).text = t_rejd

    c_surd = box_char(d.get('has_survey_date', False))
    if d.get('has_survey_date', False):
        uy = d.get('survey_y', '').strip() or '   '
        um = d.get('survey_m', '').strip() or '  '
        ud = d.get('survey_d', '').strip() or '  '
    else:
        uy, um, ud = '   ', '  ', '  '
    t_surd = f"{c_surd} 已現場施測日期：\n{uy} 年 {um} 月 {ud} 日"
    table.cell(4, 14).merge(table.cell(4, 15)).text = t_surd

    # Row 5: 退還種類
    table.cell(5, 0).text = "退還種類"
    fee_items = [
        ('reg_fee', '登記費'), ('land_survey_fee', '土地複丈費'), ('supply_fee', '供應費（土地界標)'),
        ('cert_fee', '書狀費'), ('build_survey_fee', '建物測量費'), ('fine_fee', '罰鍰'), ('other_fee', '其他')
    ]
    parts = []
    for k, name in fee_items:
        v = d.get(k, '')
        has = bool(v and str(v) != '0')
        parts.append(f"{box_char(has)} {name} {v if has else '    '} 元")
    t_fee = "    ".join(parts[:3]) + "\n" + "   ".join(parts[3:6]) + "   " + parts[6]
    table.cell(5, 1).merge(table.cell(5, 15)).text = t_fee

    # Row 6: 退還方式
    table.cell(6, 0).text = "退還方式"
    p_cash = box_char(d.get('pay_cash', False))
    p_chk = box_char(d.get('pay_check', False))
    p_mail = box_char(d.get('check_mail', False))
    p_self = box_char(d.get('check_self', False))
    table.cell(6, 1).merge(table.cell(6, 15)).text = f"{p_cash} 領取現金    {p_chk} 領取支票：{p_mail} 郵寄（自行檢附回郵信封）    {p_self} 親自領取"

    # Row 7: 附繳證件
    table.cell(7, 0).text = "附繳證件"
    d_rec = box_char(d.get('doc_receipt', False))
    d_id = box_char(d.get('doc_idcard', False))
    d_ot = box_char(d.get('doc_other', False))
    rec_count = d.get('receipt_count', '').strip() or '   '
    id_count = d.get('idcard_count', '').strip() or '   '
    table.cell(7, 1).merge(table.cell(7, 15)).text = (
        f"{d_rec} 收據第一聯正本，計 {rec_count} 張    "
        f"{d_ot} 其他    "
        f"{d_id} 申請人身分證明文件 {id_count} 張"
    )

    # Row 8: 申請人（繳款人） 標題列
    table.cell(8, 0).text = "申請人\n（繳款人）"
    table.cell(8, 1).merge(table.cell(8, 3)).text = "姓名"
    table.cell(8, 4).merge(table.cell(8, 5)).text = "身分證字號"
    table.cell(8, 6).merge(table.cell(8, 11)).text = "住址"
    table.cell(8, 12).merge(table.cell(8, 14)).text = "聯絡電話"
    table.cell(8, 15).text = "簽章"

    # Row 9: 申請人資料列
    table.cell(9, 0).text = "申請人"
    table.cell(9, 1).merge(table.cell(9, 3)).text = d.get('app_name', '')
    table.cell(9, 4).merge(table.cell(9, 5)).text = d.get('app_id', '')
    table.cell(9, 6).merge(table.cell(9, 11)).text = d.get('app_addr', '')
    table.cell(9, 12).merge(table.cell(9, 14)).text = d.get('app_tel', '')
    table.cell(9, 15).text = ""

    # Row 10: 代理人資料列
    table.cell(10, 0).text = "代理人"
    table.cell(10, 1).merge(table.cell(10, 3)).text = d.get('agent_name', '')
    table.cell(10, 4).merge(table.cell(10, 5)).text = d.get('agent_id', '')
    table.cell(10, 6).merge(table.cell(10, 11)).text = d.get('agent_addr', '')
    table.cell(10, 12).merge(table.cell(10, 14)).text = d.get('agent_tel', '')
    table.cell(10, 15).text = ""

    # Row 11: 委任關係 & 領訖人簽章
    table.cell(11, 0).text = "委任關係"
    del_agree = d.get('delegate_agree', '')
    if del_agree is True or del_agree in ('agree', 'True', 'true'):
        c_agree = "☑"
        c_disagree = "□"
    elif del_agree is False or del_agree in ('disagree', 'False', 'false'):
        c_agree = "□"
        c_disagree = "☑"
    else:
        c_agree = "□"
        c_disagree = "□"

    agent_name = d.get('agent_name', '').strip()
    agent_disp = f"  {agent_name}  " if agent_name else "                "
    t_del = (
        f"本案委任{agent_disp}代理，\n"
        f"{c_agree} 並同意    {c_disagree} 但不同意\n"
        f"以代理人為受領人。\n\n"
        f"申請人簽章："
    )
    table.cell(11, 1).merge(table.cell(11, 6)).text = t_del

    table.cell(11, 7).merge(table.cell(11, 9)).text = "領訖人\n簽章"
    t_rec = f"茲收到退還地政規費現金\n新臺幣{refund_disp}元整無訛。\n\n具領人:\n中華民國      年    月   日"
    table.cell(11, 10).merge(table.cell(11, 15)).text = t_rec

    # Row 12: 備註
    table.cell(12, 0).text = "備註"
    table.cell(12, 1).merge(table.cell(12, 15)).text = (
        "退費方式1.申請人(即收據上之繳款人)親自持身分證、印章及收據正本，填具本退費申請書向本所4號收費櫃檯辦理。\n"
        "退費方式2.申請人(即收據上之繳款人)委託他人辦理時，請填具本退費申請書，受託人持雙方（委託人及受託人）身分證、印章及收據正本向本所4號收費櫃檯辦理。"
    )

    # Row 13: 說明
    table.cell(13, 0).text = "說明"
    table.cell(13, 1).merge(table.cell(13, 15)).text = d.get('desc_text', '')

    # Row 14: 核定退還規費總額 (重點字體 14 粗體置中)
    table.cell(14, 0).merge(table.cell(14, 2)).text = "核定退還規費總額"
    table.cell(14, 3).merge(table.cell(14, 15)).text = f"新臺幣{refund_disp}元整"

    # Row 15: 簽核標題列 (5 格均等分配欄寬：2082 dxa / 104.1 pt)
    table.cell(15, 0).merge(table.cell(15, 1)).text = "承辦人"
    table.cell(15, 2).merge(table.cell(15, 4)).text = "課長"
    table.cell(15, 5).merge(table.cell(15, 8)).text = "會辦人員"
    table.cell(15, 9).merge(table.cell(15, 12)).text = "核定"
    table.cell(15, 13).merge(table.cell(15, 15)).text = "退費人員"

    # Row 16: 簽核蓋章區 (5 格均等分配欄寬：2082 dxa / 104.1 pt)
    table.cell(16, 0).merge(table.cell(16, 1)).text = ""
    table.cell(16, 2).merge(table.cell(16, 4)).text = ""
    table.cell(16, 5).merge(table.cell(16, 8)).text = ""
    table.cell(16, 9).merge(table.cell(16, 12)).text = ""
    table.cell(16, 13).merge(table.cell(16, 15)).text = ""

    # 明確設定各列各儲存格之 tcW 寬度，確保 Word 排版精確均等
    row_widths = {
        0: [(0, 10410)],
        1: [(0, 1584), (1, 4190), (8, 1425), (11, 3211)],
        2: [(0, 1584), (1, 8826)],
        3: [(0, 1584), (1, 8826)],
        4: [(0, 1584), (1, 4665), (9, 2145), (14, 2016)],
        5: [(0, 1584), (1, 8826)],
        6: [(0, 1584), (1, 8826)],
        7: [(0, 1584), (1, 8826)],
        8: [(0, 1584), (1, 1728), (4, 1512), (6, 2850), (12, 1512), (15, 1227)],
        9: [(0, 1584), (1, 1728), (4, 1512), (6, 2850), (12, 1512), (15, 1227)],
        10: [(0, 1584), (1, 1728), (4, 1512), (6, 2850), (12, 1512), (15, 1227)],
        11: [(0, 1584), (1, 3715), (7, 1425), (10, 3686)],
        12: [(0, 1584), (1, 8826)],
        13: [(0, 1584), (1, 8826)],
        14: [(0, 2736), (3, 7674)],
        15: [(0, 2082), (2, 2082), (5, 2082), (9, 2082), (13, 2082)],
        16: [(0, 2082), (2, 2082), (5, 2082), (9, 2082), (13, 2082)]
    }
    for r_idx, c_list in row_widths.items():
        for c_idx, w_val in c_list:
            c = table.cell(r_idx, c_idx)
            tcPr = c._tc.get_or_add_tcPr()
            w_node = tcPr.find(qn('w:tcW'))
            if w_node is not None:
                tcPr.remove(w_node)
            tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{w_val}" w:type="dxa"/>'))

    # 精準配置列高，使表格高度恰好填滿 A4（約 720pt，留 40pt 安全邊距防換頁）
    row_heights = [
        36,  # Row 0: 標題
        28,  # Row 1: 受文機關 & 日期
        34,  # Row 2: 申請退費金額 (重點放大14)
        28,  # Row 3: 申請退費原因
        38,  # Row 4: 原申請案號 (2行)
        38,  # Row 5: 退還種類 (2行)
        28,  # Row 6: 退還方式
        28,  # Row 7: 附繳證件
        28,  # Row 8: 申請人標題
        30,  # Row 9: 申請人資料
        30,  # Row 10: 代理人資料
        52,  # Row 11: 委任關係
        44,  # Row 12: 備註
        46,  # Row 13: 說明
        34,  # Row 14: 核定退還規費總額 (重點放大14)
        26,  # Row 15: 簽核標題
        58   # Row 16: 簽核蓋章區
    ]
    for idx, h in enumerate(row_heights):
        table.rows[idx].height = Pt(h)

    # 基礎邊距設定
    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=30, bottom=30, left=40, right=40)

    # ==================== 字型設定 (基礎12, 重點14) ====================
    # Row 0: 標題 (16pt 粗體置中)
    set_cell_font(table.cell(0, 0), font_name="標楷體", size_pt=16.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before_pt=1, space_after_pt=1)

    # Row 1: 受文機關 & 申請日期 (基礎字體 12)
    set_cell_font(table.cell(1, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(1, 1), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell_font(table.cell(1, 8), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(1, 11), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 2: 申請退費金額 (重點字體放大 14 粗體置中)
    set_cell_font(table.cell(2, 0), font_name="標楷體", size_pt=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(2, 1), font_name="標楷體", size_pt=14.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before_pt=1, space_after_pt=1)

    # Row 3: 申請退費原因 (基礎字體 12)
    set_cell_font(table.cell(3, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(3, 1), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Row 4: 原申請案號 (案號與日期緊湊對齊避免跳行)
    set_cell_font(table.cell(4, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(4, 1), font_name="標楷體", size_pt=10.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)
    set_cell_font(table.cell(4, 9), font_name="標楷體", size_pt=9.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)
    set_cell_margins(table.cell(4, 14), top=25, bottom=25, left=15, right=15)
    set_cell_font(table.cell(4, 14), font_name="標楷體", size_pt=9.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)

    # Row 5: 退還種類 (7 項分 2 行對齊，字型 10.5pt)
    set_cell_font(table.cell(5, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(5, 1), font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)

    # Row 6: 退還方式 (基礎字體 12 單行對齊)
    set_cell_font(table.cell(6, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(6, 1), font_name="標楷體", size_pt=11.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Row 7: 附繳證件 (基礎字體 12 單行對齊)
    set_cell_font(table.cell(7, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(7, 1), font_name="標楷體", size_pt=11.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Row 8: 申請人標題列 (基礎字體 12 置中)
    for c_idx in [0, 1, 4, 6, 12, 15]:
        set_cell_font(table.cell(8, c_idx), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 9 & 10: 申請人與代理人資料 (基礎字體 12)
    for r_idx in [9, 10]:
        set_cell_font(table.cell(r_idx, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_font(table.cell(r_idx, 1), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_margins(table.cell(r_idx, 4), top=25, bottom=25, left=15, right=15)
        set_cell_font(table.cell(r_idx, 4), font_name="標楷體", size_pt=11.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_font(table.cell(r_idx, 6), font_name="標楷體", size_pt=11.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_margins(table.cell(r_idx, 12), top=25, bottom=25, left=15, right=15)
        set_cell_font(table.cell(r_idx, 12), font_name="標楷體", size_pt=11.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_font(table.cell(r_idx, 15), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 11: 委任關係 & 領訖人簽章 (基礎字體 11.5)
    set_cell_font(table.cell(11, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(11, 1), font_name="標楷體", size_pt=11.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)
    set_cell_font(table.cell(11, 7), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(11, 10), font_name="標楷體", size_pt=11.0, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)

    # Row 12: 備註 (基礎字體 11)
    set_cell_font(table.cell(12, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(12, 1), font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)

    # Row 13: 說明 (基礎字體 11)
    set_cell_font(table.cell(13, 0), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(13, 1), font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05)

    # Row 14: 核定退還規費總額 (重點字體放大 14 粗體置中)
    set_cell_font(table.cell(14, 0), font_name="標楷體", size_pt=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(14, 3), font_name="標楷體", size_pt=14.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before_pt=1, space_after_pt=1)

    # Row 15: 簽核標題列 (基礎字體 12 置中，5 格均等)
    for c_idx in [0, 2, 5, 9, 13]:
        set_cell_font(table.cell(15, c_idx), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 16: 簽核蓋章區 (全置中，5 格均等)
    for c_idx in [0, 2, 5, 9, 13]:
        set_cell_font(table.cell(16, c_idx), font_name="標楷體", size_pt=12.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 消除表格後面的尾隨空段落，防止產生第二頁
    for p in doc.paragraphs:
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(1)
        for r in p.runs:
            r.font.size = Pt(1)

    doc.save(output_path)
    return output_path

# ==============================================================================
# 2. 改期複丈簽呈 (ss0005)
# ==============================================================================
def preview_survey_reschedule_text(d):
    """產生改期複丈簽呈文字預覽"""
    lines = []
    types = []
    types.append(f"{box_char(d.get('type_land', False))}土地複丈")
    types.append(f"{box_char(d.get('type_build', False))}建物複丈")
    types.append(f"{box_char(d.get('type_court', False))}法院囑託")
    if d.get('type_other'):
        types.append(f"☑{d.get('type_other_desc','')}")
    else:
        types.append("□其他")
    
    lines.append("【簽  呈】".center(64))
    lines.append(f"案類別：{'   '.join(types)}")
    lines.append("=" * 68)
    
    ry = d.get('rec_y', '').strip() or '     '
    rm = d.get('rec_m', '').strip() or '   '
    rd = d.get('rec_d', '').strip() or '   '
    rno = d.get('rec_no', '').strip() or '         '
    sy = d.get('sur_y', '').strip() or '     '
    sm = d.get('sur_m', '').strip() or '   '
    sd = d.get('sur_d', '').strip() or '   '
    
    rec_word = d.get('rec_word', '').strip()
    if not rec_word:
        if d.get('rec_soil'):
            rec_word = '草土'
        elif d.get('rec_build'):
            rec_word = '草建'
    rec_prefix = f"收件{rec_word}字第" if rec_word else "收件第"

    lines.append(f"主旨：查本所 {ry} 年 {rm} 月 {rd} 日{rec_prefix} {rno} 號案件，")
    lines.append(f"      受指派於 {sy} 年 {sm} 月 {sd} 日前往實地複丈。")
    lines.append("\n複丈未成原因：")
    
    reasons = [
        (d.get('r_rain', False), "因是日遇雨天，無法實地測量作業。"),
        (d.get('r_complex', False), "因土地界址複雜，無法完成作業。"),
        (d.get('r_vast', False), "因土地面積遼闊，無法完成作業。"),
        (d.get('r_obstacle', False), "因現場有障礙物，無法完成作業。"),
        (d.get('r_toolong', False), "因會勘時間過長，無法完成作業。"),
    ]
    for chk, text in reasons:
        lines.append(f"  {box_char(chk)} {text}")
    if d.get('r_other'):
        lines.append(f"  ☑ 因 {d.get('r_other_desc','')}，無法完成作業。")
    else:
        lines.append("  □ 因                      ，無法完成作業。")
        
    lines.append("\n  謹請鈞長改定日期辦理複丈")
    lines.append("    謹呈")
    lines.append("-" * 68)
    
    ny = d.get('new_y', '').strip()
    nm = d.get('new_m', '').strip()
    nd = d.get('new_d', '').strip()
    np = d.get('new_period', '').strip()
    nh = d.get('new_hour', '').strip()
    if any([ny, nm, nd, np, nh]):
        p_str = f"{np}午 " if np else ""
        h_str = f"{nh} 時" if nh else ""
        new_date_str = f"{ny} 年 {nm} 月 {nd} 日 {p_str}{h_str}".strip()
    else:
        new_date_str = "      年    月    日    午    時（由課長填寫）"
    lines.append("擬辦：")
    lines.append(f"  一、另排定於 {new_date_str}。")
    lines.append("  二、俟核定後再據以辦理相關事宜。")
    lines.append("-" * 68)
    
    lines.append("簽核欄位（陳核位置表格透明無框線，留白供主管批核意見）：")
    lines.append("測量員：　　　　課長：　　　　秘書：　　　　主任：")
    lines.append(f"\n中華民國 {d.get('sign_y','')} 年 {d.get('sign_m','')} 月 {d.get('sign_d','')} 日")
    lines.append("=" * 68)
    return "\n".join(lines)

def generate_survey_reschedule_doc(d, output_path):
    """產生標準公文簽呈 Word 檔【改期複丈簽呈】"""
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.6)
        sec.bottom_margin = Inches(0.5)
        sec.left_margin = Inches(0.9)
        sec.right_margin = Inches(0.9)

    top_table = doc.add_table(rows=4, cols=1)
    top_table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    top_table.autofit = False
    top_table.columns[0].width = Inches(1.6)
    # 右上案類別不畫表格框線（透明表格保留對齊），文字留在原本相對位置
    set_table_transparent(top_table)
    top_items = [
        f"{box_char(d.get('type_land', False))} 土地複丈",
        f"{box_char(d.get('type_build', False))} 建物複丈",
        f"{box_char(d.get('type_court', False))} 法院囑託",
        f"{box_char(d.get('type_other', False))} {d.get('type_other_desc','') if d.get('type_other') else '　　　'}"
    ]
    for i, t in enumerate(top_items):
        cell = top_table.rows[i].cells[0]
        cell.width = Inches(1.6)
        cell.text = t
        set_cell_font(cell, font_name="標楷體", size_pt=10, align=WD_ALIGN_PARAGRAPH.LEFT)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # 簽呈內容整體上移：縮小標題前後間距（右上案類別位置不變）
    title_p.paragraph_format.space_before = Pt(2)
    title_p.paragraph_format.space_after = Pt(10)
    run = title_p.add_run("簽  呈")
    run.font.name = "標楷體"
    run.font.size = Pt(22)
    run.bold = True
    run._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    ry = d.get('rec_y', '').strip() or '     '
    rm = d.get('rec_m', '').strip() or '   '
    rd = d.get('rec_d', '').strip() or '   '
    rno = d.get('rec_no', '').strip() or '         '
    sy = d.get('sur_y', '').strip() or '     '
    sm = d.get('sur_m', '').strip() or '   '
    sd = d.get('sur_d', '').strip() or '   '

    rec_word = d.get('rec_word', '').strip()
    if not rec_word:
        if d.get('rec_soil'):
            rec_word = '草土'
        elif d.get('rec_build'):
            rec_word = '草建'
    rec_prefix = f"收件{rec_word}字第" if rec_word else "收件第"

    p_main = doc.add_paragraph()
    p_main.paragraph_format.line_spacing = 1.3
    p_main.paragraph_format.space_after = Pt(8)
    run_main = p_main.add_run(
        f"查本所\t{ry} 年\t{rm} 月\t{rd} 日{rec_prefix}\t{rno} 號\n"
        f"案件受指派於\t{sy} 年\t{sm} 月\t{sd} 日前往實地複丈。"
    )
    run_main.font.name = "標楷體"
    run_main.font.size = Pt(13)
    run_main._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    reasons = [
        (d.get('r_rain', False), "因是日遇雨天，無法實地測量作業。"),
        (d.get('r_complex', False), "因土地界址複雜，無法完成作業。"),
        (d.get('r_vast', False), "因土地面積遼闊，無法完成作業。"),
        (d.get('r_obstacle', False), "因現場有障礙物，無法完成作業。"),
        (d.get('r_toolong', False), "因會勘時間過長，無法完成作業。"),
    ]
    for chk, text in reasons:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"{box_char(chk)} {text}")
        r.font.name = "標楷體"
        r.font.size = Pt(13)
        r._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    p_oth = doc.add_paragraph()
    p_oth.paragraph_format.space_before = Pt(2)
    p_oth.paragraph_format.space_after = Pt(8)
    if d.get('r_other'):
        r_oth = p_oth.add_run(f"☑ 因 {d.get('r_other_desc','')}，無法完成作業。")
    else:
        r_oth = p_oth.add_run("□ 因\t\t\t\t\t，無法完成作業。")
    r_oth.font.name = "標楷體"
    r_oth.font.size = Pt(13)
    r_oth._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sub.paragraph_format.space_before = Pt(12)
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run("謹請鈞長改定日期辦理複丈\n謹  呈\t\t")
    r_sub.font.name = "標楷體"
    r_sub.font.size = Pt(13)
    r_sub._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    ny = d.get('new_y', '').strip() or '     '
    nm = d.get('new_m', '').strip() or '   '
    nd = d.get('new_d', '').strip() or '   '
    np = d.get('new_period', '').strip() or '  '
    nh = d.get('new_hour', '').strip() or '   '

    p_act = doc.add_paragraph()
    p_act.paragraph_format.space_before = Pt(8)
    p_act.paragraph_format.space_after = Pt(6)
    r_act = p_act.add_run(
        f"擬辦：一、另排定於\t{ny} 年\t{nm} 月\t{nd} 日\t{np} 午\t{nh} 時。\n"
        f"　　　二、俟核定後再據以辦理相關事宜。"
    )
    r_act.font.name = "標楷體"
    r_act.font.size = Pt(13)
    r_act._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    doc.add_paragraph().paragraph_format.space_after = Pt(10)
    sign_table = doc.add_table(rows=2, cols=4)
    sign_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_transparent(sign_table)
    sign_titles = ["測量員", "課長", "秘書", "主任"]
    for i, t in enumerate(sign_titles):
        cell_t = sign_table.rows[0].cells[i]
        cell_t.width = Inches(1.6)
        cell_t.text = t
        set_cell_font(cell_t, font_name="標楷體", size_pt=12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

        cell_b = sign_table.rows[1].cells[i]
        cell_b.width = Inches(1.6)
        cell_b.text = "\n\n\n\n\n\n"
        set_cell_font(cell_b, font_name="標楷體", size_pt=12, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 設定第 2 列高度，保留開闊透明的空白批核空間給各級長官批核意見
    trPr = sign_table.rows[1]._tr.get_or_add_trPr()
    trHeight = parse_xml(f'<w:trHeight {nsdecls("w")} w:val="2800" w:hRule="atLeast"/>')
    trPr.append(trHeight)

    # 日期置於最底層靠右對齊，避免壓縮上方批核空間
    p_date = doc.add_paragraph()
    p_date.paragraph_format.space_before = Pt(8)
    p_date.paragraph_format.space_after = Pt(0)
    p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_date = p_date.add_run(f"中華民國 {d.get('sign_y','')} 年 {d.get('sign_m','')} 月 {d.get('sign_d','')} 日")
    r_date.font.name = "標楷體"
    r_date.font.size = Pt(12)
    r_date._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    doc.save(output_path)
    return output_path

# ==============================================================================
# 3. 南投縣草屯地政事務所溢繳地政規費退還簽辦單 (嚴格 10 欄表格版面)
# ==============================================================================
def preview_yi_refund_text(d):
    """產生溢繳地政規費退還簽辦單文字預覽"""
    lines = []
    agency = d.get('target_agency', '').strip() or '南投縣草屯地政事務所'
    title_text = agency if agency.endswith('溢繳地政規費退還簽辦單') else f"{agency}溢繳地政規費退還簽辦單"
    lines.append(f"【{title_text}】".center(64))
    lines.append("=" * 68)
    
    # 申請案號
    ay = d.get('apply_y', '').strip() or '   '
    am = d.get('apply_m', '').strip() or '  '
    ad = d.get('apply_d', '').strip() or '  '
    c_word = d.get('case_word', '草土').strip()
    c_no = d.get('case_no', '').strip() or '        '
    payer = d.get('payer', '').strip() or '（空白，由民眾親填）'
    agent = d.get('agent', '').strip() or '（空白）'
    sub_agent = d.get('sub_agent', '').strip() or '（空白）'
    rec_word = d.get('rec_word', '').strip()
    rec_no = d.get('rec_no', '').strip() or '        '
    rec_w_disp = rec_word if rec_word else '    '

    lines.append(f"申請案號：民國 {ay} 年 {am} 月 {ad} 日收件  {c_word} 字第 {c_no} 號")
    lines.append(f"          繳款人：{payer}    代理人：{agent}    複代理人：{sub_agent}")
    lines.append(f"          規費收據號碼：{rec_w_disp} 字第 {rec_no} 號")
    lines.append("-" * 68)
    
    # 退還種類
    reg_fee = d.get('reg_fee', '').strip()
    cert_fee = d.get('cert_fee', '').strip()
    reg_fine_fee = d.get('reg_fine_fee', '').strip()
    land_survey_fee = d.get('land_survey_fee', '').strip()
    build_survey_fee = d.get('build_survey_fee', '').strip()
    fine_fee = d.get('fine_fee', '').strip()
    other_fee = d.get('other_fee', '').strip()

    chk_reg = bool(reg_fee and str(reg_fee) != '0')
    chk_cert = bool(cert_fee and str(cert_fee) != '0')
    chk_reg_fine = bool(reg_fine_fee and str(reg_fine_fee) != '0')
    chk_land = bool(land_survey_fee and str(land_survey_fee) != '0')
    chk_bld = bool(build_survey_fee and str(build_survey_fee) != '0')
    chk_fine = bool(fine_fee and str(fine_fee) != '0')
    chk_oth = bool(other_fee and str(other_fee) != '0')

    l1 = f"{format_fee_item(chk_reg, '登記費', reg_fee)}    {format_fee_item(chk_cert, '書狀費', cert_fee)}"
    l2 = f"{format_fee_item(chk_reg_fine, '登記費罰鍰', reg_fine_fee)}    {format_fee_item(chk_land, '土地複丈費', land_survey_fee)}"
    oth_s = f"■其他 {other_fee} 元" if chk_oth else "□其他         "
    l3 = f"{format_fee_item(chk_bld, '建物測量費', build_survey_fee)}    {format_fee_item(chk_fine, '罰鍰', fine_fee)}  {oth_s}"

    lines.append("退還種類：")
    lines.append(f"  {l1}")
    lines.append(f"  {l2}")
    lines.append(f"  {l3}")
    lines.append("-" * 68)
    
    # 主旨說明
    t_reg = box_char(d.get('doc_type_reg', False))
    t_sur = box_char(d.get('doc_type_sur', False))
    t_bld = box_char(d.get('doc_type_bld', False))
    t_oth = box_char(d.get('doc_type_oth', False))
    payer_name = d.get('payer', '').strip() or '______'
    copy_cnt = d.get('copy_count', '').strip()
    copy_disp = f" {copy_cnt} " if copy_cnt else "      "
    lines.append(f"主旨內容：為退還 {payer_name} 所溢繳之地政規費，茲檢送原")
    lines.append(f"          {t_reg} 土地登記    {t_sur} 土地複丈    {t_bld} 建物測量    {t_oth} 其他")
    lines.append(f"          申請書及規費收據第二聯影本{copy_disp}份，並已通知申請人（或代理人）附繳文件，移請退費人員辦理退費。")
    lines.append("-" * 68)
    
    # 退還方式
    p_cash = box_char(d.get('pay_cash', False))
    p_chk = box_char(d.get('pay_check', False))
    p_mail = box_char(d.get('check_mail', False))
    p_self = box_char(d.get('check_self', False))
    lines.append(f"退還方式：{p_cash} 領取現金  {p_chk} 領取支票（{p_mail} 郵寄自行檢附回郵信封   {p_self} 親自領取）")
    
    # 委任關係
    del_agree = d.get('delegate_agree', '')
    c_agree = box_char(del_agree == 'agree')
    c_disagree = box_char(del_agree == 'disagree')
    agent_name = d.get('agent', '').strip() or '______'
    lines.append(f"委任關係：本案委任 {agent_name} 代理，{c_agree} 並同意  {c_disagree} 但不同意  以代理人為受領人。")
    
    # 核定金額
    fee_val = d.get('refund_fee', '').strip()
    if fee_val and str(fee_val) != '0':
        zh_val = num_to_chinese_currency(fee_val)
        lines.append(f"核定退還規費：新臺幣 {fee_val} 元整（{zh_val}） 【重點放大 14pt 置中】")
    else:
        lines.append("核定退還規費：新臺幣              元整（空白，依試算或手動填入）")
    lines.append("-" * 68)
    
    # 簽核與通知
    c_phone = box_char(d.get('notify_by_phone', False))
    c_doc = box_char(d.get('notify_by_doc', False))
    notify_p = d.get('notify_person', '').strip() or '（列印後蓋章）'
    notify_d = d.get('notify_date', '').strip() or '（列印後填寫）'
    lines.append(f"退費通知：{c_phone} 電話通知  {c_doc} 發文通知 (通知人員：{notify_p}  日期：{notify_d})")
    lines.append(f"簽核欄位（列印後用紙本蓋章）：第二課承辦及決行人員  |  退費通知  |  會辦人員  |  退費人員")
    lines.append("-" * 68)
    lines.append("附註說明：")
    lines.append("  註1：本簽辦單應以收文方式辦理。")
    lines.append("  註2：申領退還地政規費，申請人（或代理人）應檢具自行收納款項統一收據第一聯正本辦理，如因收據遺失並檢具切結書或於備註欄切結。")
    lines.append("  正本：本所收費員    副本：本所承辦員")
    lines.append("=" * 68)
    return "\n".join(lines)

def generate_yi_refund_doc(d, output_path):
    """產生標準版面【南投縣草屯地政事務所溢繳地政規費退還簽辦單】（嚴格單頁 A4，最佳化欄位比例）"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(10)
    sec.bottom_margin = Mm(10)
    sec.left_margin = Mm(12)
    sec.right_margin = Mm(12)

    # 10 列表格，10 欄精密比例配置
    table = doc.add_table(rows=10, cols=10)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # 最佳化欄位比例配置 (總寬 7.32 吋 = 186 mm)：
    # 左側標題 Col 0..1 = 1.10 in (黃金比例，各列標題一致對齊，不擁擠不空洞)
    # 右側內容 Col 2..9 = 6.22 in (寬敞舒展，案號、繳款人、代理人無折行擁擠問題)
    # 會辦簽核 Row 8/9：承辦決行 2.10 in、退費通知 1.92 in、會辦 1.50 in、退費 1.80 in (退費通知擴大至 1.92 吋，電話通知與發文通知絕不折行斷行)
    col_widths = [
        Inches(0.55), Inches(0.55), Inches(0.50), Inches(0.50), Inches(0.95),
        Inches(0.97), Inches(0.75), Inches(0.75), Inches(0.90), Inches(0.90)
    ]
    for row in table.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w

    # 精準配置列高，確保總高度與附註在 A4 單頁安全範圍內（嚴防跳頁）
    row_heights = [38, 64, 56, 62, 34, 80, 36, 42, 28, 76]
    for idx, h in enumerate(row_heights):
        table.rows[idx].height = Pt(h)

    # Row 0: 標題列 (跨 10 欄)
    agency = d.get('target_agency', '').strip() or '南投縣草屯地政事務所'
    title_text = agency if agency.endswith('溢繳地政規費退還簽辦單') else f"{agency}溢繳地政規費退還簽辦單"
    table.cell(0, 0).merge(table.cell(0, 9)).text = title_text

    # Row 1: 申請案號 (Col 0..1 標題 1.10in, Col 2..9 內容 6.22in)
    table.cell(1, 0).merge(table.cell(1, 1)).text = "申請案號"
    c_word = d.get('case_word', '草土').strip()
    ay = d.get('apply_y', '').strip() or '      '
    am = d.get('apply_m', '').strip() or '    '
    ad = d.get('apply_d', '').strip() or '    '
    c_no = d.get('case_no', '').strip() or '              '
    payer = d.get('payer', '').strip() or '              '
    agent = d.get('agent', '').strip() or '              '
    sub_agent = d.get('sub_agent', '').strip() or '              '
    rec_word = d.get('rec_word', '').strip()
    rec_no = d.get('rec_no', '').strip() or '              '
    rec_word_disp = rec_word if rec_word else '      '

    t1 = (
        f"{ay} 年  {am}  月  {ad} 日收件  {c_word}  字第 {c_no}  號\n"
        f"繳款人：{payer}        代理人：{agent}        複代理人：{sub_agent}\n"
        f"規費收據號碼：{rec_word_disp}  字第  {rec_no}  號"
    )
    table.cell(1, 2).merge(table.cell(1, 9)).text = t1

    # Row 2: 退還種類 (Col 0..1 標題 1.10in, Col 2..9 內容 6.22in，3行垂直切齊且絕不折行)
    table.cell(2, 0).merge(table.cell(2, 1)).text = "退還種類"
    reg_fee = d.get('reg_fee', '').strip()
    cert_fee = d.get('cert_fee', '').strip()
    reg_fine_fee = d.get('reg_fine_fee', '').strip()
    land_survey_fee = d.get('land_survey_fee', '').strip()
    build_survey_fee = d.get('build_survey_fee', '').strip()
    fine_fee = d.get('fine_fee', '').strip()
    other_fee = d.get('other_fee', '').strip()

    chk_reg = bool(reg_fee and str(reg_fee) != '0')
    chk_cert = bool(cert_fee and str(cert_fee) != '0')
    chk_reg_fine = bool(reg_fine_fee and str(reg_fine_fee) != '0')
    chk_land = bool(land_survey_fee and str(land_survey_fee) != '0')
    chk_bld = bool(build_survey_fee and str(build_survey_fee) != '0')
    chk_fine = bool(fine_fee and str(fine_fee) != '0')
    chk_oth = bool(other_fee and str(other_fee) != '0')

    l1 = f"{format_fee_item(chk_reg, '登記費', reg_fee)}    {format_fee_item(chk_cert, '書狀費', cert_fee)}"
    l2 = f"{format_fee_item(chk_reg_fine, '登記費罰鍰', reg_fine_fee)}    {format_fee_item(chk_land, '土地複丈費', land_survey_fee)}"
    oth_s = f"■其他 {other_fee} 元" if chk_oth else "□其他         "
    l3 = f"{format_fee_item(chk_bld, '建物測量費', build_survey_fee)}    {format_fee_item(chk_fine, '罰鍰', fine_fee)}  {oth_s}"

    t2 = f"{l1}\n{l2}\n{l3}"
    table.cell(2, 2).merge(table.cell(2, 9)).text = t2

    # Row 3: 說明內文 (跨 10 欄)
    t_reg = box_char(d.get('doc_type_reg', False))
    t_sur = box_char(d.get('doc_type_sur', False))
    t_bld = box_char(d.get('doc_type_bld', False))
    t_oth = box_char(d.get('doc_type_oth', False))
    payer_str = d.get('payer', '').strip() or '              '
    copy_cnt = d.get('copy_count', '').strip()
    copy_disp = f"  {copy_cnt}  " if copy_cnt else "      "
    t3 = (
        f"為退還  {payer_str}  所溢繳之地政規費，茲檢送原\n"
        f"{t_reg} 土地登記        {t_sur} 土地複丈        {t_bld} 建物測量        {t_oth} 其他\n"
        f"申請書及規費收據第二聯影本{copy_disp}份，並已通知申請人（或代理人）附繳文件，移請退費人員辦理退費。"
    )
    table.cell(3, 0).merge(table.cell(3, 9)).text = t3

    # Row 4: 退還方式 (Col 0..1 標題 1.10in, Col 2..9 內容 6.22in)
    table.cell(4, 0).merge(table.cell(4, 1)).text = "退還方式"
    p_cash = box_char(d.get('pay_cash', False))
    p_chk = box_char(d.get('pay_check', False))
    p_mail = box_char(d.get('check_mail', False))
    p_self = box_char(d.get('check_self', False))
    t4 = f"{p_cash} 領取現金    {p_chk} 領取支票：{p_mail} 郵寄（自行檢附回郵信封）        {p_self} 親自領取"
    table.cell(4, 2).merge(table.cell(4, 9)).text = t4

    # Row 5: 委任關係 & 領訖人簽章 (Col 0..1 標題 1.10in, Col 2..5 委任 2.92in, Col 6 領訖人 0.80in, Col 7..9 具領 2.50in)
    table.cell(5, 0).merge(table.cell(5, 1)).text = "委任關係"
    del_agree = d.get('delegate_agree', '')
    if del_agree == 'agree':
        c_agree = "☑"
        c_disagree = "□"
    elif del_agree == 'disagree':
        c_agree = "□"
        c_disagree = "☑"
    else:
        c_agree = "□"
        c_disagree = "□"

    agent_str = d.get('agent', '').strip() or '              '
    t5_del = (
        f"本案委任  {agent_str}  代理，\n"
        f"{c_agree} 並同意    {c_disagree} 但不同意    以代理人為受領人。\n\n"
        f"申請人簽章："
    )
    table.cell(5, 2).merge(table.cell(5, 5)).text = t5_del
    table.cell(5, 6).text = "領訖人\n簽章"
    
    fee_val = d.get('refund_fee', '').strip()
    fee_disp = fee_val if fee_val and str(fee_val) != '0' else '          '
    recv_str = d.get('receiver', '').strip() or '              '
    t5_rec = (
        f"茲收到退還地政規費現金新臺幣  {fee_disp}  元整無訛。\n\n"
        f"具領人:  {recv_str}\n"
        f"中華民國          年        月        日"
    )
    table.cell(5, 7).merge(table.cell(5, 9)).text = t5_rec

    # Row 6: 備註 (Col 0..1 標題 1.10in, Col 2..9 內容 6.22in)
    table.cell(6, 0).merge(table.cell(6, 1)).text = "備註"
    table.cell(6, 2).merge(table.cell(6, 9)).text = d.get('note', '')

    # Row 7: 核定退還規費 (Col 0..2 標題 1.75in, Col 3..9 內容 5.57in，重點放大 14pt 粗體置中)
    table.cell(7, 0).merge(table.cell(7, 2)).text = "核定退還規費"
    if fee_val and str(fee_val) != '0':
        zh_fee = num_to_chinese_currency(fee_val)
        table.cell(7, 3).merge(table.cell(7, 9)).text = f"新 臺 幣     {fee_val}     元 整 （{zh_fee}）"
    else:
        table.cell(7, 3).merge(table.cell(7, 9)).text = "新 臺 幣                  元 整 （                    ）"

    # Row 8: 簽核會辦標題列 (Col 0..3: 2.40in, Col 4..5: 1.62in, Col 6..7: 1.60in, Col 8..9: 1.70in)
    table.cell(8, 0).merge(table.cell(8, 3)).text = "第 二 課 承 辦\n及 決 行 人 員"
    table.cell(8, 4).merge(table.cell(8, 5)).text = "退費通知"
    table.cell(8, 6).merge(table.cell(8, 7)).text = "會辦人員"
    table.cell(8, 8).merge(table.cell(8, 9)).text = "退費人員"

    # Row 9: 簽章蓋章區 (Col 0..3: 2.10in, Col 4..5: 1.92in, Col 6..7: 1.50in, Col 8..9: 1.80in)
    table.cell(9, 0).merge(table.cell(9, 3)).text = "\n\n\n"
    c_phone = box_char(d.get('notify_by_phone', False))
    c_doc = box_char(d.get('notify_by_doc', False))
    notify_p = d.get('notify_person', '').strip()
    notify_d = d.get('notify_date', '').strip()
    notify_str = f"{notify_p}  {notify_d}" if (notify_p or notify_d) else "\n\n"
    t9_notify = f"{c_phone} 電話通知  {c_doc} 發文通知\n通知人員簽章及日期：\n{notify_str}"
    table.cell(9, 4).merge(table.cell(9, 5)).text = t9_notify
    table.cell(9, 6).merge(table.cell(9, 7)).text = "\n\n\n"
    table.cell(9, 8).merge(table.cell(9, 9)).text = "\n\n\n"

    # 單元格排版與字型格式化
    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=30, bottom=30, left=40, right=40)

    # 退費通知單元格內距微調，留出充裕橫向空間確保電話通知與發文通知絕不折行
    set_cell_margins(table.cell(9, 4), top=30, bottom=30, left=20, right=20)

    # 各列專用字型微調
    title_font_sz = 14.0 if len(title_text) > 25 else (15.0 if len(title_text) > 22 else 16.0)
    set_cell_font(table.cell(0, 0), font_name="標楷體", size_pt=title_font_sz, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(1, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(1, 2), font_name="標楷體", size_pt=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_cell_font(table.cell(2, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(2, 2), font_name="標楷體", size_pt=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_cell_font(table.cell(3, 0), font_name="標楷體", size_pt=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_cell_font(table.cell(4, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(4, 2), font_name="標楷體", size_pt=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell_font(table.cell(5, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(5, 2), font_name="標楷體", size_pt=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_cell_font(table.cell(5, 6), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(5, 7), font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_cell_font(table.cell(6, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(6, 2), font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_cell_font(table.cell(7, 0), font_name="標楷體", size_pt=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_font(table.cell(7, 3), font_name="標楷體", size_pt=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    for c_idx in [0, 4, 6, 8]:
        set_cell_font(table.cell(8, c_idx), font_name="標楷體", size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        if c_idx == 4:
            set_cell_font(table.cell(9, c_idx), font_name="標楷體", size_pt=9.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.1)
        else:
            set_cell_font(table.cell(9, c_idx), font_name="標楷體", size_pt=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 表格下方附註與受文機關 (緊湊排列無多餘空行，嚴格單頁 A4)
    p_notes = [
        "註1：本簽辦單應以收文方式辦理。",
        "註2：申領退還地政規費，申請人（或代理人）應檢具自行收納款項統一收據第一聯正本辦理，如因收據遺失並檢具切結書或於備註欄切結。",
        "正本：本所收費員    副本：本所承辦員"
    ]
    for idx_n, p_text in enumerate(p_notes):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3 if idx_n == 0 else 1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.05
        r = p.add_run(p_text)
        r.font.name = "標楷體"
        r.font.size = Pt(9.0)
        r._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")

    doc.save(output_path)
    return output_path

# ──────────────────────────────────────────────────────────────────────────────
# 派車單 (Dispatch Form) functions
# ──────────────────────────────────────────────────────────────────────────────
import copy

def get_dispatch_template_path():
    """尋找派車單空白範本路徑，相容開發環境與 PyInstaller 打包環境"""
    if getattr(sys, 'frozen', False):
        base_dir = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    candidates = [
        os.path.join(base_dir, "templates", "4_派車單_空白範本.docx"),
        os.path.join(base_dir, "4_派車單_空白範本.docx"),
        r"C:\Users\jim66\.gemini\antigravity\scratch\land_report_generator\templates\4_派車單_空白範本.docx",
        r"C:\Users\jim66\.gemini\antigravity\brain\f3528965-cbf2-4e00-89bb-c8cea798b0f5\.user_uploaded\media_1794385229780_fac54bd2.docx"
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    raise FileNotFoundError("找不到派車單空白範本！請確認 templates/4_派車單_空白範本.docx 是否存在。")


def _set_cell_text_dispatch(cell, text, bold=False, font_size=None, align=None, nowrap=True):
    """清除儲存格文字並設定為標準標楷體格式，並確保垂直置中與不換行對齊"""
    tcPr = cell._tc.get_or_add_tcPr()
    # 確保垂直置中
    vAlign = tcPr.find(qn('w:vAlign'))
    if vAlign is None:
        vAlign = OxmlElement('w:vAlign')
        tcPr.append(vAlign)
    vAlign.set(qn('w:val'), 'center')

    # 確保不自動換行
    if nowrap:
        noWrap = tcPr.find(qn('w:noWrap'))
        if noWrap is None:
            noWrap = OxmlElement('w:noWrap')
            tcPr.append(noWrap)

    # 清除多餘段落
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    p = cell.paragraphs[0]
    p.clear()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is not None:
        pPr.remove(ind)
    if align is not None:
        p.alignment = align
    if text:
        run = p.add_run(text)
        run.font.name = '標楷體'
        run.font.bold = bold
        if font_size:
            run.font.size = Pt(font_size)
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:eastAsia'), '標楷體')


def _get_tc(row, idx):
    """取得資料列中第 idx 個實際 <w:tc> 元素"""
    tcs = row._tr.findall(qn('w:tc'))
    if idx < len(tcs):
        return tcs[idx]
    return None


def _tc_to_cell(table, tc):
    """將 <w:tc> 包裝為 docx Cell 物件"""
    from docx.table import _Cell
    return _Cell(tc, table)


def preview_dispatch_text(d):
    """回傳派車單之純文字即時預覽字串"""
    title = d.get('title', '').strip() or '南投縣草屯地政事務所'
    section = d.get('section', '').strip() or '第二課'
    job_title = d.get('job_title', '').strip() or '測量員'
    applicant = d.get('applicant', '').strip() or '（空白親填）'
    driver = d.get('driver', '').strip() or '（空白親填）'
    passengers = '、'.join(d.get('passengers') or []) or '（無）'

    y = d.get('year', '').strip()
    m = d.get('month', '').strip()
    da = d.get('day', '').strip()
    dt = d.get('depart_time', '').strip()
    rt = d.get('return_time', '').strip()
    if y and m and da:
        date_str = f"民國 {y} 年 {m} 月 {da} 日"
        if dt and rt:
            time_str = f"{y}年{m}月{da}日{dt} 至 {y}年{m}月{da}日{rt}"
        elif dt:
            time_str = f"{y}年{m}月{da}日{dt}"
        elif rt:
            time_str = f"至 {y}年{m}月{da}日{rt}"
        else:
            time_str = date_str
    else:
        date_str = '（未填）'
        time_str = '（未填）'

    loc = d.get('location', '').strip() or '（未填）'
    purpose = d.get('purpose', '').strip() or '（未填）'
    dep_r = d.get('depart_route', '').strip() or '（未填）'
    ret_r = d.get('return_route', '').strip() or '（未填）'

    lines = [
        '========= 派車單 即時預覽 =========',
        f"機關名稱：{title}派車單",
        f"派車日期：{date_str}",
        f"申 請 人：{section} {job_title} {applicant}",
        f"司機姓名：{driver}" + (f"（駕照號碼：{d.get('license_no', '')}）" if d.get('license_no') else ""),
        f"共同用車人員：{passengers}",
        f"用車時間：{time_str}",
        f"地　　點：{loc}",
        f"事　　由：{purpose}",
        f"出發行經地點：{dep_r}",
        f"返回行經地點：{ret_r}",
        f"里程表／公里數：起點 {d.get('start_mileage','')} / 迄點 {d.get('end_mileage','')} / 共 {d.get('mileage','')} 公里" if (d.get('start_mileage') or d.get('end_mileage') or d.get('mileage')) else "行駛里程：起訖留白由駕駛填寫",
        f"核發加油單：" + (f"{d.get('fuel_liter')} 公升" if d.get('fuel_liter') else "留白由經辦填寫"),
        '==================================',
        '註：審核欄位（單位課長、主任核示、第三課長、第二課長、經辦員、領用人）一律空白紙本蓋章。',
        '註：嚴格固定為 A4 單頁版面，表格內容文字皆設定不換行對齊。',
    ]
    return '\n'.join(lines)


def generate_dispatch_doc(d, output_path):
    """
    產生標準版面【派車單】（填滿 A4 紙張、依原始表格欄位精確對應，內容大小適配不換行，審核欄留白蓋章）
    """
    tmpl_path = get_dispatch_template_path()
    tmpl = Document(tmpl_path)
    src_tbl = tmpl.tables[0]
    tbl_xml = copy.deepcopy(src_tbl._tbl)

    # 建立新文件並設定 A4 邊界 (填滿 A4 紙張，安全列印邊距)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(10)
    sec.bottom_margin = Mm(8)
    sec.left_margin = Mm(12)
    sec.right_margin = Mm(12)

    for p in doc.paragraphs:
        p._element.getparent().remove(p._element)
    doc.element.body.append(tbl_xml)

    table = doc.tables[0]
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 1. 放大表格網格欄寬以填滿 A4 寬度 (186mm = 10546 dxa = 527.3 pt)
    scaled_grid_cols = [653, 1228, 425, 663, 2302, 288, 39, 464, 1163, 516, 175, 771, 119, 1740]
    grid = table._tbl.tblGrid
    grid.clear()
    for w in scaled_grid_cols:
        grid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w}"/>'))

    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblW.set(qn('w:w'), '10546')
        tblW.set(qn('w:type'), 'dxa')

    # 依欄寬更新各列儲存格之 tcW，確保各儲存格水平填滿
    for row in table.rows:
        col_idx = 0
        for tc in row._tr.xpath('./w:tc'):
            tcPr = tc.get_or_add_tcPr()
            span_node = tcPr.find(qn('w:gridSpan'))
            span = int(span_node.attrib.get(qn('w:val'))) if span_node is not None else 1
            cell_w = sum(scaled_grid_cols[col_idx : col_idx + span])
            col_idx += span

            w_node = tcPr.find(qn('w:tcW'))
            if w_node is not None:
                w_node.set(qn('w:w'), str(cell_w))
                w_node.set(qn('w:type'), 'dxa')
            else:
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{cell_w}" w:type="dxa"/>'))

    # 2. 精準配置列高，放大高度以垂直填滿 A4 (總高度約 753 pt / 15060 dxa，使用 atLeast 防止排版衝突)
    row_heights_dxa = [
        1200,  # Row 0: 標題 (60 pt)
        2240,  # Row 1: 單位課長 & 主任核示 蓋章欄 (112 pt)
        820,   # Row 2: 單位 (41 pt)
        820,   # Row 3: 職稱 (41 pt)
        820,   # Row 4: 姓名 (41 pt)
        620,   # Row 5: 共同用車人員 1, 2 (31 pt)
        620,   # Row 6: 共同用車人員 3, 4 (31 pt)
        620,   # Row 7: 共同用車人員 5, 6 (31 pt)
        620,   # Row 8: 共同用車人員 7, 8 (31 pt)
        640,   # Row 9: 用車日期與時間 (32 pt)
        640,   # Row 10: 地點 (32 pt)
        680,   # Row 11: 事由 (34 pt)
        640,   # Row 12: 司機姓名 & 駕照號碼 (32 pt)
        700,   # Row 13: 出發行經地點 & 里程表 (35 pt)
        700,   # Row 14: 返回行經地點 & 里程表 (35 pt)
        700,   # Row 15: 行駛公里數 (35 pt)
        700,   # Row 16: 核發加油單 & 領用人簽章 (35 pt)
        1320   # Row 17: 備註 (66 pt)
    ]
    for ri, h_val in enumerate(row_heights_dxa):
        row = table.rows[ri]
        trPr = row._tr.get_or_add_trPr()
        trH = trPr.find(qn('w:trHeight'))
        if trH is None:
            trH = parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{h_val}" w:hRule="atLeast"/>')
            trPr.append(trH)
        else:
            trH.set(qn('w:val'), str(h_val))
            trH.set(qn('w:hRule'), 'atLeast')

    # 清除所有儲存格預設段落多餘邊距，設定單行行距
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0

    # -------------------------------------------------------------
    # 資料填寫與精確對齊 (所有欄位設定 w:noWrap 防止換行，垂直居中)
    # -------------------------------------------------------------
    title_text = d.get('title', '').strip() or '南投縣草屯地政事務所'
    section = d.get('section', '').strip() or '第二課'
    job_title = d.get('job_title', '').strip() or '測量員'
    applicant = d.get('applicant', '').strip()
    driver = d.get('driver', '').strip()
    license_no = d.get('license_no', '').strip()

    year = d.get('year', '').strip()
    month = d.get('month', '').strip()
    day = d.get('day', '').strip()
    depart_time = d.get('depart_time', '').strip()
    return_time = d.get('return_time', '').strip()

    location = d.get('location', '').strip()
    purpose = d.get('purpose', '').strip()
    depart_route = d.get('depart_route', '').strip()
    return_route = d.get('return_route', '').strip()

    start_mileage = d.get('start_mileage', '').strip()
    end_mileage = d.get('end_mileage', '').strip()
    mileage = d.get('mileage', '').strip()
    fuel_liter = d.get('fuel_liter', '').strip()
    note = d.get('note', '').strip()

    passengers = list(d.get('passengers') or [])

    # Row 0 · 標題 (放大至 18pt 粗體)
    r0 = table.rows[0]
    tc0_0 = _tc_to_cell(table, _get_tc(r0, 0))
    _set_cell_text_dispatch(tc0_0, f"{title_text}派車單",
                            bold=True, font_size=18,
                            align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 1 · 單位課長 (tc[0]) & 主任核示 (tc[2]) 確保單行直書絕不折行，格式如同第三課長互相對齊
    r1 = table.rows[1]
    cell_r1_tc0 = _tc_to_cell(table, _get_tc(r1, 0))
    cell_r1_tc2 = _tc_to_cell(table, _get_tc(r1, 2))
    _set_cell_text_dispatch(cell_r1_tc0, "單位課長", font_size=14, align=WD_ALIGN_PARAGRAPH.DISTRIBUTE)
    _set_cell_text_dispatch(cell_r1_tc2, "主任核示", font_size=14, align=WD_ALIGN_PARAGRAPH.DISTRIBUTE)

    # 單位課長 簽核格 (tc[1]) & 主任核示 簽核格 (tc[3]) 一律空白蓋章
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r1, 1)), "")
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r1, 3)), "")

    # Row 2 · 申請人 課別 (tc[2]) & 課長標籤 (tc[3], tc[5]) & 簽核格 (tc[4], tc[6])
    r2 = table.rows[2]
    # tc[2]: 課別名稱
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r2, 2)), section,
                            font_size=14, align=WD_ALIGN_PARAGRAPH.CENTER)

    # tc[3] (第三課長/單位課長) 與 tc[5] (第二課長) 兩者對齊 (一致使用 DISTRIBUTE 分散對齊)
    tc3_label = "第一課長" if section == "第一課" else "第三課長"
    tc5_label = "第二課長"

    cell_tc3 = _tc_to_cell(table, _get_tc(r2, 3))
    cell_tc5 = _tc_to_cell(table, _get_tc(r2, 5))
    _set_cell_text_dispatch(cell_tc3, tc3_label, font_size=14, align=WD_ALIGN_PARAGRAPH.DISTRIBUTE)
    _set_cell_text_dispatch(cell_tc5, tc5_label, font_size=14, align=WD_ALIGN_PARAGRAPH.DISTRIBUTE)

    # tc[4]: 課長簽章空白格
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r2, 4)), "")

    # tc[6]: 第二課長空白處為蓋章欄，移除對角斜線 (不畫線)
    for r_check in [table.rows[2], table.rows[3], table.rows[4]]:
        tc_check = _get_tc(r_check, 6)
        if tc_check is not None:
            tcPr_chk = tc_check.find(qn('w:tcPr'))
            if tcPr_chk is not None:
                borders = tcPr_chk.find(qn('w:tcBorders'))
                if borders is not None:
                    tl2br = borders.find(qn('w:tl2br'))
                    if tl2br is not None:
                        borders.remove(tl2br)
                    tr2bl = borders.find(qn('w:tr2bl'))
                    if tr2bl is not None:
                        borders.remove(tr2bl)
                    if len(borders) == 0:
                        tcPr_chk.remove(borders)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r2, 6)), "")

    # Row 3 · 申請人 職稱 (tc[2])
    r3 = table.rows[3]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r3, 2)), job_title,
                            font_size=14, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 4 · 申請人 姓名 (tc[2])
    r4 = table.rows[4]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r4, 2)), applicant,
                            font_size=14, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Rows 5..8 · 共同用車人員 (每列有 2 格姓名格：tc[1] 與 tc[2]，共 8 格)
    # Row 5 tc[4]: 經辦員簽核格一律空白蓋章
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(table.rows[5], 4)), "")

    # 填寫共同用車人員 1..8 人 (未填者一律清為空白，內容適度放大至 13pt)
    for i in range(8):
        row_idx = 5 + (i // 2)
        tc_col = 1 if (i % 2 == 0) else 2
        pax_name = passengers[i] if i < len(passengers) else ""
        row_obj = table.rows[row_idx]
        tcs = row_obj._tr.findall(qn('w:tc'))
        if tc_col < len(tcs):
            tc_target = _tc_to_cell(table, tcs[tc_col])
            _set_cell_text_dispatch(tc_target, pax_name,
                                    font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 9 · 用車日期與時間 (tc[1]，放大至 11.5pt 整齊單行置中)
    r9 = table.rows[9]
    if year and month and day:
        if depart_time and return_time:
            time_text = f"{year}年{month}月{day}日{depart_time}至{year}年{month}月{day}日{return_time}"
        elif depart_time:
            time_text = f"{year}年{month}月{day}日{depart_time}"
        elif return_time:
            time_text = f"至{year}年{month}月{day}日{return_time}"
        else:
            time_text = f"{year}年{month}月{day}日"
    else:
        time_text = ""
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r9, 1)), time_text,
                            font_size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 10 · 地點 (tc[1]，放大至 13pt)
    r10 = table.rows[10]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r10, 1)), location,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 11 · 事由 (tc[1]，放大至 12pt)
    r11 = table.rows[11]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r11, 1)), purpose,
                            font_size=12, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Row 12 · 司機姓名 (tc[1]) & 駕照號碼 (tc[3])
    r12 = table.rows[12]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r12, 1)), driver,
                            font_size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r12, 3)), license_no,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 13 · 出發行經地點 (tc[2]) & 里程表起點 (tc[4])
    r13 = table.rows[13]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r13, 2)), depart_route,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r13, 4)), start_mileage,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 14 · 返回行經地點 (tc[2]) & 里程表迄點 (tc[4])
    r14 = table.rows[14]
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r14, 2)), return_route,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r14, 4)), end_mileage,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 15 · 行駛公里數 (tc[2])
    r15 = table.rows[15]
    mileage_text = f"{mileage} 公里" if (mileage and not mileage.endswith("公里")) else mileage
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r15, 2)), mileage_text,
                            font_size=13, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Row 16 · 核發加油單 (tc[2]) & 領用人簽章空白格 (tc[4])
    r16 = table.rows[16]
    if fuel_liter:
        liter_text = f"{fuel_liter} 公升" if not fuel_liter.endswith("公升") else fuel_liter
    else:
        liter_text = "        公升"
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r16, 2)), liter_text,
                            font_size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r16, 4)), "")

    # Row 17 · 備註標籤 (tc[0]) 上下書寫不折行避免遮擋 & 備註內容 (tc[1])
    r17 = table.rows[17]
    cell_r17_tc0 = _tc_to_cell(table, _get_tc(r17, 0))
    _set_cell_text_dispatch(cell_r17_tc0, "備註", font_size=14, align=WD_ALIGN_PARAGRAPH.DISTRIBUTE)
    _set_cell_text_dispatch(_tc_to_cell(table, _get_tc(r17, 1)), note,
                            font_size=12, align=WD_ALIGN_PARAGRAPH.LEFT)

    # 表格末尾加入 1pt 極小空白段落，防止 Word 溢出第 2 頁
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing = Pt(1)
    run_end = p_end.add_run()
    run_end.font.size = Pt(1)

    doc.save(output_path)
    return output_path


# ==============================================================================
# 5. 建物檢查表 (新成屋三維圖資檢查表，A4 單頁滿頁排版)
# ==============================================================================
def preview_building_check_text(d):
    """產生建物檢查表之純文字即時預覽"""
    agency = d.get('title_agency', '南投縣草屯地政事務所').strip() or '南投縣草屯地政事務所'
    year = d.get('year', '115').strip() or '115'
    date_y = d.get('date_y', '').strip()
    date_m = d.get('date_m', '').strip()
    date_d = d.get('date_d', '').strip()
    date_str = f"{date_y} 年 {date_m} 月 {date_d} 日" if (date_y or date_m or date_d) else "    年    月    日"

    case_y = d.get('case_y', '').strip()
    case_word = d.get('case_word', '草建').strip() or '草建'
    case_no = d.get('case_no', '').strip()
    case_full = f"{case_y}年{case_word}{case_no}" if (case_y or case_no) else ""

    section = d.get('section', '').strip()
    sec_str = f"{section}段" if (section and not section.endswith("段")) else (section or "")
    bld_cnt = d.get('building_count', '1').strip() or '1'
    no_cnt = d.get('number_count', '1').strip() or '1'

    has_vec = d.get('has_vector', '').strip()
    vec_box = "■是□否" if has_vec == 'yes' else ("□是■否" if has_vec == 'no' else "□是□否")
    draw_date = d.get('draw_date', '').strip()

    def _chk(v):
        return "■是□否" if v else "□是■否"

    chk1 = _chk(d.get('chk1', True))
    chk2 = _chk(d.get('chk2', True))
    chk3 = _chk(d.get('chk3', True))
    chk4 = _chk(d.get('chk4', True))
    chk5 = _chk(d.get('chk5', True))

    bld_no = d.get('bld_no', '').strip()
    bld_no_str = f"建號: ( {bld_no} )登畢後填寫" if bld_no else "建號: (      )登畢後填寫"
    note = d.get('note', '').strip()

    lines = []
    lines.append(f"【{agency}{year}年度新成屋三維圖資檢查表】".center(64))
    lines.append("=" * 68)
    lines.append(f"填表日期：{date_str}")
    lines.append(f"收件案號：{case_full} (建物標示圖案件請填寫流水編)")
    lines.append(f"地段：{sec_str}    棟數：{bld_cnt}    建號數：{no_cnt}")
    lines.append(f"是否檢附向量檔：{vec_box}")
    if draw_date:
        lines.append(f"未檢附向量檔案件自行繪製完成日期：{draw_date}")
    lines.append("-" * 68)
    lines.append("【檢查內容】")
    lines.append(f"1. 建物平面圖各樓層相對位置是否正確：{chk1}")
    lines.append(f"2. 建物位置是否正確：{chk2}")
    lines.append(f"3. 建物樓高是否正確：{chk3}")
    lines.append(f"4. 建物屬性是否正確(樓層、結構、門牌…)：{chk4}")
    lines.append(f"5. 是否確實完成三維化作業(檢附三維模型畫面)：{chk5}")
    lines.append("-" * 68)
    lines.append("【備註】")
    lines.append("※如有特殊情形請詳列於備註欄。")
    lines.append(bld_no_str)
    if note:
        lines.append(f"其他備註：{note}")
    lines.append("-" * 68)
    lines.append("簽核欄：承辦員 (留白蓋章) | 檢查人員 (留白蓋章) | 課長 (留白蓋章)")
    return "\n".join(lines)


def generate_building_check_doc(d, output_path):
    """
    產製【建物檢查表】（新成屋三維圖資檢查表，A4 單頁滿頁排版）
    """
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    sec.left_margin = Mm(20)
    sec.right_margin = Mm(20)

    for p in doc.paragraphs:
        p._element.getparent().remove(p._element)

    agency = d.get('title_agency', '南投縣草屯地政事務所').strip() or '南投縣草屯地政事務所'
    year = d.get('year', '115').strip() or '115'

    # 大標題 (標楷體 18pt 粗體置中)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(8)
    p_title.paragraph_format.line_spacing = 1.0
    r_title = p_title.add_run(f"{agency}{year}年度新成屋三維圖資檢查表")
    r_title.font.name = "標楷體"
    r_title.font.size = Pt(18)
    r_title.bold = True
    r_title._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    # 填表日期
    date_y = d.get('date_y', '').strip()
    date_m = d.get('date_m', '').strip()
    date_d = d.get('date_d', '').strip()
    if date_y or date_m or date_d:
        date_str = f"填表日期: {date_y} 年 {date_m} 月 {date_d} 日"
    else:
        date_str = "填表日期:     年    月    日"

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_date.paragraph_format.left_indent = Pt(10)
    p_date.paragraph_format.space_before = Pt(0)
    p_date.paragraph_format.space_after = Pt(6)
    p_date.paragraph_format.line_spacing = 1.0
    r_date = p_date.add_run(date_str)
    r_date.font.name = "標楷體"
    r_date.font.size = Pt(13)
    r_date._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    # 4 欄表格網格：[1260, 1841, 3343, 3184] -> 總寬 9628 dxa (170mm)
    col_dxas = [1260, 1841, 3343, 3184]
    total_w = sum(col_dxas)

    table = doc.add_table(rows=10, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, color="000000", sz="4", val="single")

    grid = table._tbl.tblGrid
    grid.clear()
    for w in col_dxas:
        grid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w}"/>'))

    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblW.set(qn('w:w'), str(total_w))
        tblW.set(qn('w:type'), 'dxa')

    # Row 0: 案況資訊 (span 4)
    r0 = table.rows[0]
    c0 = r0.cells[0]
    for c in r0.cells[1:]:
        c0.merge(c)

    case_y = d.get('case_y', '').strip()
    case_word = d.get('case_word', '草建').strip() or '草建'
    case_no = d.get('case_no', '').strip()
    case_full = f"{case_y}年{case_word}{case_no}" if (case_y or case_no) else ""

    section = d.get('section', '').strip()
    sec_str = f"{section}段" if (section and not section.endswith("段")) else (section or "")
    bld_cnt = d.get('building_count', '1').strip() or '1'
    no_cnt = d.get('number_count', '1').strip() or '1'

    has_vec = d.get('has_vector', '').strip()
    if has_vec == 'yes':
        vec_box = "■是□否"
    elif has_vec == 'no':
        vec_box = "□是■否"
    else:
        vec_box = "□是□否"

    draw_date = d.get('draw_date', '').strip()

    r0_lines = [
        f"收件案號: {case_full}(建物標示圖案件請填寫流水編)",
        f"地段:{sec_str}",
        f"棟數:{bld_cnt}",
        f"建號數:{no_cnt}",
        f"地籍測量實施規則第282條之2及第282條之3案件是否檢附向量檔  {vec_box}",
        f"未檢附向量檔案件自行繪製完成日期:{draw_date}"
    ]

    p0 = c0.paragraphs[0]
    p0.text = " " + r0_lines[0]
    p0.paragraph_format.space_before = Pt(3)
    p0.paragraph_format.space_after = Pt(2)
    p0.paragraph_format.line_spacing = 1.15
    for r in p0.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(12)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    for line_txt in r0_lines[1:]:
        p = c0.add_paragraph(" " + line_txt)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        for r in p.runs:
            r.font.name = "標楷體"
            r.font.size = Pt(12)
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    # Row 1: 檢查內容 (span 4)
    r1 = table.rows[1]
    c1 = r1.cells[0]
    for c in r1.cells[1:]:
        c1.merge(c)
    c1.text = "檢查內容"
    set_cell_font(c1, font_name="標楷體", size_pt=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before_pt=4, space_after_pt=4)
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 2~6: 5項檢查 (span 4 each)
    check_items = [
        ("1.建物平面圖各樓層相對位置是否正確", d.get('chk1', True)),
        ("2.建物位置是否正確", d.get('chk2', True)),
        ("3.建物樓高是否正確", d.get('chk3', True)),
        ("4.建物屬性是否正確(樓層、結構、門牌…)", d.get('chk4', True)),
        ("5.是否確實完成三維化作業(檢附三維模型畫面)", d.get('chk5', True)),
    ]

    for idx, (item_label, is_yes) in enumerate(check_items):
        ri = 2 + idx
        row_obj = table.rows[ri]
        c_item = row_obj.cells[0]
        for c in row_obj.cells[1:]:
            c_item.merge(c)

        box_str = "■是□否" if is_yes else "□是■否"
        p_item = c_item.paragraphs[0]
        p_item.text = f" {item_label}\t{box_str}"
        p_item.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_item.paragraph_format.space_before = Pt(4)
        p_item.paragraph_format.space_after = Pt(4)
        p_item.paragraph_format.line_spacing = 1.0
        p_item.paragraph_format.tab_stops.add_tab_stop(Mm(162), WD_TAB_ALIGNMENT.RIGHT)
        for r in p_item.runs:
            r.font.name = "標楷體"
            r.font.size = Pt(12)
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")
        c_item.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 7: 備註
    r7 = table.rows[7]
    c7_0 = r7.cells[0]
    c7_0.text = "備註"
    set_cell_font(c7_0, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    c7_0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    c7_1 = r7.cells[1]
    c7_1.merge(r7.cells[2]).merge(r7.cells[3])
    p7_1 = c7_1.paragraphs[0]
    p7_1.text = "※如有特殊情形請詳列於備註欄。"
    p7_1.paragraph_format.space_before = Pt(3)
    p7_1.paragraph_format.space_after = Pt(2)
    p7_1.paragraph_format.line_spacing = 1.1
    for r in p7_1.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(11)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    bld_no = d.get('bld_no', '').strip()
    bld_no_str = f"建號: ( {bld_no} )登畢後填寫" if bld_no else "建號: (      )登畢後填寫"
    p7_2 = c7_1.add_paragraph(bld_no_str)
    p7_2.paragraph_format.space_before = Pt(2)
    p7_2.paragraph_format.space_after = Pt(3)
    p7_2.paragraph_format.line_spacing = 1.1
    for r in p7_2.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(12)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    note_extra = d.get('note', '').strip()
    if note_extra:
        p7_3 = c7_1.add_paragraph(note_extra)
        p7_3.paragraph_format.space_before = Pt(2)
        p7_3.paragraph_format.space_after = Pt(3)
        p7_3.paragraph_format.line_spacing = 1.1
        for r in p7_3.runs:
            r.font.name = "標楷體"
            r.font.size = Pt(11)
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    # Row 8: 承辦員 (span 2), 檢查人員 (span 1), 課長 (span 1)
    r8 = table.rows[8]
    c8_0 = r8.cells[0]
    c8_0.merge(r8.cells[1])
    c8_0.text = "承辦員"
    set_cell_font(c8_0, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    c8_0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    c8_2 = r8.cells[2]
    c8_2.text = "檢查人員"
    set_cell_font(c8_2, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    c8_2.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    c8_3 = r8.cells[3]
    c8_3.text = "課長"
    set_cell_font(c8_3, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    c8_3.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 9: 蓋章欄 + 年 月 日 (span 2, 1, 1)
    r9 = table.rows[9]
    c9_0 = r9.cells[0]
    c9_0.merge(r9.cells[1])

    for cell_obj in [c9_0, r9.cells[2], r9.cells[3]]:
        p_stamp = cell_obj.paragraphs[0]
        p_stamp.text = ""
        p_stamp.paragraph_format.space_before = Pt(45)  # 留白蓋章高度
        p_stamp.paragraph_format.space_after = Pt(4)
        p_stamp.paragraph_format.line_spacing = 1.0

        p_dt = cell_obj.add_paragraph("年   月   日")
        p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_dt.paragraph_format.right_indent = Pt(10)
        p_dt.paragraph_format.space_before = Pt(0)
        p_dt.paragraph_format.space_after = Pt(4)
        p_dt.paragraph_format.line_spacing = 1.0
        for r in p_dt.runs:
            r.font.name = "標楷體"
            r.font.size = Pt(12)
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    # 列高設定
    row_heights = [2100, 450, 450, 450, 450, 450, 450, 750, 500, 1600]
    for ri, h in enumerate(row_heights):
        trPr = table.rows[ri]._tr.get_or_add_trPr()
        trH = trPr.find(qn('w:trHeight'))
        if trH is None:
            trH = parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{h}" w:hRule="atLeast"/>')
            trPr.append(trH)
        else:
            trH.set(qn('w:val'), str(h))
            trH.set(qn('w:hRule'), 'atLeast')

    # 更新儲存格寬度
    for row in table.rows:
        col_idx = 0
        for tc in row._tr.xpath('./w:tc'):
            tcPr = tc.get_or_add_tcPr()
            span_node = tcPr.find(qn('w:gridSpan'))
            span = int(span_node.attrib.get(qn('w:val'))) if span_node is not None else 1
            cell_w = sum(col_dxas[col_idx : col_idx + span])
            col_idx += span
            w_node = tcPr.find(qn('w:tcW'))
            if w_node is not None:
                w_node.set(qn('w:w'), str(cell_w))
                w_node.set(qn('w:type'), 'dxa')
            else:
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{cell_w}" w:type="dxa"/>'))

    # 表格末尾極小空白段落，防止跳頁
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing = Pt(1)
    run_end = p_end.add_run()
    run_end.font.size = Pt(1)

    doc.save(output_path)
    return output_path


# ==============================================================================
# 6. 囑託事項表（法院／鎮公所調解委員會／自訂機關，A4 單頁滿頁排版）
def _commission_labels(d):
    """依囑託機關類型決定表單文字，機關不寫死為法院。"""
    agency_type = (d.get('agency_type') or '').strip()
    agency_name = (d.get('agency_name') or d.get('court_name') or '').strip()
    if not agency_type:
        agency_type = '法院' if ('法院' in agency_name or not agency_name) else '自訂機關'
    if not agency_name:
        agency_name = '草屯鎮公所調解委員會' if agency_type == '鎮公所調解委員會' else '臺灣南投地方法院'
    if agency_type == '法院':
        return {
            'agency_name': agency_name,
            'title': '法院囑託鑑測案件法官現場囑託事項紀錄表',
            'name_label': '法院名稱',
            'inst_head': '法官囑託事項',
            'sig_label': '法  院  人  員',
            'inst_blank': '（大區塊留白，供法官現場囑託記錄）',
        }
    # 鎮公所調解委員會／自訂機關：表單不出現「法院」「法官」字樣
    return {
        'agency_name': agency_name,
        'title': f'{agency_name}囑託鑑測案件現場囑託事項紀錄表',
        'name_label': '囑託機關',
        'inst_head': '囑託事項',
        'sig_label': '囑  託  機  關  人  員',
        'inst_blank': '（大區塊留白，供現場囑託記錄）',
    }
# ==============================================================================
def preview_court_commission_text(d):
    """產生囑託事項表之純文字即時預覽"""
    lb = _commission_labels(d)
    court_name = lb['agency_name']
    doc_no = d.get('doc_no', '').strip()
    loc_text = d.get('location_text', '').strip()
    time_text = d.get('time_text', '').strip()
    instructions = d.get('instructions', '').strip()

    lines = []
    lines.append(f"【{lb['title']}】".center(64))
    lines.append("=" * 68)
    lines.append(f"{lb['name_label']}：{court_name}")
    lines.append(f"囑託文號：{doc_no}")
    lines.append(f"坐落地號：{loc_text}")
    lines.append(f"現場時間：{time_text}")
    lines.append("-" * 68)
    lines.append("【說明略圖(點之記)】")
    lines.append("（大區塊留白，供現場手繪點之記或黏貼圖面）")
    lines.append("-" * 68)
    lines.append(f"【{lb['inst_head']}】")
    if instructions:
        lines.append(instructions)
    else:
        lines.append(lb['inst_blank'])
    lines.append("-" * 68)
    lines.append(f"簽章欄（右下角）：{lb['sig_label']}              簽章\n                  鑑  測  人  員              簽章")
    return "\n".join(lines)


def generate_court_commission_doc(d, output_path):
    """
    產製【囑託事項表】（囑託機關可選法院／鎮公所調解委員會／自訂，A4 單頁滿頁排版）
    - 說明略圖與囑託事項方框均依標準公文字體填滿 A4 單頁
    - 囑託事項框與最下方簽章區採無縫分離設計，固定囑託機關人員及鑑測人員簽章於方框最右下角
    """
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(16)
    sec.bottom_margin = Mm(16)
    sec.left_margin = Mm(20)
    sec.right_margin = Mm(20)

    for p in doc.paragraphs:
        p._element.getparent().remove(p._element)

    col_dxas = [1400, 3100, 1400, 3738]
    total_w = sum(col_dxas)

    # 7 列表格：
    # 0=標題, 1=囑託機關名稱與文號, 2=坐落地號, 3=時間, 4=說明略圖(點之記), 5=囑託事項上方, 6=囑託機關與鑑測人員簽章固定右下角
    table = doc.add_table(rows=7, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    grid = table._tbl.tblGrid
    grid.clear()
    for w in col_dxas:
        grid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w}"/>'))

    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblW.set(qn('w:w'), str(total_w))
        tblW.set(qn('w:type'), 'dxa')

    # Row 0: 標題 (span 4)
    r0 = table.rows[0]
    cell_title = r0.cells[0]
    for c in r0.cells[1:]:
        cell_title.merge(c)
    lb = _commission_labels(d)
    cell_title.text = lb['title']
    set_cell_font(cell_title, font_name="標楷體", size_pt=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_title.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 1: 囑託機關名稱 (c0), 內容 (c1), 囑託文號 (c2), 內容 (c3)
    r1 = table.rows[1]
    r1.cells[0].text = lb['name_label']
    set_cell_font(r1.cells[0], font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    r1.cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    court_name = lb['agency_name']
    r1.cells[1].text = court_name
    set_cell_font(r1.cells[1], font_name="標楷體", size_pt=12.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    r1.cells[1].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    r1.cells[2].text = "囑託文號"
    set_cell_font(r1.cells[2], font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    r1.cells[2].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    doc_no = d.get('doc_no', '').strip()
    r1.cells[3].text = doc_no
    set_cell_font(r1.cells[3], font_name="標楷體", size_pt=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.1)
    r1.cells[3].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 2: 坐落地號 (span cols 1..3)
    r2 = table.rows[2]
    r2.cells[0].text = "坐落地號"
    set_cell_font(r2.cells[0], font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    r2.cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    cell_loc = r2.cells[1]
    cell_loc.merge(r2.cells[2]).merge(r2.cells[3])
    loc_text = d.get('location_text', '').strip()
    if not loc_text:
        parts = []
        county = d.get('county', '南投縣').strip()
        town = d.get('town', '草屯鎮').strip()
        sec = d.get('section', '').strip()
        subsec = d.get('sub_section', '').strip()
        lno = d.get('land_no', '').strip()
        if county: parts.append(county)
        if town: parts.append(town)
        if sec:
            parts.append(sec if sec.endswith("段") else sec + "段")
        if subsec:
            parts.append(subsec if subsec.endswith("小段") else subsec + "小段")
        if lno:
            parts.append(lno if lno.endswith("地號") else lno + "地號")
        loc_text = " ".join(parts)
    cell_loc.text = loc_text
    set_cell_font(cell_loc, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_loc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 3: 時間 (span cols 1..3)
    r3 = table.rows[3]
    r3.cells[0].text = "時間"
    set_cell_font(r3.cells[0], font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    r3.cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    cell_time = r3.cells[1]
    cell_time.merge(r3.cells[2]).merge(r3.cells[3])
    time_text = d.get('time_text', '').strip()
    if not time_text:
        y = d.get('year', '').strip()
        m = d.get('month', '').strip()
        day = d.get('day', '').strip()
        ampm = d.get('ampm', '').strip()
        hr = d.get('hour', '').strip()
        mi = d.get('minute', '').strip()
        if y or m or day:
            ampm_str = f" {ampm} " if ampm else " "
            time_text = f"{y} 年 {m} 月 {day} 日{ampm_str}{hr} 時 {mi} 分"
    cell_time.text = time_text
    set_cell_font(cell_time, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_time.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Row 4: 說明略圖(點之記) (span 4)
    r4 = table.rows[4]
    cell_map = r4.cells[0]
    for c in r4.cells[1:]:
        cell_map.merge(c)
    cell_map.text = "說明略圖(點之記) :"
    set_cell_font(cell_map, font_name="標楷體", size_pt=13, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, space_before_pt=4, space_after_pt=4)
    cell_map.vertical_alignment = WD_ALIGN_VERTICAL.TOP

    # Row 5: 囑託事項 (span 4, 無下框線以與第 6 列無縫融合)
    r5 = table.rows[5]
    cell_inst = r5.cells[0]
    for c in r5.cells[1:]:
        cell_inst.merge(c)

    p_inst_head = cell_inst.paragraphs[0]
    p_inst_head.text = f"{lb['inst_head']} :"
    p_inst_head.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_inst_head.paragraph_format.space_before = Pt(4)
    p_inst_head.paragraph_format.space_after = Pt(4)
    p_inst_head.paragraph_format.line_spacing = 1.0
    for r in p_inst_head.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(13)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    instructions = d.get('instructions', '').strip()
    if instructions:
        p_inst_body = cell_inst.add_paragraph(instructions)
        p_inst_body.paragraph_format.space_before = Pt(4)
        p_inst_body.paragraph_format.space_after = Pt(4)
        p_inst_body.paragraph_format.line_spacing = 1.15
        for r in p_inst_body.runs:
            r.font.name = "標楷體"
            r.font.size = Pt(12)
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    cell_inst.vertical_alignment = WD_ALIGN_VERTICAL.TOP

    # Row 6: 囑託機關人員與鑑測人員簽章 (span 4, 無上框線, 固定於最右下角)
    r6 = table.rows[6]
    cell_sig = r6.cells[0]
    for c in r6.cells[1:]:
        cell_sig.merge(c)

    p_sig1 = cell_sig.paragraphs[0]
    p_sig1.text = f"{lb['sig_label']}              簽章"
    p_sig1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig1.paragraph_format.space_before = Pt(0)
    p_sig1.paragraph_format.space_after = Pt(6)
    p_sig1.paragraph_format.line_spacing = 1.0
    for r in p_sig1.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(13)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    p_sig2 = cell_sig.add_paragraph("鑑  測  人  員              簽章")
    p_sig2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig2.paragraph_format.space_before = Pt(0)
    p_sig2.paragraph_format.space_after = Pt(4)
    p_sig2.paragraph_format.line_spacing = 1.0
    for r in p_sig2.runs:
        r.font.name = "標楷體"
        r.font.size = Pt(13)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), "標楷體")

    cell_sig.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM

    # 高度設定：確保全表高度約 14300 dxa (~252mm)，完美滿版單頁 A4
    row_heights = [850, 850, 750, 750, 5300, 4700, 1100]
    for ri, h in enumerate(row_heights):
        trPr = table.rows[ri]._tr.get_or_add_trPr()
        trH = trPr.find(qn('w:trHeight'))
        if trH is None:
            trH = parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{h}" w:hRule="atLeast"/>')
            trPr.append(trH)
        else:
            trH.set(qn('w:val'), str(h))
            trH.set(qn('w:hRule'), 'atLeast')

    # 設定邊框：第 0~4 列四邊單線；第 5 列無下線；第 6 列無上線
    for ri in range(5):
        for tc in table.rows[ri]._tr.xpath('./w:tc'):
            tcPr = tc.get_or_add_tcPr()
            b_xml = f"""
            <w:tcBorders {nsdecls('w')}>
              <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            </w:tcBorders>
            """
            tcPr.append(parse_xml(b_xml))

    for tc in table.rows[5]._tr.xpath('./w:tc'):
        tcPr = tc.get_or_add_tcPr()
        b_xml = f"""
        <w:tcBorders {nsdecls('w')}>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tcBorders>
        """
        tcPr.append(parse_xml(b_xml))

    for tc in table.rows[6]._tr.xpath('./w:tc'):
        tcPr = tc.get_or_add_tcPr()
        b_xml = f"""
        <w:tcBorders {nsdecls('w')}>
          <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tcBorders>
        """
        tcPr.append(parse_xml(b_xml))

    for row in table.rows:
        col_idx = 0
        for tc in row._tr.xpath('./w:tc'):
            tcPr = tc.get_or_add_tcPr()
            span_node = tcPr.find(qn('w:gridSpan'))
            span = int(span_node.attrib.get(qn('w:val'))) if span_node is not None else 1
            cell_w = sum(col_dxas[col_idx : col_idx + span])
            col_idx += span
            w_node = tcPr.find(qn('w:tcW'))
            if w_node is not None:
                w_node.set(qn('w:w'), str(cell_w))
                w_node.set(qn('w:type'), 'dxa')
            else:
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{cell_w}" w:type="dxa"/>'))

    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing = Pt(1)
    run_end = p_end.add_run()
    run_end.font.size = Pt(1)

    doc.save(output_path)
    return output_path
