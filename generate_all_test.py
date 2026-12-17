import os
import sys

base_dir = os.path.dirname(os.path.abspath(__file__))
os.chdir(base_dir)
sys.path.insert(0, base_dir)

import doc_generator

os.makedirs('output', exist_ok=True)

# 1. 退費申請書 (預設空白)
d1_blank = {
    'target_agency': '南投縣草屯地政事務所', 'apply_year': '', 'apply_month': '', 'apply_day': '',
    'reason_reject': False, 'reason_withdraw': False, 'reason_other': False, 'reason_other_desc': '',
    'case_type_soil': False, 'case_rec_y': '', 'case_rec_m': '', 'case_rec_d': '', 'case_no_soil': '',
    'case_type_build': False, 'case_rec_y2': '', 'case_rec_m2': '', 'case_rec_d2': '', 'case_no_build': '',
    'has_reject_date': False, 'reject_y': '', 'reject_m': '', 'reject_d': '',
    'has_survey_date': False, 'survey_y': '', 'survey_m': '', 'survey_d': '',
    'total_refund': '', 'reg_fee': '', 'land_survey_fee': '', 'supply_fee': '',
    'cert_fee': '', 'build_survey_fee': '', 'fine_fee': '', 'other_fee': '',
    'pay_cash': False, 'pay_check': False, 'check_mail': False, 'check_self': False,
    'doc_receipt': False, 'receipt_count': '', 'doc_idcard': False, 'idcard_count': '', 'doc_other': False,
    'app_name': '', 'app_id': '', 'app_addr': '', 'app_tel': '',
    'agent_name': '', 'agent_id': '', 'agent_addr': '', 'agent_tel': '',
    'delegate_agree': '',
    'desc_text': '依據土地複丈費及建築改良物測量費收費標準第8條規定申請退還地政規費。'
}
doc_generator.generate_fee_refund_doc(d1_blank, 'output/1_退費申請書_空白.docx')

# 1. 退費申請書 (範例資料)
d1_sample = {
    'target_agency': '南投縣草屯地政事務所', 'apply_year': '115', 'apply_month': '10', 'apply_day': '20',
    'reason_reject': True, 'reason_withdraw': False, 'reason_other': False, 'reason_other_desc': '',
    'case_type_soil': True, 'case_rec_y': '115', 'case_rec_m': '10', 'case_rec_d': '20', 'case_no_soil': '12345',
    'case_type_build': False, 'case_rec_y2': '', 'case_rec_m2': '', 'case_rec_d2': '', 'case_no_build': '',
    'has_reject_date': False, 'reject_y': '', 'reject_m': '', 'reject_d': '',
    'has_survey_date': False, 'survey_y': '', 'survey_m': '', 'survey_d': '',
    'total_refund': '3200', 'reg_fee': '', 'land_survey_fee': '3200', 'supply_fee': '',
    'cert_fee': '', 'build_survey_fee': '', 'fine_fee': '', 'other_fee': '',
    'pay_cash': True, 'pay_check': False, 'check_mail': False, 'check_self': False,
    'doc_receipt': True, 'receipt_count': '1', 'doc_idcard': True, 'idcard_count': '1', 'doc_other': False,
    'app_name': '王大明', 'app_id': 'L123456789', 'app_addr': '南投縣草屯鎮中正路100號', 'app_tel': '0912-345678',
    'agent_name': '張代理', 'agent_id': 'L987654321', 'agent_addr': '南投縣草屯鎮成功路200號', 'agent_tel': '0922-333444',
    'delegate_agree': True,
    'desc_text': '依據土地複丈費及建築改良物測量費收費標準第8條第1項規定，本所115年10月20日草土字第12345號土地複丈案件駁回，申請人原繳4000元，扣除已支出費用800元，得退還土地複丈費3200元整。'
}
doc_generator.generate_fee_refund_doc(d1_sample, 'output/1_退費申請書_範例.docx')

# 2. 改期複丈簽呈
d2 = {
    'type_land': True, 'type_build': False, 'type_court': False, 'type_other': False, 'type_other_desc': '',
    'rec_soil': True, 'rec_build': False, 'rec_word': '草土',
    'rec_y': '115', 'rec_m': '10', 'rec_d': '01', 'rec_no': '9876',
    'sur_y': '115', 'sur_m': '10', 'sur_d': '20',
    'r_rain': True, 'r_complex': False, 'r_vast': False, 'r_obstacle': False, 'r_toolong': False,
    'r_other': False, 'r_other_desc': '',
    'new_y': '', 'new_m': '', 'new_d': '', 'new_period': '', 'new_hour': '',
    'surveyor': '', 'sign_y': '115', 'sign_m': '10', 'sign_d': '20'
}
doc_generator.generate_survey_reschedule_doc(d2, 'output/2_改期複丈簽呈_範例.docx')

# 3. 溢繳單 (預設空白)
d3_blank = {
    'apply_y': '', 'apply_m': '', 'apply_d': '', 'case_word': '草土', 'case_no': '',
    'payer': '', 'agent': '', 'sub_agent': '', 'rec_word': '草收', 'rec_no': '',
    'reg_fee': '', 'land_survey_fee': '', 'build_survey_fee': '', 'cert_fee': '', 'other_fee': '',
    'refund_fee': '',
    'doc_type_reg': False, 'doc_type_sur': True, 'doc_type_bld': False, 'doc_type_oth': False,
    'copy_count': '1',
    'pay_cash': False, 'pay_check': False, 'check_mail': False, 'check_self': False,
    'delegate_agree': '', 'receiver': '', 'note': '',
    'notify_by_phone': False, 'notify_by_doc': False, 'notify_person': '', 'notify_date': ''
}
doc_generator.generate_yi_refund_doc(d3_blank, 'output/3_溢繳單_空白.docx')

# 3. 溢繳單 (範例資料)
d3_sample = {
    'apply_y': '115', 'apply_m': '10', 'apply_d': '20', 'case_word': '草土', 'case_no': '12345',
    'payer': '王大明', 'agent': '張代理', 'sub_agent': '', 'rec_word': '草收', 'rec_no': '001234',
    'reg_fee': '', 'land_survey_fee': '3200', 'build_survey_fee': '', 'cert_fee': '', 'other_fee': '',
    'refund_fee': '3200',
    'doc_type_reg': False, 'doc_type_sur': True, 'doc_type_bld': False, 'doc_type_oth': False,
    'copy_count': '1',
    'pay_cash': True, 'pay_check': False, 'check_mail': False, 'check_self': False,
    'delegate_agree': 'agree', 'receiver': '王大明',
    'note': '原繳4000元，扣除已支出費用800元，得退3200元整。',
    'notify_by_phone': True, 'notify_by_doc': False, 'notify_person': '', 'notify_date': ''
}
doc_generator.generate_yi_refund_doc(d3_sample, 'output/3_溢繳單_範例.docx')

# 4. 派車單 (空白，新預設值：第二課、測量員、08:00、17:00)
d4_blank = {
    'title': '南投縣草屯地政事務所', 'year': '115', 'month': '10', 'day': '29',
    'section': '第二課', 'job_title': '測量員',
    'applicant': '', 'driver': '', 'license_no': '',
    'passengers': [],
    'depart_time': '08:00', 'return_time': '17:00', 'location': '', 'purpose': '',
    'depart_route': '', 'return_route': '',
    'start_mileage': '', 'end_mileage': '', 'mileage': '', 'fuel_liter': '',
    'note': ''
}
doc_generator.generate_dispatch_doc(d4_blank, 'output/4_派車單_空白.docx')

# 4. 派車單 (範例資料 - 符合新預設值)
d4_sample = {
    'title': '南投縣草屯地政事務所', 'year': '115', 'month': '10', 'day': '29',
    'section': '第二課', 'job_title': '測量員',
    'applicant': '陳玠穎', 'driver': '陳玠穎', 'license_no': '',
    'passengers': ['梁崇智', '周朝琴'],
    'depart_time': '08:00', 'return_time': '17:00',
    'location': '埔里地政事務所宿舍原址',
    'purpose': '參加埔里地政事務所宿舍改建暨托嬰中心新建工程動土典禮及地政業務洽辦',
    'depart_route': '草屯>埔里', 'return_route': '埔里>草屯',
    'start_mileage': '', 'end_mileage': '', 'mileage': '', 'fuel_liter': '',
    'note': ''
}
doc_generator.generate_dispatch_doc(d4_sample, 'output/4_派車單_範例.docx')

# 5. 建物檢查表 (空白)
d5_blank = {
    'title_agency': '南投縣草屯地政事務所',
    'year': '115',
    'date_y': '', 'date_m': '', 'date_d': '',
    'case_y': '', 'case_word': '草建', 'case_no': '',
    'section': '',
    'building_count': '1', 'number_count': '1',
    'has_vector': '',
    'draw_date': '',
    'chk1': True, 'chk2': True, 'chk3': True, 'chk4': True, 'chk5': True,
    'bld_no': '',
    'note': ''
}
doc_generator.generate_building_check_doc(d5_blank, 'output/5_建物檢查表_空白.docx')

# 5. 建物檢查表 (範例資料)
d5_sample = {
    'title_agency': '南投縣草屯地政事務所',
    'year': '115',
    'date_y': '115', 'date_m': '10', 'date_d': '8',
    'case_y': '115', 'case_word': '草建', 'case_no': '32500',
    'section': '新興段',
    'building_count': '1', 'number_count': '1',
    'has_vector': '',
    'draw_date': '',
    'chk1': True, 'chk2': True, 'chk3': True, 'chk4': True, 'chk5': True,
    'bld_no': '1172',
    'note': ''
}
doc_generator.generate_building_check_doc(d5_sample, 'output/5_建物檢查表_範例.docx')

# 6. 法院囑託事項表 (空白)
d6_blank = {
    'court_name': '臺灣南投地方法院',
    'doc_no': '',
    'county': '南投縣',
    'town': '草屯鎮',
    'section': '',
    'sub_section': '',
    'land_no': '',
    'year': '', 'month': '', 'day': '', 'ampm': '上午', 'hour': '', 'minute': '',
    'instructions': ''
}
doc_generator.generate_court_commission_doc(d6_blank, 'output/6_法院囑託事項表_空白.docx')

# 6. 法院囑託事項表 (範例資料)
d6_sample = {
    'court_name': '臺灣南投地方法院',
    'doc_no': '投簡揚民易 115 投檢調 40 字\n第 1159004585 號',
    'county': '南投縣',
    'town': '草屯鎮',
    'section': '碧峰段',
    'sub_section': '',
    'land_no': '266',
    'year': '115', 'month': '08', 'day': '17', 'ampm': '上午', 'hour': '10', 'minute': '00',
    'instructions': ''
}
doc_generator.generate_court_commission_doc(d6_sample, 'output/6_法院囑託事項表_範例.docx')

print('All test docs generated!')
