from flask import Flask, render_template, request, send_file
import openpyxl
import io
import re
import sqlite3
import json
import os
import sys
from datetime import datetime

app = Flask(__name__)

# 适配 PyInstaller --onefile：excel/templates 在 BUNDLE_DIR，db 在 BASE_DIR
if getattr(sys, 'frozen', False):
    BUNDLE_DIR = sys._MEIPASS
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_DIR = BUNDLE_DIR

EXCEL_FILE = os.path.join(BUNDLE_DIR, '除颤器质控2024.6.24陈臻修改.xlsx')
DB_FILE = os.path.join(BASE_DIR, 'records.db')


def init_db():
    """初始化SQLite数据库"""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS records (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        created_at TEXT NOT NULL,
        dept_code TEXT DEFAULT '',
        test_result TEXT DEFAULT '',
        form_data TEXT NOT NULL
    )''')
    conn.commit()
    conn.close()

def get_form_fields():
    """定义表单字段配置"""
    return {
        'basic': {
            'title': '基本信息',
            'fields': [
                {'name': '质检编号', 'row': 2, 'col': 1, 'type': 'text'},
                {'name': '科室、医院编号', 'row': 2, 'col': 10, 'type': 'text'},
                {'name': '品牌型号', 'row': 3, 'col': 1, 'type': 'text'},
                {'name': '出厂序列号', 'row': 3, 'col': 10, 'type': 'text'},
                {'name': '检测人员', 'row': 4, 'col': 1, 'type': 'text'},
                {'name': '测试种类', 'row': 5, 'col': 1, 'type': 'select', 
                 'options': ['周期性检测', '维修后检测', '安装验收检测']},
                {'name': '测试结果（可不选择，导出时自动根据下面填入值判断结果）', 'row': 7, 'col': 3, 'type': 'select', 
                 'options': ['合格', '不合格']},
            ]
        },
        'appearance': {
            'title': '1.1 外观状态',
            'fields': [
                {'name': '外观整洁、无损', 'row': 9, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '导联线', 'row': 10, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '铭牌、计量标签', 'row': 11, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '记录纸', 'row': 12, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '电极板', 'row': 13, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '导电膏', 'row': 14, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
            ]
        },
        'poweron': {
            'title': '1.2 开机检查',
            'layout': 'grid',
            'fields': [
                {'name': '按键功能', 'row': 16, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '系统时间', 'row': 17, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '电池功能', 'row': 18, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
                {'name': '报警功能', 'row': 19, 'col': 1, 'type': 'select', 
                 'options': ['符合', '不符合', '不适用']},
            ]
        },
        'electrical': {
            'title': '二. 电气安全',
            'layout': 'grid2',
            'fields': [
                {'name': '接地电阻(Ω)', 'row': 21, 'col': 13, 'type': 'text', 'ref': '<0.2Ω', 'threshold': 0.2, 'full_width': True},
                {'name': '机壳漏电流NC(uA)', 'row': 22, 'col': 13, 'type': 'text', 'ref': '<100uA', 'threshold': 100},
                {'name': '机壳漏电流SFC(uA)', 'row': 23, 'col': 13, 'type': 'text', 'ref': '<500uA', 'threshold': 500},
                {'name': '患者漏电流NC(uA)', 'row': 24, 'col': 13, 'type': 'text', 'ref': '<100uA', 'threshold': 100},
                {'name': '患者漏电流SFC(uA)', 'row': 25, 'col': 13, 'type': 'text', 'ref': '<500uA', 'threshold': 500},
                {'name': '患者导联漏电流NC(uA)', 'row': 26, 'col': 13, 'type': 'text', 'ref': '<100uA', 'threshold': 100},
                {'name': '患者导联漏电流SFC(uA)', 'row': 27, 'col': 13, 'type': 'text', 'ref': '<500uA', 'threshold': 500},
            ]
        },
        'performance': {
            'title': '三. 性能测试',
            'fields': [
                {'name': '心率精度-实测值(bpm)', 'row': 30, 'col': 10, 'type': 'text', 'ref': '标准值90bpm,误差<±5%', 'standard': 90, 'tolerance': 0.05},
                {'name': '同步运作-延迟时间(ms)', 'row': 31, 'col': 6, 'type': 'text', 'ref': '<60ms'},
                {'name': '能量最大值', 'row': 32, 'col': 6, 'type': 'select', 
                 'options': ['200J', '360J', '其他']},
            ]
        },
        'energy_output': {
            'title': '3.3 除颤能量输出精度',
            'fields': [
                {'name': '设定值10J-测量值', 'row': 34, 'col': 7, 'type': 'text'},
                {'name': '设定值30J-测量值', 'row': 34, 'col': 8, 'type': 'text'},
                {'name': '设定值50J-测量值', 'row': 34, 'col': 9, 'type': 'text'},
                {'name': '设定值100J-测量值', 'row': 34, 'col': 10, 'type': 'text'},
                {'name': '设定值150J-测量值', 'row': 34, 'col': 11, 'type': 'text'},
                {'name': '设定值最大-测量值', 'row': 34, 'col': 12, 'type': 'text'},
            ]
        },
        'energy_loss': {
            'title': '3.4 能量损失率',
            'layout': 'grid1',
            'fields': [
                {'name': '初始能量释放值（可不填，导出时自动填上面最大值）', 'row': 36, 'col': 13, 'type': 'text'},
                {'name': '30秒后能量释放值', 'row': 37, 'col': 13, 'type': 'text'},
            ]
        },
        'battery_test': {
            'title': '四. 单用电池工作时性能测试',
            'layout': 'grid',
            'fields': [
                {'name': '能量值1', 'row': 40, 'col': 7, 'type': 'text'},
                {'name': '能量值2', 'row': 40, 'col': 9, 'type': 'text'},
                {'name': '能量值3', 'row': 40, 'col': 11, 'type': 'text'},
                {'name': '能量值4', 'row': 40, 'col': 13, 'type': 'text'},
                {'name': '充电时间1', 'row': 41, 'col': 7, 'type': 'text', 'ref': '<15s'},
                {'name': '充电时间2', 'row': 41, 'col': 9, 'type': 'text', 'ref': '<15s'},
                {'name': '充电时间3', 'row': 41, 'col': 11, 'type': 'text', 'ref': '<15s'},
                {'name': '充电时间4', 'row': 41, 'col': 13, 'type': 'text', 'ref': '<15s'},
            ]
        }
    }

def load_current_values():
    """初始化表单字段值为空，不从Excel加载原始标签信息"""
    values = {}
    for section in get_form_fields().values():
        for field in section['fields']:
            key = f"{field['row']}_{field['col']}"
            values[key] = ''
    values['5_1'] = '周期性检测'  # 测试种类默认值
    # 1.1 外观状态 & 1.2 开机检查 默认"符合"
    for row in [9, 10, 11, 12, 13, 14, 16, 17, 18, 19]:
        values[f'{row}_1'] = '符合'
    return values


def save_to_db(form_data, test_result=''):
    """将表单数据保存到SQLite数据库"""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    
    # 构建字段名映射
    field_name_map = {}
    for section in get_form_fields().values():
        for field in section['fields']:
            key = f"{field['row']}_{field['col']}"
            field_name_map[key] = field['name']
    
    # 构建可读的记录
    record = {}
    for key, value in form_data.items():
        if key == 'submit':
            continue
        name = field_name_map.get(key, key)
        record[name] = value
    
    dept_code = form_data.get('2_10', '')
    
    c.execute(
        'INSERT INTO records (created_at, dept_code, test_result, form_data) VALUES (?, ?, ?, ?)',
        (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), dept_code, test_result, json.dumps(record, ensure_ascii=False))
    )
    conn.commit()
    conn.close()

def save_excel_data(form_data):
    """保存数据到Excel"""
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    
    # 构建字段类型映射，用于判断是否为select类型
    field_type_map = {}
    for section in get_form_fields().values():
        for field in section['fields']:
            key = f"{field['row']}_{field['col']}"
            field_type_map[key] = field['type']
    
    for key, value in form_data.items():
        if '_' not in key or not value or key == 'submit' or key == '7_3':
            continue
        row, col = key.split('_')
        row = int(row)
        col = int(col)
        
        # 检查是否在合并范围内，如果在则写入起始单元格
        target_row = row
        target_col = col
        for merged_range in ws.merged_cells.ranges:
            if merged_range.min_row <= row <= merged_range.max_row and merged_range.min_col <= col <= merged_range.max_col:
                target_row = merged_range.min_row
                target_col = merged_range.min_col
                break
        
        cell = ws.cell(row=target_row, column=target_col)
        original = cell.value
        field_type = field_type_map.get(key, 'text')
        
        if field_type == 'select' and original and '□' in str(original):
            # 带□的选项：将对应选项附近的□替换为☑（□可能在选项文本前或后）
            original_str = str(original)
            option_pos = original_str.find(value)
            if option_pos != -1:
                search_start = max(0, option_pos - 5)
                search_end = min(len(original_str), option_pos + len(value) + 5)
                nearby = original_str[search_start:search_end]
                box_rel_pos = nearby.find('□')
                if box_rel_pos != -1:
                    box_abs_pos = search_start + box_rel_pos
                    new_value = original_str[:box_abs_pos] + '☑' + original_str[box_abs_pos + 1:]
                else:
                    new_value = value
            else:
                new_value = value
        else:
            if original:
                original_str = str(original)
                # 检测内联填空槽位，如 (实测值:       )bpm 或 (延迟时间测量值:            )ms
                fill_match = re.search(r'\([^)]*(?:实测值|测量值|延迟时间测量值)[:：]\s*\)', original_str)
                if fill_match:
                    insert_pos = fill_match.end() - 1  # 右括号位置
                    new_value = original_str[:insert_pos] + str(value) + original_str[insert_pos:]
                else:
                    new_value = original_str + '：' + str(value)
            else:
                new_value = value
        
        ws.cell(row=target_row, column=target_col, value=new_value)
    
    # 电气安全自动判定：测量值在参考范围内填"符合"，否则填"不符合"
    elec_fields = get_form_fields()['electrical']['fields']
    # 按共享符合/不符合列的合并单元格分组（如行26-27共享同一判定格）
    elec_groups = {}
    for field in elec_fields:
        tr = field['row']
        # 找col 1的合并起始行作为分组key
        group_row = tr
        for merged_range in ws.merged_cells.ranges:
            if merged_range.min_col <= 1 <= merged_range.max_col and merged_range.min_row <= tr <= merged_range.max_row:
                group_row = merged_range.min_row
                break
        elec_groups.setdefault(group_row, []).append(field)
    
    for group_row, fields in elec_groups.items():
        all_pass = True
        has_value = False
        for field in fields:
            key = f"{field['row']}_{field['col']}"
            val = form_data.get(key)
            if val:
                try:
                    if float(val) >= field['threshold']:
                        all_pass = False
                    has_value = True
                except ValueError:
                    pass
        if has_value:
            result = '符合' if all_pass else '不符合'
            tr, tc = group_row, 1 if all_pass else 3
            # 处理合并单元格
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                    tr, tc = merged_range.min_row, merged_range.min_col
                    break
            ws.cell(row=tr, column=tc, value=result)
    
    # 心率精度自动判定：测量值与标准值90bpm对比，误差±5%以内为合格
    hr_field = {'name': '心率精度-实测值(bpm)', 'row': 30, 'col': 10, 'standard': 90, 'tolerance': 0.05}
    hr_key = f"{hr_field['row']}_{hr_field['col']}"
    hr_val = form_data.get(hr_key)
    if hr_val:
        try:
            measured = float(hr_val)
            low = hr_field['standard'] * (1 - hr_field['tolerance'])
            high = hr_field['standard'] * (1 + hr_field['tolerance'])
            result = '合格' if low <= measured <= high else '不合格'
            tr, tc = 30, 1 if result == '合格' else 3
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                    tr, tc = merged_range.min_row, merged_range.min_col
                    break
            ws.cell(row=tr, column=tc, value=result)
        except ValueError:
            pass
    
    # 除颤能量输出精度自动判定：已知最大值后，各设定值与测量值误差<±15%或±4J（取大值）
    energy_max_key = '32_6'
    energy_max_val = form_data.get(energy_max_key)
    max_j = None
    if energy_max_val == '200J':
        max_j = 200
    elif energy_max_val == '360J':
        max_j = 360
    # 其他：无法确定具体J值，跳过
    
    if max_j is not None:
        settings = {7: 10, 8: 30, 9: 50, 10: 100, 11: 150, 12: max_j}
        all_pass = True
        has_data = False
        for col, setting in settings.items():
            key = f'34_{col}'
            val = form_data.get(key)
            if val:
                try:
                    measured = float(val)
                    has_data = True
                    threshold = max(0.15 * setting, 4)
                    if abs(measured - setting) > threshold:
                        all_pass = False
                except ValueError:
                    pass
        if has_data:
            result = '合格' if all_pass else '不合格'
            tr, tc = 34, 1 if result == '合格' else 3
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                    tr, tc = merged_range.min_row, merged_range.min_col
                    break
            ws.cell(row=tr, column=tc, value=result)
    
    # 能量损失率：初始能量值自动填入L34的值，对比30秒后能量值，误差<±15%判定
    initial_key = '34_12'  # 设定值最大-测量值
    loss_30s_key = '37_13'
    initial_val = form_data.get(initial_key)
    if initial_val:
        try:
            initial = float(initial_val)
            # 将初始值填入 I36:N36 (merged, start at 36,9)
            ws.cell(row=36, column=9, value=str(initial))
            loss_30s = form_data.get(loss_30s_key)
            if loss_30s:
                try:
                    val_30s = float(loss_30s)
                    error = abs(val_30s - initial) / initial
                    result = '合格' if error <= 0.15 else '不合格'
                    tr, tc = 37, 1 if result == '合格' else 3
                    for merged_range in ws.merged_cells.ranges:
                        if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                            tr, tc = merged_range.min_row, merged_range.min_col
                            break
                    ws.cell(row=tr, column=tc, value=result)
                except ValueError:
                    pass
        except ValueError:
            pass
    
    # 电池能量最大值来源改为三.性能测试中的能量最大值(32_6)
    battery_max_val = form_data.get('32_6')
    # 将能量最大值写入电池测试区域(38,6)
    if battery_max_val:
        ws.cell(row=38, column=6, value=str(battery_max_val))
    
    # 电池工作能量值判定：与所选最大值对比，误差<±15%，全部通过则合格
    battery_max_j = None
    if battery_max_val == '200J':
        battery_max_j = 200
    elif battery_max_val == '360J':
        battery_max_j = 360
    
    if battery_max_j is not None:
        energy_cols = [7, 9, 11, 13]  # G40, I40, K40, M40
        all_pass = True
        has_data = False
        for col in energy_cols:
            key = f'40_{col}'
            val = form_data.get(key)
            if val:
                try:
                    measured = float(val)
                    has_data = True
                    if abs(measured - battery_max_j) / battery_max_j > 0.15:
                        all_pass = False
                except ValueError:
                    pass
        if has_data:
            result = '合格' if all_pass else '不合格'
            tr, tc = 40, 1 if result == '合格' else 3
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                    tr, tc = merged_range.min_row, merged_range.min_col
                    break
            ws.cell(row=tr, column=tc, value=result)
    
    # 电池充电时间判定：全部<15s则合格
    charge_cols = [7, 9, 11, 13]  # G41, I41, K41, M41
    all_pass = True
    has_data = False
    for col in charge_cols:
        key = f'41_{col}'
        val = form_data.get(key)
        if val:
            try:
                if float(val) >= 15:
                    all_pass = False
                has_data = True
            except ValueError:
                pass
    if has_data:
        result = '合格' if all_pass else '不合格'
        tr, tc = 41, 1 if result == '合格' else 3
        for merged_range in ws.merged_cells.ranges:
            if merged_range.min_row <= tr <= merged_range.max_row and merged_range.min_col <= tc <= merged_range.max_col:
                tr, tc = merged_range.min_row, merged_range.min_col
                break
        ws.cell(row=tr, column=tc, value=result)
    
    # 测试结果自动判定：扫描所有检测项，全部合格/符合则为合格，否则不合格
    overall_fail = False
    has_any_result = False
    # 1. 外观状态 & 开机检查 - 从 form_data 中读取
    for row in [9, 10, 11, 12, 13, 14, 16, 17, 18, 19]:
        val = form_data.get(f'{row}_1', '')
        if val in ('符合', '不符合'):
            has_any_result = True
            if val == '不符合':
                overall_fail = True
                break
    # 2. 电气安全、性能测试、能量精度、能量损失、电池测试 - 扫描工作表
    if not overall_fail:
        fail_cells = [(21,3), (22,3), (24,3), (26,3), (30,3), (34,3), (37,3), (40,3), (41,3)]
        pass_cells = [(21,1), (22,1), (24,1), (26,1), (30,1), (34,1), (37,1), (40,1), (41,1)]
        for r, c in fail_cells:
            try:
                v = ws.cell(row=r, column=c).value
                if v and str(v) in ('不符合', '不合格'):
                    overall_fail = True
                    has_any_result = True
                    break
            except AttributeError:
                pass
        if not overall_fail:
            for r, c in pass_cells:
                try:
                    v = ws.cell(row=r, column=c).value
                    if v and str(v) in ('符合', '合格'):
                        has_any_result = True
                        break
                except AttributeError:
                    pass
    
    # 写入测试结果到 (7,3) — 仅在有检测数据时才写入
    result_text = ''
    if has_any_result:
        result_text = '不合格' if overall_fail else '合格'
        original_7_3 = str(ws.cell(row=7, column=3).value)
        if '□' in original_7_3:
            option_pos = original_7_3.find(result_text)
            if option_pos != -1:
                search_start = max(0, option_pos - 5)
                search_end = min(len(original_7_3), option_pos + len(result_text) + 5)
                nearby = original_7_3[search_start:search_end]
                box_rel_pos = nearby.find('□')
                if box_rel_pos != -1:
                    box_abs_pos = search_start + box_rel_pos
                    new_val = original_7_3[:box_abs_pos] + '☑' + original_7_3[box_abs_pos + 1:]
                    ws.cell(row=7, column=3, value=new_val)
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output, result_text

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        form_data = request.form.to_dict()
        # 删除提交按钮的值
        form_data.pop('submit', None)
        output, test_result = save_excel_data(form_data)
        save_to_db(form_data, test_result)
        dept_info = form_data.get('2_10', '')
        filename = f'除颤器质控记录_{dept_info}_已填写.xlsx' if dept_info else '除颤器质控记录_已填写.xlsx'
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
    
    form_fields = get_form_fields()
    current_values = load_current_values()
    print(f'当前值: {current_values}')  # 调试日志
    return render_template('index.html', form_fields=form_fields, current_values=current_values)

if __name__ == '__main__':
    init_db()
    app.run(host='127.0.0.1', port=8080, debug=False, threaded=True, use_reloader=False)