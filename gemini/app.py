#!/usr/bin/env python3
"""Excel参数对比处理工具 - 新旧文档对比并生成处理结果"""

import os
import sys
import io
import tempfile
from flask import Flask, request, render_template, send_file, jsonify
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from copy import copy

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

# ── 样式常量 ──
GREEN_FILL = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
RED_FONT = Font(color='FF0000')
DEFAULT_FONT = Font(color='000000')
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

PARAM_TYPE_MAP = {'string': 1, 'double': 2, 'number': 3, 'list': 4}


def param_type_to_num(pt):
    return PARAM_TYPE_MAP.get(str(pt).strip().lower(), 1)


def normalize_bibei(val):
    """将 是否必填/必传 统一为 '必填' | '条件必填' | '非必填'"""
    v = str(val).strip()
    if v in ('1', '是', '必填', '必传'):
        return '必填'
    if v in ('2', '条件必填', '条件必传'):
        return '条件必填'
    if v in ('0', '否', '非必填', '非必传'):
        return '非必填'
    return v


def read_sheet1_sections(ws):
    """
    解析Sheet1, 返回三个列表:
      input_rows, decision_reverse_rows, output_rows

    参数层级分类规则:
      - input / regular / workFlowOther / workFlowReverse → 输入参数区域 (A-J列)
      - decisonReverse / workFlowReverse → 反查参数区域 (A-F列)
      - output → 输出参数区域 (A-G列)

    workFlowReverse 同时属于输入参数和反查参数两种区域, 具体归属由
    所在 section 的上下文决定:
      - 若区域中存在 input / regular / workFlowOther 行 → 输入区域
      - 若区域中全部为 workFlowReverse 行 → 反查区域
    """
    INPUT_MARKERS = {'input', 'regular', 'workFlowOther'}
    REVERSE_MARKERS = {'decisonReverse'}

    input_rows = []
    dr_rows = []
    output_rows = []
    current = None

    def _detect_section(start_r):
        """从 start_r 往后查找, 返回 'input' | 'decisonReverse' | 'output' | None"""
        saw_wfr = False  # 是否遇到了 workFlowReverse
        for check_r in range(start_r, min(start_r + 50, ws.max_row + 1)):
            check_val = str(ws.cell(row=check_r, column=1).value or '').strip()
            if not check_val:
                continue
            if check_val in INPUT_MARKERS:
                return 'input'
            elif check_val in REVERSE_MARKERS:
                return 'decisonReverse'
            elif check_val == 'output':
                return 'output'
            elif check_val == 'workFlowReverse':
                saw_wfr = True
                continue  # 模糊类型, 继续找明确标记
            elif check_val == '参数层级':
                # 遇到下一个表头, 若之前只见过 workFlowReverse → 反查区域
                return 'decisonReverse' if saw_wfr else None
        # 到了 sheet 末尾, 同样处理
        return 'decisonReverse' if saw_wfr else None

    for r in range(1, ws.max_row + 1):
        a_val = str(ws.cell(row=r, column=1).value or '').strip()
        if a_val == '参数层级':
            # 遇到表头行, 探测后面的数据区域类型
            current = _detect_section(r + 1)
            continue

        # 未进入任何区域则跳过
        if current is None:
            continue

        # 读取整行数据
        row_data = {}
        for c in range(1, ws.max_column + 1):
            row_data[get_column_letter(c)] = ws.cell(row=r, column=c).value

        if current == 'input':
            row_data['I'] = row_data.get('I', '')  # 备注
            row_data['J'] = row_data.get('J', '')  # 改动
            input_rows.append((r, row_data))
        elif current == 'decisonReverse':
            dr_rows.append((r, row_data))
        elif current == 'output':
            output_rows.append((r, row_data))
    return input_rows, dr_rows, output_rows


def read_sheet2_data(ws):
    """解析Sheet2, 返回 list of dict"""
    rows = []
    for r in range(2, ws.max_row + 1):  # 跳过表头
        code = str(ws.cell(row=r, column=1).value or '').strip()
        if not code:
            continue
        rows.append({
            'row': r,
            '参数编码': code,
            '参数名称': str(ws.cell(row=r, column=2).value or '').strip(),
            '业务含义': str(ws.cell(row=r, column=3).value or '').strip(),
            '参数类型': str(ws.cell(row=r, column=4).value or '').strip(),
            '是否必传': str(ws.cell(row=r, column=5).value or '').strip(),
            '参数获取方式': str(ws.cell(row=r, column=6).value or '').strip(),
            '特征': str(ws.cell(row=r, column=7).value or '').strip(),
        })
    return rows


def build_old_field_set(input_rows, dr_rows, output_rows):
    """收集Sheet1中所有 col B 的值作为老文档字段集"""
    fields = set()
    for _, rd in input_rows:
        v = str(rd.get('B', '')).strip()
        if v:
            fields.add(v)
    for _, rd in dr_rows:
        v = str(rd.get('B', '')).strip()
        if v:
            fields.add(v)
    for _, rd in output_rows:
        v = str(rd.get('B', '')).strip()
        if v:
            fields.add(v)
    return fields


def process(wb):
    """核心处理逻辑, 直接修改传入的 workbook"""
    ws1 = wb['Sheet1']
    ws2 = wb['Sheet2']

    input_rows, dr_rows, output_rows = read_sheet1_sections(ws1)
    new_docs = read_sheet2_data(ws2)
    old_fields = build_old_field_set(input_rows, dr_rows, output_rows)

    # ── Step 1: 标记Sheet2中新增的字段（绿色背景）──
    new_field_codes = []  # 用 list 保持 Sheet2 中的原始顺序
    for nd in new_docs:
        if nd['参数编码'] not in old_fields and nd['参数编码'] not in new_field_codes:
            new_field_codes.append(nd['参数编码'])
            for c in range(1, ws2.max_column + 1):
                ws2.cell(row=nd['row'], column=c).fill = GREEN_FILL

    # ── 构建新字段按编码索引 ──
    new_field_map = {nd['参数编码']: nd for nd in new_docs if nd['参数编码'] in new_field_codes}

    # ── Step 2 & 3 & 4: 在内存中构建Sheet3的数据 ──
    # input section (含表头, A-J列)
    s3_input = []
    # 先加表头行 (用 Sheet1 row 1 的列, 扩展到J)
    header_row = {}
    for c in range(1, 11):
        cl = get_column_letter(c)
        if c <= 8:
            header_row[cl] = ws1.cell(row=1, column=c).value
        elif c == 9:
            header_row[cl] = '备注'
        elif c == 10:
            header_row[cl] = '改动'
    s3_input.append(('header', header_row))

    # 复制原有 input 数据行
    for _, rd in input_rows:
        rd_copy = dict(rd)
        if 'I' not in rd_copy:
            rd_copy['I'] = ''
        if 'J' not in rd_copy:
            rd_copy['J'] = ''
        s3_input.append(('old', rd_copy))

    # ── Step 3: 处理新增字段，追加到 input / dr 列表中 ──
    s3_dr = []
    # decisionReverse 表头 (A-G, 含取值规则)
    dr_header = {}
    # 找到 Sheet1 中 decisionReverse 的表头行
    dr_header_row_num = None
    for r in range(1, ws1.max_row + 1):
        if str(ws1.cell(row=r, column=1).value or '').strip() == '参数层级':
            # check if next data row belongs to reverse lookup section
            for cr in range(r + 1, min(r + 5, ws1.max_row + 1)):
                cr_val = str(ws1.cell(row=cr, column=1).value or '').strip()
                if cr_val in ('decisonReverse', 'workFlowReverse'):
                    dr_header_row_num = r
                    break
            if dr_header_row_num:
                break
    if dr_header_row_num:
        for c in range(1, 8):
            dr_header[get_column_letter(c)] = ws1.cell(row=dr_header_row_num, column=c).value
    s3_dr.append(('header', dr_header))

    for _, rd in dr_rows:
        s3_dr.append(('old', dict(rd)))

    # output section (A-G)
    s3_output = []
    out_header = {}
    out_header_row_num = None
    for r in range(1, ws1.max_row + 1):
        if str(ws1.cell(row=r, column=1).value or '').strip() == '参数层级':
            for cr in range(r + 1, min(r + 5, ws1.max_row + 1)):
                if str(ws1.cell(row=cr, column=1).value or '').strip() == 'output':
                    out_header_row_num = r
                    break
            if out_header_row_num:
                break
    if out_header_row_num:
        for c in range(1, 8):
            out_header[get_column_letter(c)] = ws1.cell(row=out_header_row_num, column=c).value
    s3_output.append(('header', out_header))

    for _, rd in output_rows:
        s3_output.append(('old', dict(rd)))

    # 处理新字段：按规则追加行
    # 获取老数据中 input 区域和反查区域最后一行的参数层级类型, 新增行沿用
    ref_input_type = 'input'
    ref_dr_type = 'decisonReverse'
    for _, rd in reversed(input_rows):
        a = str(rd.get('A', '')).strip()
        if a:
            ref_input_type = a
            break
    for _, rd in reversed(dr_rows):
        a = str(rd.get('A', '')).strip()
        if a:
            ref_dr_type = a
            break

    new_input_appends = []
    new_dr_appends = []

    for code in new_field_codes:
        nd = new_field_map.get(code)
        if not nd:
            continue
        bibei = normalize_bibei(nd['是否必传'])
        obtain = nd['参数获取方式'].strip()

        # 构建 input 行数据
        inp_row = {
            'A': ref_input_type,
            'B': nd['参数编码'],
            'C': nd['参数编码'],
            'D': nd['参数名称'],
            'E': param_type_to_num(nd['参数类型']),
            'F': 0,
            'G': '{}',
            'H': nd['业务含义'],
            'I': nd['特征'],
            'J': '',
            '_bibei': bibei,
            '_obtain': obtain,
        }

        # 构建 decisionReverse 行数据
        dr_row = {
            'A': ref_dr_type,
            'B': nd['参数编码'],
            'C': nd['参数名称'],
            'D': param_type_to_num(nd['参数类型']),
            'E': nd['特征'],
            'F': nd['业务含义'],
            'G': '[]',
            '_bibei': bibei,
            '_obtain': obtain,
        }

        if bibei in ('必填', '条件必填'):
            if obtain == '反查':
                new_input_appends.append(inp_row)
                new_dr_appends.append(dr_row)
                _chang = '新增必填，需配置新流程必填' if bibei == '必填' else '新增条件必填，需配置新流程条件必填'
                inp_row['J'] = _chang
            elif obtain == '透传':
                new_input_appends.append(inp_row)
                _chang = '新增必填，需配置新流程必填' if bibei == '必填' else '新增条件必填，需配置新流程条件必填'
                inp_row['J'] = _chang
            else:
                # 其他获取方式当作透传处理
                new_input_appends.append(inp_row)
                _chang = '新增必填，需配置新流程必填' if bibei == '必填' else '新增条件必填，需配置新流程条件必填'
                inp_row['J'] = _chang
        else:  # 非必填
            if obtain == '反查':
                new_input_appends.append(inp_row)
                new_dr_appends.append(dr_row)
            elif obtain == '透传':
                new_input_appends.append(inp_row)
            else:
                new_input_appends.append(inp_row)

    # 追加新行到列表
    for row in new_input_appends:
        s3_input.append(('new', row))
    for row in new_dr_appends:
        s3_dr.append(('new', row))

    # ── Step 4: 处理已有字段的改动 ──
    # 构建新文档索引: 参数编码 -> {是否必传, ...}
    nd_index = {nd['参数编码']: nd for nd in new_docs}

    def _get_old_bibei_val(row_data):
        v = row_data.get('F')
        if v is None:
            return None
        try:
            return int(v)
        except (ValueError, TypeError):
            return normalize_bibei(v)

    for item in s3_input:
        if item[0] != 'old':  # 只处理老文档已有行，跳过新增行
            continue
        rd = item[1]
        code = str(rd.get('B', '')).strip()
        if not code:
            continue
        old_bibei = _get_old_bibei_val(rd)
        if old_bibei is None:
            continue

        # 判断新文档中是否有此字段
        if code not in nd_index:
            # 新文档无此数据
            if old_bibei == 1 or str(old_bibei).strip() == '必填':
                rd['F'] = 0
                rd['J'] = '老流程必填--新流程无此数据，优化为非必填'
                rd['_red_row'] = True
            elif old_bibei == 2 or str(old_bibei).strip() == '条件必填':
                rd['F'] = 0
                rd['J'] = '老流程条件必填--新流程无此数据，优化为非必填'
                rd['_red_row'] = True
            elif old_bibei == 0 or str(old_bibei).strip() == '非必填':
                rd['J'] = '老流程非必填-新流程无此数据，不变'
            continue

        new_nd = nd_index[code]
        new_bibei = normalize_bibei(new_nd['是否必传'])

        # 4.1 老文档必填
        if old_bibei == 1 or str(old_bibei).strip() == '必填':
            if new_bibei == '必填':
                rd['J'] = '双方都必填，不变'
            else:  # 条件必填 或 非必填
                rd['F'] = 0
                rd['J'] = '老流程必填--新流程条件必填或非必填，优化为非必填'
                rd['_red_row'] = True
        # 4.2 老文档条件必填
        elif old_bibei == 2 or str(old_bibei).strip() == '条件必填':
            rd['F'] = 0
            if new_bibei == '必填':
                rd['J'] = '老流程条件必填--新流程必填，优化为非必填'
            elif new_bibei == '条件必填':
                rd['J'] = '老流程条件必填--新流程条件必填，优化为非必填'
            else:
                rd['J'] = '老流程条件必填--新流程非必填，优化为非必填'
            rd['_red_row'] = True
        # 4.3 老文档非必填
        elif old_bibei == 0 or str(old_bibei).strip() == '非必填':
            if new_bibei == '必填':
                rd['F'] = 0
                rd['J'] = '老流程非必填--新流程必填，优化为非必填'
                rd['_red_row'] = True
            elif new_bibei == '条件必填':
                rd['F'] = 0
                rd['J'] = '老流程非必填--新流程条件必填，优化为非必填'
                rd['_red_row'] = True
            else:  # 新文档非必填
                rd['J'] = '双方都非必填，不变'

    # ── 写入 Sheet3 ──
    if 'Sheet3' in wb.sheetnames:
        del wb['Sheet3']
    ws3 = wb.create_sheet('Sheet3')

    current_row = 1

    def write_section(ws, start_row, rows_data, max_col):
        """将 rows_data 写入 worksheet, 返回下一可用行号"""
        r = start_row
        for typ, rd in rows_data:
            is_red_row = rd.get('_red_row', False)
            for c_idx in range(1, max_col + 1):
                cl = get_column_letter(c_idx)
                cell = ws.cell(row=r, column=c_idx)
                cell.value = rd.get(cl, '')
                cell.border = THIN_BORDER

                # 表头样式
                if typ == 'header':
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                elif typ == 'new':
                    cell.fill = GREEN_FILL

                # 整行红色字体 (Step 4 大部分场景)
                if is_red_row:
                    cell.font = RED_FONT
                # Step 3新增行: 改动列有内容的设红色
                elif typ == 'new' and cl == 'J' and rd.get('J'):
                    if '需配置' in str(rd.get('J', '')):
                        cell.font = RED_FONT
            r += 1
        return r

    current_row = write_section(ws3, current_row, s3_input, 10)
    current_row += 1  # 空行分隔
    current_row = write_section(ws3, current_row, s3_dr, 7)
    current_row += 1
    current_row = write_section(ws3, current_row, s3_output, 7)

    # 设置列宽
    col_widths = {1: 14, 2: 22, 3: 22, 4: 22, 5: 16, 6: 18, 7: 22, 8: 30, 9: 30, 10: 35}
    for c, w in col_widths.items():
        ws3.column_dimensions[get_column_letter(c)].width = w

    return wb


# ── Flask 路由 ──
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/process', methods=['POST'])
def process_upload():
    if 'file' not in request.files:
        return jsonify({'error': '请选择文件'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '请选择文件'}), 400
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': '请上传 .xlsx 或 .xls 文件'}), 400

    try:
        wb = openpyxl.load_workbook(file)
        wb = process(wb)

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='处理结果.xlsx'
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'处理失败: {str(e)}'}), 500


if __name__ == '__main__':
    print("=" * 60)
    print("  Excel参数对比处理工具")
    print("  打开浏览器访问: http://127.0.0.1:5001")
    print("=" * 60)
    app.run(host='127.0.0.1', port=5001, debug=False)
