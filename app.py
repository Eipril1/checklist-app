"""
安监部值班检查单 - Railway部署版本
适配Railway平台的Flask应用
"""

from flask import Flask, request, send_file, jsonify, render_template
from flask_cors import CORS
import openpyxl
import os
import tempfile

app = Flask(__name__, static_folder='public', static_url_path='')
CORS(app)

# Excel模板路径
TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), '【2025.7新版】安监部值班检查单.xlsx']

@app.route('/')
def index():
    """返回前端页面"""
    return app.send_static_file('index.html')

@app.route('/api/health')
def health():
    """健康检查"""
    return jsonify({
        'status': 'ok',
        'message': '安监部检查单系统运行中',
        'template_exists': os.path.exists(TEMPLATE_PATH)
    })

@app.route('/api/export', methods=['POST'])
def export_checklist():
    """
    导出检查单Excel
    """
    try:
        data = request.json

        # 验证必填字段
        required_fields = ['checkDate', 'checkTime', 'checkLocation', 'inspector', 'department']
        for field in required_fields:
            if not data.get(field):
                return jsonify({'error': f'缺少必填字段: {field}'}), 400

        # 读取原Excel模板
        wb = openpyxl.load_workbook(TEMPLATE_PATH)

        # 填充封面数据
        cover_sheet = wb['检查单封面']
        cover_sheet['C3'] = data.get('checkObject', '')
        cover_sheet['D3'] = data['department']

        check_datetime = f"{data['checkDate']} {data['checkTime']}"
        cover_sheet['C4'] = check_datetime
        cover_sheet['D4'] = data['checkLocation']

        if data.get('inspector'):
            cover_sheet['A9'] = f"编写人签字：{data['inspector']}              日期：{data['checkDate']}              审核人签字：              日期："

        # 填充检查内容数据
        content_sheet = wb['检查内容']
        check_items = data.get('checkItems', [])

        for idx, item in enumerate(check_items, start=2):
            situation_cell = f'E{idx}'
            if situation_cell in content_sheet:
                content_sheet[situation_cell] = item.get('situation', '')

            conclusion_cell = f'F{idx}'
            if conclusion_cell in content_sheet:
                conclusion = item.get('conclusion', '')
                if conclusion:
                    content_sheet[conclusion_cell] = conclusion

        # 处理问题汇总
        problem_row = 10
        if not data.get('noProblem', True):
            if problem_row in content_sheet:
                content_sheet[f'A{problem_row}'] = '✗ 根据检查单项目进行检查，发现以下问题：'
                content_sheet[f'A{problem_row+1}'] = data.get('problemDetail', '')
        else:
            if problem_row in content_sheet:
                content_sheet[f'A{problem_row}'] = '✓ 根据检查单项目进行检查，未发现问题。'
                content_sheet[f'A{problem_row+1}'] = ''

        # 保存到临时文件
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
        wb.save(temp_file.name)
        temp_file.close()

        # 生成文件名
        filename = f"安监部值班检查单_{data['checkDate']}_{data['inspector']}.xlsx"

        # 发送文件
        return send_file(
            temp_file.name,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500

# Railway会自动设置端口环境变量
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
