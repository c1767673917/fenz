#!/usr/bin/env python3
"""人员抽奖随机分组Web应用"""

import os
import io
import base64
import random
from flask import Flask, render_template, request, jsonify, send_file
from flask_socketio import SocketIO, emit
import openpyxl
import qrcode

# 获取 app.py 所在目录，确保模板和静态文件路径正确
BASE_DIR = os.path.dirname(os.path.realpath(__file__))

app = Flask(__name__,
            template_folder=os.path.join(BASE_DIR, 'templates'),
            static_folder=os.path.join(BASE_DIR, 'static'))
app.config['SECRET_KEY'] = 'lottery_secret_key_2024'
socketio = SocketIO(app, cors_allowed_origins="*")

# 全局数据存储
data = {
    'people': [],           # 所有人员列表 [{'name': '张三', 'gender': '男', 'grouped': False, 'group': None}]
    'groups': [],           # 分组结果 [[person1, person2], [person3, person4]]
    'settings': {
        'mode': 'group_count',  # 'group_count' 或 'people_per_group'
        'value': 4,             # 分组数或每组人数
        'published': False      # 是否已发布
    }
}


def load_default_excel():
    """加载默认的人员.xlsx文件"""
    default_file = os.path.join(BASE_DIR, '人员.xlsx')
    if os.path.exists(default_file):
        try:
            wb = openpyxl.load_workbook(default_file)
            ws = wb.active
            people = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]:
                    name = str(row[0]).strip()
                    gender = str(row[1]).strip() if len(row) > 1 and row[1] else '未知'
                    if gender not in ['男', '女']:
                        gender = '未知'
                    people.append({
                        'name': name,
                        'gender': gender,
                        'grouped': False,
                        'group': None
                    })
            data['people'] = people
            print(f"已加载 {len(people)} 人")
        except Exception as e:
            print(f"加载默认文件失败: {e}")


def calculate_groups():
    """根据设置计算分组"""
    settings = data['settings']
    total = len(data['people'])

    if settings['mode'] == 'group_count':
        group_count = settings['value']
    else:
        people_per_group = settings['value']
        group_count = max(1, (total + people_per_group - 1) // people_per_group)

    # 初始化空分组
    data['groups'] = [[] for _ in range(group_count)]

    # 重置所有人的分组状态
    for person in data['people']:
        person['grouped'] = False
        person['group'] = None


def assign_person_to_group(person_name):
    """将人员分配到组 - 严格保证人数均衡，优化性别比例"""
    person = next((p for p in data['people'] if p['name'] == person_name), None)
    if not person or person['grouped']:
        return False

    if not data['groups']:
        calculate_groups()

    num_groups = len(data['groups'])
    group_sizes = [len(g) for g in data['groups']]
    min_size = min(group_sizes)

    # 规则1：严格只选人数最少的组（保证人数差距 <= 1）
    smallest_groups = [i for i, size in enumerate(group_sizes) if size == min_size]

    # 规则2：在人数最少的组中，选择该性别人数最少的组
    gender = person['gender']
    if gender in ['男', '女']:
        gender_counts = []
        for i in smallest_groups:
            count = sum(1 for p in data['groups'][i] if p['gender'] == gender)
            gender_counts.append((i, count))
        min_gender_count = min(c for _, c in gender_counts)
        final_candidates = [i for i, c in gender_counts if c == min_gender_count]
    else:
        final_candidates = smallest_groups

    # 从符合条件的组中随机选择
    selected_group = random.choice(final_candidates)

    person['grouped'] = True
    person['group'] = selected_group + 1
    data['groups'][selected_group].append(person)

    return True


def get_status():
    """获取当前状态"""
    grouped = [p for p in data['people'] if p['grouped']]
    ungrouped = [p for p in data['people'] if not p['grouped']]

    return {
        'people': data['people'],
        'groups': [[{'name': p['name'], 'gender': p['gender']} for p in g] for g in data['groups']],
        'settings': data['settings'],
        'stats': {
            'total': len(data['people']),
            'grouped': len(grouped),
            'ungrouped': len(ungrouped)
        }
    }


@app.route('/')
def index():
    """管理页面"""
    return render_template('index.html', is_admin=True)


@app.route('/join')
def join():
    """用户加入页面"""
    return render_template('join.html')


@app.route('/api/status')
def api_status():
    """获取当前状态"""
    return jsonify(get_status())


@app.route('/api/upload', methods=['POST'])
def upload_excel():
    """上传Excel文件"""
    if 'file' not in request.files:
        return jsonify({'error': '没有文件'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '没有选择文件'}), 400

    try:
        wb = openpyxl.load_workbook(file)
        ws = wb.active
        people = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                name = str(row[0]).strip()
                gender = str(row[1]).strip() if len(row) > 1 and row[1] else '未知'
                if gender not in ['男', '女']:
                    gender = '未知'
                people.append({
                    'name': name,
                    'gender': gender,
                    'grouped': False,
                    'group': None
                })
        data['people'] = people
        data['groups'] = []
        data['settings']['published'] = False
        socketio.emit('status_update', get_status())
        return jsonify({'success': True, 'count': len(people)})
    except Exception as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/settings', methods=['POST'])
def update_settings():
    """更新设置"""
    settings = request.json
    data['settings']['mode'] = settings.get('mode', 'group_count')
    data['settings']['value'] = int(settings.get('value', 4))
    calculate_groups()
    socketio.emit('status_update', get_status())
    return jsonify({'success': True})


@app.route('/api/publish', methods=['POST'])
def publish():
    """发布分组"""
    if not data['people']:
        return jsonify({'error': '没有人员数据'}), 400

    data['settings']['published'] = True
    calculate_groups()
    socketio.emit('status_update', get_status())
    return jsonify({'success': True})


@app.route('/api/reset', methods=['POST'])
def reset():
    """重置分组"""
    for person in data['people']:
        person['grouped'] = False
        person['group'] = None
    data['groups'] = []
    data['settings']['published'] = False
    socketio.emit('status_update', get_status())
    return jsonify({'success': True})


@app.route('/api/join', methods=['POST'])
def join_group():
    """用户加入分组"""
    if not data['settings']['published']:
        return jsonify({'error': '分组尚未开始'}), 400

    name = request.json.get('name', '').strip()
    if not name:
        return jsonify({'error': '请输入姓名'}), 400

    person = next((p for p in data['people'] if p['name'] == name), None)
    if not person:
        return jsonify({'error': '未找到该姓名，请确认名单中有您的名字'}), 400

    if person['grouped']:
        return jsonify({'error': '您已经分组了', 'group': person['group']}), 400

    success = assign_person_to_group(name)
    if success:
        socketio.emit('status_update', get_status())
        return jsonify({'success': True, 'group': person['group']})
    else:
        return jsonify({'error': '分组失败'}), 400


@app.route('/api/qrcode')
def generate_qrcode():
    """生成二维码"""
    host = request.host_url.rstrip('/')
    url = f"{host}/join"

    qr = qrcode.QRCode(version=1, box_size=10, border=5)
    qr.add_data(url)
    qr.make(fit=True)

    img = qr.make_image(fill_color="black", back_color="white")

    buffer = io.BytesIO()
    img.save(buffer, format='PNG')
    buffer.seek(0)

    return send_file(buffer, mimetype='image/png')


@app.route('/api/random_assign', methods=['POST'])
def random_assign():
    """随机分配所有未分组人员 - 交替分配男女以保证性别均衡"""
    if not data['settings']['published']:
        return jsonify({'error': '请先发布分组'}), 400

    ungrouped = [p for p in data['people'] if not p['grouped']]

    # 按性别分组并分别打乱
    males = [p for p in ungrouped if p['gender'] == '男']
    females = [p for p in ungrouped if p['gender'] == '女']
    others = [p for p in ungrouped if p['gender'] not in ['男', '女']]

    random.shuffle(males)
    random.shuffle(females)
    random.shuffle(others)

    # 交替合并男女，保证分配时男女交替进入各组
    alternating = []
    mi, fi = 0, 0
    while mi < len(males) or fi < len(females):
        if mi < len(males):
            alternating.append(males[mi])
            mi += 1
        if fi < len(females):
            alternating.append(females[fi])
            fi += 1
    alternating.extend(others)

    # 逐个分配
    for person in alternating:
        assign_person_to_group(person['name'])

    socketio.emit('status_update', get_status())
    return jsonify({'success': True})


@socketio.on('connect')
def handle_connect():
    """客户端连接"""
    emit('status_update', get_status())


@socketio.on('request_status')
def handle_request_status():
    """请求状态更新"""
    emit('status_update', get_status())


if __name__ == '__main__':
    load_default_excel()
    print("\n" + "="*50)
    print("人员抽奖随机分组系统已启动！")
    print("管理页面: http://localhost:5001")
    print("用户加入: http://localhost:5001/join")
    print("="*50 + "\n")
    socketio.run(app, host='0.0.0.0', port=5001, debug=True)
