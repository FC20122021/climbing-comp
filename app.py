# -*- coding: utf-8 -*-
import os
from datetime import datetime, timedelta
from io import BytesIO
from functools import wraps

from flask import Flask, render_template, request, redirect, url_for, session, jsonify, send_file
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from sqlalchemy import text

app = Flask(__name__)

# ==========================================
# 数据库配置（修复了 Render 部署报错的核心部分）
# ==========================================
database_url = os.environ.get('DATABASE_URL')
if database_url:
    # 核心修复：强制使用 psycopg2 驱动，避免新版 SQLAlchemy 自动寻找 psycopg3
    if database_url.startswith('postgres://'):
        database_url = database_url.replace('postgres://', 'postgresql+psycopg2://', 1)
    elif database_url.startswith('postgresql://'):
        database_url = database_url.replace('postgresql://', 'postgresql+psycopg2://', 1)
        
    if 'sslmode' not in database_url:
        separator = '&' if '?' in database_url else '?'
        database_url = database_url + separator + 'sslmode=require'
    app.config['SQLALCHEMY_DATABASE_URI'] = database_url
else:
    db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'instance', 'climbing.db')
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    app.config['SQLALCHEMY_DATABASE_URI'] = f'sqlite:///{db_path}'

app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SECRET_KEY'] = 'your-secret-key-here'

db = SQLAlchemy(app)

# -------------------- 数据模型 --------------------
class Team(db.Model):
    __tablename__ = 'team'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), nullable=False)
    slogan = db.Column(db.String(100), nullable=False)
    captain_name = db.Column(db.String(50), nullable=False)
    captain_phone = db.Column(db.String(20), nullable=False)
    status = db.Column(db.String(20), default='pending')
    created_at = db.Column(db.DateTime, default=datetime.now)
    members = db.relationship('Athlete', backref='team', lazy=True)

class Athlete(db.Model):
    __tablename__ = 'athlete'
    id = db.Column(db.Integer, primary_key=True)
    number = db.Column(db.Integer, nullable=True) 
    name = db.Column(db.String(50), nullable=False) 
    phone = db.Column(db.String(20), nullable=False)
    gender = db.Column(db.String(10), nullable=False)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False)
    
    xiaohongshu = db.Column(db.String(50))
    climbing_freq = db.Column(db.String(20), nullable=False)
    climbing_years = db.Column(db.String(20), nullable=False)
    commute_time = db.Column(db.String(20), nullable=False)
    visit_days = db.Column(db.String(20), nullable=False)
    emergency_contact = db.Column(db.String(100)) 
    
    created_at = db.Column(db.DateTime, default=datetime.now)

class ScoreLog(db.Model):
    __tablename__ = 'score_log'
    id = db.Column(db.Integer, primary_key=True)
    athlete_id = db.Column(db.Integer, db.ForeignKey('athlete.id'), nullable=False)
    route_id = db.Column(db.Integer, nullable=False)
    result = db.Column(db.String(10), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.now)
    status = db.Column(db.String(10), default='valid')
    judge_id = db.Column(db.Integer, db.ForeignKey('judge.id'), nullable=True)
    athlete = db.relationship('Athlete', backref=db.backref('scores', lazy=True))

class Route(db.Model):
    __tablename__ = 'route'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(20), nullable=False)

class Judge(db.Model):
    __tablename__ = 'judge'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(20), default='judge')

class CompetitionState(db.Model):
    __tablename__ = 'competition_state'
    id = db.Column(db.Integer, primary_key=True)
    status = db.Column(db.String(20), default='not_started')
    start_time = db.Column(db.DateTime, nullable=True)
    end_time = db.Column(db.DateTime, nullable=True)
    buffer_end_time = db.Column(db.DateTime, nullable=True)

# -------------------- 启动时初始化数据库及自动补全列 --------------------
with app.app_context():
    try:
        db.create_all()
        # 自动修复旧表结构（补充新增字段）
        try:
            db.session.execute(text('ALTER TABLE team ADD COLUMN slogan VARCHAR(100)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN xiaohongshu VARCHAR(50)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN climbing_freq VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN climbing_years VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN commute_time VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN visit_days VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN emergency_contact VARCHAR(100)'))
            db.session.commit()
        except Exception:
            pass 

        if Judge.query.count() == 0:
            db.session.add(Judge(username='admin', password='admin123', role='admin'))
            db.session.commit()
        if Route.query.count() == 0:
            db.session.add_all([Route(name=f'线路{i}') for i in range(1, 9)])
            db.session.commit()
        if CompetitionState.query.count() == 0:
            db.session.add(CompetitionState(status='not_started'))
            db.session.commit()
    except Exception as e:
        print(f'[init_db] {e}')
        db.session.rollback()

# -------------------- 辅助函数 --------------------
def get_competition_state():
    return CompetitionState.query.first()

def update_competition_status_if_needed():
    state = get_competition_state()
    if not state: return state
    now = datetime.now()
    if state.status == 'running' and state.end_time and now >= state.end_time:
        state.status = 'buffer'
        state.buffer_end_time = now + timedelta(minutes=1)
        db.session.commit()
    elif state.status == 'buffer' and state.buffer_end_time and now >= state.buffer_end_time:
        state.status = 'ended'
        db.session.commit()
    return state

def get_athlete_final_scores(athlete_id):
    logs = ScoreLog.query.filter_by(athlete_id=athlete_id, status='valid').order_by(ScoreLog.created_at.asc()).all()
    route_logs = {}
    for log in logs:
        if log.route_id not in route_logs: route_logs[log.route_id] = []
        route_logs[log.route_id].append(log)
    total_score = 0.0; top_count = 0; zone_count = 0; total_fail_attempts = 0; per_route = {}
    for route_id, log_list in route_logs.items():
        has_top = any(log.result == 'top' for log in log_list)
        has_zone = any(log.result == 'zone' for log in log_list)
        final_result = 'top' if has_top else ('zone' if has_zone else 'fail')
        penalty_attempts = 0
        if final_result == 'top': penalty_attempts = next(i for i, log in enumerate(log_list) if log.result == 'top')
        elif final_result == 'zone': penalty_attempts = next(i for i, log in enumerate(log_list) if log.result == 'zone')
        base_score = 25 if final_result == 'top' else (10 if final_result == 'zone' else 0)
        if final_result == 'top': top_count += 1
        elif final_result == 'zone': zone_count += 1
        route_score = base_score - (penalty_attempts * 0.1)
        total_score += route_score
        total_fail_attempts += sum(1 for log in log_list if log.result == 'fail')
        per_route[route_id] = {'final_result': final_result, 'score': route_score, 'penalty_attempts': penalty_attempts, 'attempts': len(log_list)}
    return {'total_score': round(total_score, 1), 'top_count': top_count, 'zone_count': zone_count, 'total_fail_attempts': total_fail_attempts, 'per_route': per_route}

def get_leaderboard_data():
    athletes = Athlete.query.all(); leaderboard = []
    for athlete in athletes:
        if not ScoreLog.query.filter_by(athlete_id=athlete.id, status='valid').first(): continue
        stats = get_athlete_final_scores(athlete.id)
        leaderboard.append({'athlete_id': athlete.id, 'number': athlete.number, 'name': athlete.name, 'total_score': stats['total_score'], 'top_count': stats['top_count'], 'zone_count': stats['zone_count'], 'total_fail_attempts': stats['total_fail_attempts']})
    leaderboard.sort(key=lambda x: (-x['total_score'], -x['top_count'], -x['zone_count'], x['total_fail_attempts']))
    for idx, item in enumerate(leaderboard): item['rank'] = idx + 1
    return leaderboard

# -------------------- 装饰器 --------------------
def judge_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'judge_id' not in session: return redirect(url_for('judge_login'))
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'judge_id' not in session: return redirect(url_for('judge_login'))
        if session.get('judge_role') != 'admin': return redirect(url_for('judge_dashboard'))
        return f(*args, **kwargs)
    return decorated_function

# -------------------- 页面路由 --------------------
@app.route('/set_language/<lang>')
def set_language(lang):
    if lang in ['zh', 'en']: session['lang'] = lang
    return redirect(request.referrer or url_for('index'))

@app.route('/')
def index():
    if session.get('lang') == 'en': return render_template('public/index_en.html')
    return render_template('public/index.html')

@app.route('/athletes')
def athletes_list():
    teams = Team.query.order_by(Team.created_at.desc()).all()
    if session.get('lang') == 'en': return render_template('public/athletes_en.html', teams=teams)
    return render_template('public/athletes.html', teams=teams)

@app.route('/competitions')
def competitions():
    return render_template('public/competitions.html')

@app.route('/competitions/ale2_women')
def competition_ale2_women():
    return render_template('public/competition_ale2_women.html')

@app.route('/competitions/ale2_opening')
def competition_ale2_opening():
    return render_template('public/competition_ale2_opening.html')

# -------------------- 报名逻辑 --------------------
@app.route('/signup', methods=['GET'])
def signup():
    message = request.args.get('message', '')
    msg_type = request.args.get('type', 'success')
    if session.get('lang') == 'en': return render_template('public/signup_en.html', message=message, msg_type=msg_type)
    return render_template('public/signup.html', message=message, msg_type=msg_type)

@app.route('/signup', methods=['POST'])
def signup_post():
    team_name = request.form.get('team_name', '').strip()
    team_slogan = request.form.get('team_slogan', '').strip()
    captain_name = request.form.get('captain_name', '').strip()
    country_code = request.form.get('country_code', '+86').strip()
    captain_phone = request.form.get('captain_phone', '').strip()
    captain_gender = request.form.get('captain_gender', '').strip()
    
    captain_xhs = request.form.get('captain_xhs', '').strip()
    captain_freq = request.form.get('captain_freq', '').strip()
    captain_years = request.form.get('captain_years', '').strip()
    captain_commute = request.form.get('captain_commute', '').strip()
    captain_days = request.form.get('captain_days', '').strip()
    captain_emergency = request.form.get('captain_emergency', '').strip()
    
    m_names = request.form.getlist('member_name[]')
    m_phones = request.form.getlist('member_phone[]')
    m_genders = request.form.getlist('member_gender[]')
    m_xhs = request.form.getlist('member_xhs[]')
    m_freqs = request.form.getlist('member_freq[]')
    m_years = request.form.getlist('member_years[]')
    m_commutes = request.form.getlist('member_commute[]')
    m_days = request.form.getlist('member_days[]')
    m_emergencies = request.form.getlist('member_emergency[]')
    
    discovery_channel = request.form.get('discovery_channel', '').strip()
    competition_channel = request.form.get('competition_channel', '').strip()
    agree_rule = request.form.get('agree_rule')
    agree_adult = request.form.get('agree_adult')
    agree_health = request.form.get('agree_health')

    # 【校验团队和队长必填项】
    if not all([team_name, team_slogan, captain_name, captain_phone, captain_gender, 
                captain_freq, captain_years, captain_commute, captain_days, captain_emergency,
                discovery_channel, competition_channel]):
        return redirect(url_for('signup', message='报名失败：请完整填写团队信息、队长信息及背景调查（队长紧急联系人必填）', type='error'))

    if country_code == '+86' and (len(captain_phone) != 11 or not captain_phone.isdigit()):
        return redirect(url_for('signup', message='大陆手机号应为11位数字', type='error'))
    elif country_code == '+852' and (len(captain_phone) != 8 or not captain_phone.isdigit()):
        return redirect(url_for('signup', message='香港手机号应为8位数字', type='error'))

    if not agree_rule or not agree_adult or not agree_health:
        return redirect(url_for('signup', message='请勾选同意比赛规则、成年确认以及健康免责声明', type='error'))

    # 组装并校验队员信息
    members = []
    for i in range(len(m_names)):
        n, p, g = m_names[i].strip(), m_phones[i].strip(), m_genders[i].strip()
        f, y, c, d, e = m_freqs[i].strip(), m_years[i].strip(), m_commutes[i].strip(), m_days[i].strip(), m_emergencies[i].strip()
        
        # 【队员紧急联系人(e)选填，不参与校验】
        if not all([n, p, g, f, y, c, d]):
            return redirect(url_for('signup', message=f'报名失败：队员 {i+1} 的信息未填写完整（除小红书昵称、紧急联系人外均为必填）', type='error'))
            
        members.append({
            'name': n, 'phone': p, 'gender': g, 'xhs': m_xhs[i].strip(),
            'freq': f, 'years': y, 'commute': c, 'days': d, 'emergency': e
        })

    full_captain_phone = f'{country_code}{captain_phone}'
    captain_member = {
        'name': captain_name, 'phone': full_captain_phone, 'gender': captain_gender,
        'xhs': captain_xhs, 'freq': captain_freq, 'years': captain_years,
        'commute': captain_commute, 'days': captain_days, 'emergency': captain_emergency
    }
    all_members = [captain_member] + members

    total_members = len(all_members)
    males = sum(1 for m in all_members if m['gender'] == '男')
    females = sum(1 for m in all_members if m['gender'] == '女')

    if total_members < 4 or total_members > 6:
        return redirect(url_for('signup', message=f'报名失败：团队总人数必须为4-6人，当前{total_members}人', type='error'))
    if males < 2 or females < 2:
        return redirect(url_for('signup', message=f'报名失败：团队至少需要2男2女，当前{males}男{females}女', type='error'))

    try:
        new_team = Team(
            name=team_name,
            slogan=team_slogan,
            captain_name=captain_name,
            captain_phone=full_captain_phone
        )
        db.session.add(new_team)
        db.session.flush() 

        for m in all_members:
            db.session.add(Athlete(
                name=m['name'], phone=m['phone'], gender=m['gender'],
                xiaohongshu=m['xhs'], climbing_freq=m['freq'], climbing_years=m['years'],
                commute_time=m['commute'], visit_days=m['days'], emergency_contact=m['emergency'],
                team_id=new_team.id
            ))
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return redirect(url_for('signup', message='报名失败，请检查信息是否重复', type='error'))

    return redirect(url_for('poster'))

@app.route('/poster')
def poster():
    return render_template('public/poster.html')

# -------------------- 裁判/管理后台 --------------------
@app.route('/judge/login', methods=['GET'])
def judge_login():
    if session.get('lang') == 'en': return render_template('auth/judge_login_en.html', error=None)
    return render_template('auth/judge_login.html', error=None)

@app.route('/judge/login', methods=['POST'])
def judge_login_post():
    judge = Judge.query.filter_by(username=request.form.get('username', '').strip()).first()
    if judge and judge.password == request.form.get('password', '').strip():
        session['judge_id'] = judge.id
        session['judge_username'] = judge.username
        session['judge_role'] = judge.role
        return redirect(url_for('admin_control') if judge.role == 'admin' else url_for('judge_dashboard'))
    return render_template('auth/judge_login.html', error='用户名或密码错误')

@app.route('/judge/logout')
def judge_logout():
    session.pop('judge_id', None); session.pop('judge_username', None); session.pop('judge_role', None)
    return redirect(url_for('index'))

@app.route('/judge')
@judge_required
def judge_dashboard():
    routes = Route.query.all()
    return render_template('judge/judge.html', routes=routes, judge_username=session.get('judge_username'))

@app.route('/api/athlete/<int:number>')
@judge_required
def api_get_athlete(number):
    athlete = Athlete.query.filter_by(number=number).first()
    return jsonify({'name': athlete.name, 'id': athlete.id}) if athlete else (jsonify({'error': '选手不存在'}), 404)

@app.route('/api/submit_score', methods=['POST'])
@judge_required
def api_submit_score():
    state = update_competition_status_if_needed()
    if not state or state.status not in ['running', 'buffer']:
        return jsonify({'error': '比赛尚未开始或已结束，无法提交成绩'}), 400
    data = request.get_json()
    route_id, result = data.get('route_id'), data.get('result')
    judge_username = session.get('judge_username', '')
    athlete_number = int(judge_username[5:]) if judge_username.startswith('judge') and judge_username[5:].isdigit() else data.get('athlete_number')
    if not athlete_number or not route_id or result not in ['fail', 'zone', 'top']:
        return jsonify({'error': '参数错误'}), 400
    athlete = Athlete.query.filter_by(number=athlete_number).first()
    if not athlete: return jsonify({'error': '选手不存在'}), 404
    if not Route.query.get(route_id): return jsonify({'error': '线路不存在'}), 404
    if ScoreLog.query.filter_by(athlete_id=athlete.id, route_id=route_id, result='top', status='valid').first():
        return jsonify({'error': '该选手已在该线路完攀'}), 400
    db.session.add(ScoreLog(athlete_id=athlete.id, route_id=route_id, result=result, judge_id=session['judge_id']))
    db.session.commit()
    return jsonify({'success': True, 'message': '成绩已记录'})

@app.route('/api/undo_last', methods=['POST'])
@judge_required
def api_undo_last():
    last_log = ScoreLog.query.filter_by(judge_id=session['judge_id'], status='valid').order_by(ScoreLog.created_at.desc()).first()
    if not last_log: return jsonify({'error': '没有可撤销的记录'}), 404
    last_log.status = 'revoked'
    db.session.commit()
    return jsonify({'success': True, 'message': '已撤销'})

@app.route('/api/leaderboard')
@admin_required
def api_leaderboard():
    return jsonify(get_leaderboard_data())

@app.route('/api/competition_status')
@admin_required
def api_competition_status():
    state = update_competition_status_if_needed()
    if not state: return jsonify({'status': 'not_started', 'remaining_seconds': 0})
    remaining = 0
    if state.status == 'running' and state.end_time: remaining = max(0, int((state.end_time - datetime.now()).total_seconds()))
    elif state.status == 'buffer' and state.buffer_end_time: remaining = max(0, int((state.buffer_end_time - datetime.now()).total_seconds()))
    return jsonify({'status': state.status, 'remaining_seconds': remaining})

@app.route('/leaderboard')
@admin_required
def leaderboard_page():
    return render_template('leaderboard.html')

@app.route('/admin/lottery')
@admin_required
def admin_lottery():
    return render_template('admin/admin_lottery.html', athletes=Athlete.query.filter(Athlete.number.isnot(None)).order_by(Athlete.number).all())

@app.route('/admin/routes', methods=['GET'])
@admin_required
def admin_routes():
    return render_template('admin/admin_routes.html', routes=Route.query.all())

@app.route('/admin/routes', methods=['POST'])
@admin_required
def admin_routes_post():
    name = request.form.get('name', '').strip()
    if name: db.session.add(Route(name=name)); db.session.commit()
    return redirect(url_for('admin_routes'))

@app.route('/admin/signups')
@admin_required
def admin_signups():
    teams = Team.query.order_by(Team.created_at.desc()).all()
    return render_template('admin/admin_signups.html', teams=teams)

@app.route('/admin/approve_team/<int:team_id>', methods=['POST'])
@admin_required
def admin_approve_team(team_id):
    team = Team.query.get_or_404(team_id)
    team.status = 'approved'
    db.session.commit()
    return redirect(url_for('admin_signups'))

@app.route('/admin/export_signups')
@admin_required
def export_signups():
    athletes = Athlete.query.order_by(Athlete.created_at.desc()).all()
    wb = Workbook(); ws = wb.active; ws.title = "报名记录"
    ws.append(['编号', '姓名', '性别', '手机号', '小红书', '攀岩频率', '攀岩年限', '交通耗时', '主要时段', '紧急联系人', '所属团队', '审核状态', '报名时间'])
    for athlete in athletes:
        team_status = '审核中' if (athlete.team and athlete.team.status == 'pending') else ('已通过' if athlete.team else '个人')
        ws.append([
            athlete.number or '', athlete.name, athlete.gender or '', athlete.phone, athlete.xiaohongshu or '',
            athlete.climbing_freq or '', athlete.climbing_years or '', athlete.commute_time or '', athlete.visit_days or '',
            athlete.emergency_contact or '', athlete.team.name if athlete.team else '个人', team_status, 
            athlete.created_at.strftime('%Y-%m-%d %H:%M:%S') if athlete.created_at else ''
        ])
    output = BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, as_attachment=True, download_name='signups.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/admin/import', methods=['GET'])
@admin_required
def admin_import():
    return render_template('admin/admin_import.html')

@app.route('/admin/import', methods=['POST'])
@admin_required
def admin_import_post():
    file = request.files.get('file')
    if not file: return redirect(url_for('admin_import'))
    from openpyxl import load_workbook
    wb = load_workbook(file); ws = wb.active
    updated = 0; skipped = 0; errors = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or len(row) < 2: continue
        raw_number, raw_name = row[0], str(row[1]).strip() if row[1] is not None else ''
        if raw_number is None or raw_name == '':
            errors.append(f"第{row_idx}行：编号或姓名为空，已跳过"); skipped += 1; continue
        try: number = int(raw_number)
        except (ValueError, TypeError):
            errors.append(f"第{row_idx}行：编号 '{raw_number}' 不是有效数字，已跳过"); skipped += 1; continue
        athlete = Athlete.query.filter_by(name=raw_name).first()
        if athlete: athlete.number = number; updated += 1
        else: errors.append(f"第{row_idx}行：姓名 '{raw_name}' 未找到，已跳过"); skipped += 1
    db.session.commit()
    return render_template('admin/admin_import.html', message=f'导入完成：更新 {updated} 条，跳过 {skipped} 条', errors=errors)

@app.route('/admin/control')
@admin_required
def admin_control():
    return render_template('admin/admin_control.html', message=request.args.get('message', ''), msg_type=request.args.get('type', 'success'))

@app.route('/admin/start', methods=['POST'])
@admin_required
def admin_start():
    state = get_competition_state() or CompetitionState()
    if not state.id: db.session.add(state)
    if state.status in ['running', 'buffer']: return redirect(url_for('admin_control', message='比赛已经开始了', type='error'))
    state.status = 'running'; state.start_time = datetime.now(); state.end_time = datetime.now() + timedelta(hours=2); state.buffer_end_time = None
    db.session.commit()
    return redirect(url_for('leaderboard_page'))

@app.route('/admin/create_judge_accounts', methods=['POST'])
@admin_required
def create_judge_accounts():
    created = 0; skipped = 0
    for athlete in Athlete.query.filter(Athlete.number.isnot(None)).all():
        username = f'judge{athlete.number}'
        if Judge.query.filter_by(username=username).first(): skipped += 1; continue
        db.session.add(Judge(username=username, password='ale26666', role='judge')); created += 1
    db.session.commit()
    return redirect(url_for('admin_control', message=f'已创建 {created} 个账号，跳过 {skipped} 个', type='success'))

@app.route('/admin/export_ranking')
@admin_required
def export_ranking():
    wb = Workbook(); ws = wb.active; ws.title = "总排名"
    ws.append(['排名', '选手编号', '姓名', '总积分', 'Top数', 'Zone数'])
    for item in get_leaderboard_data():
        ws.append([item['rank'], item['number'], item['name'], item['total_score'], item['top_count'], item['zone_count']])
    output = BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, as_attachment=True, download_name='ranking.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/admin/export_route_details')
@admin_required
def export_route_details():
    athletes = Athlete.query.all(); routes = Route.query.all()
    wb = Workbook(); ws = wb.active; ws.title = "线路明细"
    ws.append(['选手编号', '姓名'] + [r.name for r in routes])
    for a in athletes:
        stats = get_athlete_final_scores(a.id); row = [a.number, a.name]
        for r in routes:
            info = stats['per_route'].get(r.id)
            row.append(f"{info['final_result']} ({info['score']})" if info else '')
        ws.append(row)
    output = BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, as_attachment=True, download_name='route_details.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/admin/export_logs')
@admin_required
def export_logs():
    logs = ScoreLog.query.order_by(ScoreLog.created_at.asc()).all()
    wb = Workbook(); ws = wb.active; ws.title = "操作日志"
    ws.append(['ID', '选手编号', '姓名', '线路', '结果', '裁判', '时间', '状态'])
    for log in logs:
        a = Athlete.query.get(log.athlete_id); r = Route.query.get(log.route_id); j = Judge.query.get(log.judge_id) if log.judge_id else None
        ws.append([log.id, a.number if a else '', a.name if a else '', r.name if r else '', log.result, j.username if j else '', log.created_at.strftime('%Y-%m-%d %H:%M:%S') if log.created_at else '', log.status])
    output = BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, as_attachment=True, download_name='logs.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)