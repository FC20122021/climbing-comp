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
# 数据库配置
# ==========================================
database_url = os.environ.get('DATABASE_URL')
if database_url:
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
    name = db.Column(db.String(50), nullable=False, unique=True)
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
    phone = db.Column(db.String(20), nullable=False) # 去掉了 unique=True 避免冲突报错
    gender = db.Column(db.String(10), nullable=False)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False)
    
    is_captain = db.Column(db.Boolean, default=False)
    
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

# -------------------- 启动初始化 --------------------
with app.app_context():
    try:
        db.create_all()
        try:
            db.session.execute(text('ALTER TABLE team ADD COLUMN slogan VARCHAR(100)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN xiaohongshu VARCHAR(50)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN climbing_freq VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN climbing_years VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN commute_time VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN visit_days VARCHAR(20)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN emergency_contact VARCHAR(100)'))
            db.session.execute(text('ALTER TABLE athlete ADD COLUMN is_captain BOOLEAN DEFAULT FALSE'))
            db.session.commit()
        except Exception:
            db.session.rollback() 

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

# -------------------- 公共路由 --------------------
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
    return render_template('public/signup_entry.html')

@app.route('/signup/create', methods=['GET', 'POST'])
def signup_create():
    if request.method == 'POST':
        team_name = request.form.get('team_name', '').strip()
        team_slogan = request.form.get('team_slogan', '').strip()
        captain_name = request.form.get('captain_name', '').strip()
        captain_phone = request.form.get('captain_phone', '').strip()
        captain_gender = request.form.get('captain_gender', '').strip()
        country_code = request.form.get('country_code', '+86').strip()
        
        xhs = request.form.get('xiaohongshu', '').strip()
        freq = request.form.get('climbing_freq', '').strip()
        years = request.form.get('climbing_years', '').strip()
        commute = request.form.get('commute_time', '').strip()
        days = request.form.get('visit_days', '').strip()
        emergency = request.form.get('emergency_contact', '').strip()

        if not all([team_name, team_slogan, captain_name, captain_phone, captain_gender, freq, years, commute, days, emergency]):
            return render_template('public/signup_create.html', error='请填写所有必填项（小红书可选）')

        if Team.query.filter_by(name=team_name).first():
            return render_template('public/signup_create.html', error='该团队名称已被占用，请换一个')

        full_captain_phone = f'{country_code}{captain_phone}'

        try:
            new_team = Team(
                name=team_name,
                slogan=team_slogan,
                captain_name=captain_name,
                captain_phone=full_captain_phone
            )
            db.session.add(new_team)
            db.session.flush()

            new_captain = Athlete(
                name=captain_name, phone=full_captain_phone, gender=captain_gender,
                team_id=new_team.id, is_captain=True,
                xiaohongshu=xhs, climbing_freq=freq, climbing_years=years,
                commute_time=commute, visit_days=days, emergency_contact=emergency
            )
            db.session.add(new_captain)
            db.session.commit()
            return redirect(url_for('team_dashboard', team_name=team_name))
        except Exception as e:
            db.session.rollback()
            # 【关键修改】直接把错误信息打印到网页和日志中
            error_msg = f"建队失败：{str(e)}"
            print(error_msg)
            return render_template('public/signup_create.html', error=error_msg)

    return render_template('public/signup_create.html')

@app.route('/signup/verify', methods=['POST'])
def signup_verify():
    team_name = request.form.get('team_name', '').strip()
    team = Team.query.filter_by(name=team_name).first()
    if team:
        return redirect(url_for('team_dashboard', team_name=team_name))
    else:
        return render_template('public/signup_entry.html', error='未找到该团队，请确认团队名称是否正确')

# -------------------- 团队专属页面 --------------------
@app.route('/team/<team_name>')
def team_dashboard(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    members = Athlete.query.filter_by(team_id=team.id).all()
    males = sum(1 for m in members if m.gender == '男')
    females = sum(1 for m in members if m.gender == '女')
    total = len(members)
    return render_template('public/team_dashboard.html', team=team, members=members, males=males, females=females, total=total)

@app.route('/team/<team_name>/edit_slogan', methods=['POST'])
def edit_slogan(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    new_slogan = request.form.get('slogan', '').strip()
    if new_slogan:
        team.slogan = new_slogan
        db.session.commit()
    return redirect(url_for('team_dashboard', team_name=team_name))

@app.route('/team/<team_name>/edit_captain', methods=['GET', 'POST'])
def edit_captain(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    captain = Athlete.query.filter_by(team_id=team.id, is_captain=True).first()
    
    if request.method == 'POST':
        captain.xiaohongshu = request.form.get('xiaohongshu', '').strip()
        captain.climbing_freq = request.form.get('climbing_freq', '').strip()
        captain.climbing_years = request.form.get('climbing_years', '').strip()
        captain.commute_time = request.form.get('commute_time', '').strip()
        captain.visit_days = request.form.get('visit_days', '').strip()
        captain.emergency_contact = request.form.get('emergency_contact', '').strip()
        db.session.commit()
        return redirect(url_for('team_dashboard', team_name=team_name))
    return render_template('public/edit_captain.html', team=team, captain=captain)

@app.route('/team/<team_name>/add_member', methods=['GET', 'POST'])
def add_member(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    members = Athlete.query.filter_by(team_id=team.id).all()
    
    if len(members) >= 6:
        return render_template('public/team_dashboard.html', team=team, members=members, error='队伍人数已满6人')
        
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        phone = request.form.get('phone', '').strip()
        gender = request.form.get('gender', '').strip()
        country_code = request.form.get('country_code', '+86').strip()
        xhs = request.form.get('xiaohongshu', '').strip()
        freq = request.form.get('climbing_freq', '').strip()
        years = request.form.get('climbing_years', '').strip()
        commute = request.form.get('commute_time', '').strip()
        days = request.form.get('visit_days', '').strip()
        emergency = request.form.get('emergency_contact', '').strip()

        if not all([name, phone, gender, freq, years, commute, days]):
            return render_template('public/add_member.html', team=team, error='请填写所有必填项')

        full_phone = f'{country_code}{phone}'
        
        if Athlete.query.filter_by(phone=full_phone).first():
            return render_template('public/add_member.html', team=team, error='该手机号已被注册')

        try:
            new_member = Athlete(
                name=name, phone=full_phone, gender=gender, team_id=team.id,
                is_captain=False, xiaohongshu=xhs, climbing_freq=freq,
                climbing_years=years, commute_time=commute, visit_days=days, emergency_contact=emergency
            )
            db.session.add(new_member)
            db.session.commit()
            return redirect(url_for('team_dashboard', team_name=team_name))
        except Exception as e:
            db.session.rollback()
            return render_template('public/add_member.html', team=team, error=f'保存失败：{str(e)}')
            
    return render_template('public/add_member.html', team=team)

# (后面的裁判、后台、导出等代码与原版保持不变，这里为了节省篇幅省略，你可以直接复制你之前的版本)