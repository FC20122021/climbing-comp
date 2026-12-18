# -*- coding: utf-8 -*-
import os
import json
import uuid
from datetime import datetime, timedelta
from io import BytesIO
from functools import wraps

import requests
from flask import Flask, render_template, request, redirect, url_for, session, jsonify, send_file, Response
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from sqlalchemy import text, inspect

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
    status = db.Column(db.String(20), default='draft')  # draft / pending / approved
    proof_images = db.Column(db.Text)  # JSON 数组，存社区群聊截图路径/对象路径
    created_at = db.Column(db.DateTime, default=datetime.now)
    members = db.relationship('Athlete', backref='team', lazy=True)

    def get_proofs(self):
        if not self.proof_images:
            return []
        try:
            data = json.loads(self.proof_images)
            return data if isinstance(data, list) else []
        except Exception:
            return []

class Athlete(db.Model):
    __tablename__ = 'athlete'
    id = db.Column(db.Integer, primary_key=True)
    number = db.Column(db.Integer, nullable=True)
    name = db.Column(db.String(50), nullable=False)
    phone = db.Column(db.String(20), nullable=False)
    gender = db.Column(db.String(10), nullable=False)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False)
    is_captain = db.Column(db.Boolean, default=False)

    xiaohongshu = db.Column(db.String(50))
    climbing_freq = db.Column(db.String(20), nullable=False)
    climbing_years = db.Column(db.String(20), nullable=False)
    commute_time = db.Column(db.String(20), nullable=False)
    visit_days = db.Column(db.String(20), nullable=False)

    emergency_name = db.Column(db.String(50))
    emergency_phone = db.Column(db.String(20))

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

# -------------------- 启动初始化：自动补齐缺失列 --------------------
def auto_sync_schema():
    with app.app_context():
        try:
            db.create_all()
            inspector = inspect(db.engine)
            tables_to_check = {'team': Team, 'athlete': Athlete}

            for table_name, model in tables_to_check.items():
                if not inspector.has_table(table_name):
                    continue
                existing_cols = {c['name'] for c in inspector.get_columns(table_name)}
                for column in model.__table__.columns:
                    if column.name in existing_cols:
                        continue
                    col_type = column.type.compile(dialect=db.engine.dialect)
                    sql = f"ALTER TABLE {table_name} ADD COLUMN IF NOT EXISTS {column.name} {col_type}"
                    try:
                        db.session.execute(text(sql))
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

auto_sync_schema()

# -------------------- 图片上传辅助 --------------------
MAX_PROOF_SIZE = 5 * 1024 * 1024  # 5MB
ALLOWED_EXTS = {'.jpg', '.jpeg', '.png', '.webp'}
ALLOWED_MIMES = {'image/jpeg', 'image/png', 'image/webp'}

def get_supabase_storage_config():
    url = os.environ.get('SUPABASE_URL')
    key = os.environ.get('SUPABASE_SERVICE_KEY')
    bucket = os.environ.get('SUPABASE_BUCKET', 'signup-proofs')
    return url, key, bucket

def upload_proof_file(file_storage):
    """上传单张社区证明图片，返回存储路径。
    配置了 SUPABASE_URL + SUPABASE_SERVICE_KEY 时上传到 Supabase Storage（bucket 内对象路径）。
    未配置且是本地开发（无 DATABASE_URL）时保存到 static/uploads/proofs/。
    """
    ext = os.path.splitext(file_storage.filename or '')[1].lower()
    if ext not in ALLOWED_EXTS:
        raise Exception('仅支持 JPG / PNG / WEBP 格式图片')

    filename = f"{uuid.uuid4().hex}{ext}"
    supabase_url, supabase_key, bucket = get_supabase_storage_config()

    if supabase_url and supabase_key:
        object_path = f"teams/{filename}"
        upload_url = f"{supabase_url.rstrip('/')}/storage/v1/object/{bucket}/{object_path}"
        content_type = file_storage.mimetype
        if content_type not in ALLOWED_MIMES:
            content_type = 'image/jpeg' if ext in ['.jpg', '.jpeg'] else ('image/png' if ext == '.png' else 'image/webp')
        headers = {
            'Authorization': f'Bearer {supabase_key}',
            'apikey': supabase_key,
            'Content-Type': content_type,
            'x-upsert': 'true'
        }
        file_storage.stream.seek(0)
        resp = requests.post(upload_url, headers=headers, data=file_storage.stream.read(), timeout=30)
        if resp.status_code not in (200, 201):
            raise Exception(f'图片上传失败（{resp.status_code}）：{resp.text[:200]}')
        return object_path
    else:
        # 线上环境（有 DATABASE_URL）必须配置 Supabase Storage，避免存到 Render 临时盘丢失
        if os.environ.get('DATABASE_URL'):
            raise Exception('线上环境尚未配置 SUPABASE_URL / SUPABASE_SERVICE_KEY，无法保存审核图片')
        upload_dir = os.path.join(app.root_path, 'static', 'uploads', 'proofs')
        os.makedirs(upload_dir, exist_ok=True)
        save_path = os.path.join(upload_dir, filename)
        file_storage.stream.seek(0)
        file_storage.save(save_path)
        return f"/static/uploads/proofs/{filename}"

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

def check_team_validity(team):
    members = Athlete.query.filter_by(team_id=team.id).all()
    total = len(members)
    males = sum(1 for m in members if m.gender == '男')
    females = sum(1 for m in members if m.gender == '女')
    if total < 4:
        return False, f"当前 {total} 人，还差 {4-total} 人才能达到最低 4 人要求。"
    if total > 6:
        return False, f"当前 {total} 人，超过了 6 人上限。"
    if males < 2 or females < 2:
        return False, f"当前 {males} 男 {females} 女，至少需要 2 男 2 女。"
    return True, "满足提交条件"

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
    athletes = Athlete.query.join(Team).filter(Athlete.team_id.isnot(None)).all()
    leaderboard = []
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
    teams = Team.query.filter(Team.status.in_(['pending', 'approved'])).order_by(Team.created_at.desc()).all()
    if session.get('lang') == 'en': return render_template('public/athletes_en.html', teams=teams)
    return render_template('public/athletes.html', teams=teams)

@app.route('/competitions')
def competitions():
    return render_template('public/competitions.html')

@app.route('/competitions/ale2_women')
def competition_ale2_women():
    return render_template('public/competitions/ale2_women.html')

@app.route('/competitions/ale2_opening')
def competition_ale2_opening():
    return render_template('public/competitions/ale2_opening.html')

# -------------------- 报名逻辑 --------------------
@app.route('/signup', methods=['GET'])
def signup():
    return render_template('public/signup/entry.html')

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
        emergency_name = request.form.get('emergency_name', '').strip()
        emergency_phone = request.form.get('emergency_phone', '').strip()

        if not all([team_name, team_slogan, captain_name, captain_phone, captain_gender, freq, years, commute, days, emergency_name, emergency_phone]):
            return render_template('public/signup/create.html', error='请填写所有必填项（小红书可选），并重新选择社区证明图片。', form_data=request.form)

        if Team.query.filter_by(name=team_name).first():
            return render_template('public/signup/create.html', error='该团队名称已被占用，请换一个', form_data=request.form)

        # 处理社区证明图片（1-3 张，单张 <= 5MB）
        proof_files = [f for f in request.files.getlist('community_proof') if f and f.filename]
        if len(proof_files) < 1:
            return render_template('public/signup/create.html', error='请上传至少 1 张社区群聊截图（最多 3 张），用于证明是已存在的攀岩社区。', form_data=request.form)
        if len(proof_files) > 3:
            return render_template('public/signup/create.html', error='社区群聊截图最多上传 3 张，请重新选择。', form_data=request.form)

        for f in proof_files:
            ext = os.path.splitext(f.filename)[1].lower()
            if ext not in ALLOWED_EXTS:
                return render_template('public/signup/create.html', error='仅支持 JPG / PNG / WEBP 格式的截图。', form_data=request.form)
            f.stream.seek(0, os.SEEK_END)
            size = f.stream.tell()
            f.stream.seek(0)
            if size > MAX_PROOF_SIZE:
                return render_template('public/signup/create.html', error='单张图片不能超过 5MB，请上传正常手机截图即可，无需手动压缩。', form_data=request.form)

        full_captain_phone = f'{country_code}{captain_phone}'
        proof_paths = []
        try:
            for f in proof_files:
                proof_paths.append(upload_proof_file(f))

            new_team = Team(
                name=team_name,
                slogan=team_slogan,
                captain_name=captain_name,
                captain_phone=full_captain_phone,
                status='draft',
                proof_images=json.dumps(proof_paths, ensure_ascii=False)
            )
            db.session.add(new_team)
            db.session.flush()

            new_captain = Athlete(
                name=captain_name, phone=full_captain_phone, gender=captain_gender,
                team_id=new_team.id, is_captain=True,
                xiaohongshu=xhs, climbing_freq=freq, climbing_years=years,
                commute_time=commute, visit_days=days,
                emergency_name=emergency_name, emergency_phone=emergency_phone
            )
            db.session.add(new_captain)
            db.session.commit()
            return redirect(url_for('team_dashboard', team_name=team_name))
        except Exception as e:
            db.session.rollback()
            return render_template('public/signup/create.html', error=f"建队失败：{str(e)}", form_data=request.form)

    return render_template('public/signup/create.html')

@app.route('/signup/verify', methods=['POST'])
def signup_verify():
    team_name = request.form.get('team_name', '').strip()
    team = Team.query.filter_by(name=team_name).first()
    if team:
        return redirect(url_for('team_dashboard', team_name=team_name))
    return render_template('public/signup/entry.html', error='未找到该团队，请确认团队名称是否正确')

# -------------------- 团队专属页面 --------------------
@app.route('/team/<team_name>')
def team_dashboard(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    members = Athlete.query.filter_by(team_id=team.id).all()
    males = sum(1 for m in members if m.gender == '男')
    females = sum(1 for m in members if m.gender == '女')
    total = len(members)
    is_valid, validity_msg = check_team_validity(team)
    submitted = request.args.get('submitted') == '1'
    msg = request.args.get('msg', '')
    error = request.args.get('error', '')

    edit_mode = (request.args.get('edit') == '1') and (team.status == 'draft')

    return render_template('public/signup/team_dashboard.html',
                           team=team, members=members, males=males, females=females, total=total,
                           is_valid=is_valid, validity_msg=validity_msg,
                           submitted=submitted, msg=msg, error=error, edit_mode=edit_mode)

@app.route('/team/<team_name>/submit', methods=['POST'])
def submit_team(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name))
    is_valid, error_msg = check_team_validity(team)
    if not is_valid:
        return redirect(url_for('team_dashboard', team_name=team_name, error=f'无法提交：{error_msg}'))
    team.status = 'pending'
    db.session.commit()
    return redirect(url_for('team_dashboard', team_name=team_name, submitted='1'))

@app.route('/team/<team_name>/withdraw', methods=['POST'])
def withdraw_team(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status == 'pending':
        team.status = 'draft'
        db.session.commit()
        return redirect(url_for('team_dashboard', team_name=team_name, msg='已撤回提交。'))
    return redirect(url_for('team_dashboard', team_name=team_name))

@app.route('/team/<team_name>/withdraw_and_edit', methods=['POST'])
def withdraw_and_edit(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status in ['pending', 'approved']:
        team.status = 'draft'
        db.session.commit()
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1',
                                msg='已撤回报名并进入编辑模式。修改完成后请点击“完成编辑”，然后重新提交审核。'))
    return redirect(url_for('team_dashboard', team_name=team_name, edit='1'))

# -------------------- 修改操作：只有草稿状态可执行 --------------------
@app.route('/team/<team_name>/edit_slogan', methods=['POST'])
def edit_slogan(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name, error='请先点击“编辑队伍信息”并确认撤回后再修改。'))
    new_slogan = request.form.get('slogan', '').strip()
    if new_slogan:
        team.slogan = new_slogan
        db.session.commit()
    return redirect(url_for('team_dashboard', team_name=team_name, edit='1', msg='口号已修改。'))

@app.route('/team/<team_name>/edit_captain', methods=['GET', 'POST'])
def edit_captain(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name, error='请先点击“编辑队伍信息”并确认撤回后再修改。'))
    captain = Athlete.query.filter_by(team_id=team.id, is_captain=True).first()
    if request.method == 'POST':
        captain.xiaohongshu = request.form.get('xiaohongshu', '').strip()
        captain.climbing_freq = request.form.get('climbing_freq', '').strip()
        captain.climbing_years = request.form.get('climbing_years', '').strip()
        captain.commute_time = request.form.get('commute_time', '').strip()
        captain.visit_days = request.form.get('visit_days', '').strip()
        captain.emergency_name = request.form.get('emergency_name', '').strip()
        captain.emergency_phone = request.form.get('emergency_phone', '').strip()
        db.session.commit()
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1', msg='队长信息已修改。'))
    return render_template('public/signup/edit_captain.html', team=team, captain=captain)

@app.route('/team/<team_name>/add_member', methods=['GET', 'POST'])
def add_member(team_name):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name, error='请先点击“编辑队伍信息”并确认撤回后再添加队员。'))
    members = Athlete.query.filter_by(team_id=team.id).all()
    if len(members) >= 6:
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1', error='队伍人数已满6人。'))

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
        emergency_name = request.form.get('emergency_name', '').strip()
        emergency_phone = request.form.get('emergency_phone', '').strip()

        if not all([name, phone, gender, freq, years, commute, days]):
            return render_template('public/signup/add_member.html', team=team, error='请填写所有必填项', form_data=request.form)
        full_phone = f'{country_code}{phone}'
        if Athlete.query.filter(Athlete.phone == full_phone, Athlete.team_id.isnot(None)).first():
            return render_template('public/signup/add_member.html', team=team, error='该手机号已被注册，请检查是否填错', form_data=request.form)

        try:
            new_member = Athlete(
                name=name, phone=full_phone, gender=gender, team_id=team.id,
                is_captain=False, xiaohongshu=xhs, climbing_freq=freq,
                climbing_years=years, commute_time=commute, visit_days=days,
                emergency_name=emergency_name, emergency_phone=emergency_phone
            )
            db.session.add(new_member)
            db.session.commit()
            return redirect(url_for('team_dashboard', team_name=team_name, edit='1', msg='新队员已添加。'))
        except Exception as e:
            db.session.rollback()
            return render_template('public/signup/add_member.html', team=team, error=f'保存失败：{str(e)}', form_data=request.form)
    return render_template('public/signup/add_member.html', team=team)

@app.route('/team/<team_name>/edit_member/<int:member_id>', methods=['GET', 'POST'])
def edit_member(team_name, member_id):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name, error='请先点击“编辑队伍信息”并确认撤回后再修改队员。'))
    member = Athlete.query.get_or_404(member_id)
    if member.team_id != team.id:
        return redirect(url_for('team_dashboard', team_name=team_name))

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
        emergency_name = request.form.get('emergency_name', '').strip()
        emergency_phone = request.form.get('emergency_phone', '').strip()

        if not all([name, phone, gender, freq, years, commute, days]):
            return render_template('public/signup/edit_member.html', team=team, member=member, error='请填写所有必填项', form_data=request.form)
        full_phone = f'{country_code}{phone}'
        existing = Athlete.query.filter(Athlete.phone == full_phone, Athlete.team_id.isnot(None)).first()
        if existing and existing.id != member.id:
            return render_template('public/signup/edit_member.html', team=team, member=member, error='该手机号已被其他队员注册', form_data=request.form)

        try:
            member.name = name
            member.phone = full_phone
            member.gender = gender
            member.xiaohongshu = xhs
            member.climbing_freq = freq
            member.climbing_years = years
            member.commute_time = commute
            member.visit_days = days
            member.emergency_name = emergency_name
            member.emergency_phone = emergency_phone
            if member.is_captain:
                team.captain_name = name
                team.captain_phone = full_phone
            db.session.commit()
            return redirect(url_for('team_dashboard', team_name=team_name, edit='1', msg='队员信息已更新。'))
        except Exception as e:
            db.session.rollback()
            return render_template('public/signup/edit_member.html', team=team, member=member, error=f'保存失败：{str(e)}', form_data=request.form)
    return render_template('public/signup/edit_member.html', team=team, member=member)

@app.route('/team/<team_name>/delete_member/<int:member_id>', methods=['POST'])
def delete_member(team_name, member_id):
    team = Team.query.filter_by(name=team_name).first_or_404()
    if team.status != 'draft':
        return redirect(url_for('team_dashboard', team_name=team_name, error='请先点击“编辑队伍信息”并确认撤回后再删除队员。'))
    member = Athlete.query.get_or_404(member_id)
    if member.team_id != team.id:
        return redirect(url_for('team_dashboard', team_name=team_name))
    if member.is_captain:
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1', error='不能删除队长。'))
    try:
        db.session.delete(member)
        db.session.commit()
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1', msg='队员已删除。'))
    except Exception as e:
        db.session.rollback()
        return redirect(url_for('team_dashboard', team_name=team_name, edit='1', error=f'删除失败：{str(e)}'))

# -------------------- 报名成功海报页 --------------------
@app.route('/poster')
def poster():
    return render_template('public/signup/poster.html')

# -------------------- 裁判登录与打分 --------------------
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
    if session.get('lang') == 'en': return render_template('judge/judge_en.html', routes=routes, judge_username=session.get('judge_username'))
    return render_template('judge/judge.html', routes=routes, judge_username=session.get('judge_username'))

@app.route('/api/athlete/<int:number>')
@judge_required
def api_get_athlete(number):
    athlete = Athlete.query.filter(Athlete.number == number, Athlete.team_id.isnot(None)).first()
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
    athlete = Athlete.query.filter(Athlete.number == athlete_number, Athlete.team_id.isnot(None)).first()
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

# -------------------- 管理后台 --------------------
@app.route('/admin/lottery')
@admin_required
def admin_lottery():
    athletes = Athlete.query.join(Team).filter(Athlete.team_id.isnot(None), Athlete.number.isnot(None)).order_by(Athlete.number).all()
    return render_template('admin/admin_lottery.html', athletes=athletes)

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
    teams = Team.query.filter(Team.status.in_(['pending', 'approved'])).order_by(Team.created_at.desc()).all()
    return render_template('admin/admin_signups.html', teams=teams)

@app.route('/admin/proof/<int:team_id>/<int:idx>')
@admin_required
def admin_proof_image(team_id, idx):
    """管理员查看团队社区证明图片；私有 Bucket 通过服务端 service key 读取。"""
    team = Team.query.get_or_404(team_id)
    proofs = team.get_proofs()
    if idx < 0 or idx >= len(proofs):
        return 'Not found', 404
    path = proofs[idx]

    if path.startswith('/static/'):
        local_path = os.path.join(app.root_path, path.lstrip('/'))
        if os.path.exists(local_path):
            return send_file(local_path)
        return 'Not found', 404

    supabase_url, supabase_key, bucket = get_supabase_storage_config()
    if not supabase_url or not supabase_key:
        return 'Storage not configured', 404

    url = f"{supabase_url.rstrip('/')}/storage/v1/object/{bucket}/{path}"
    headers = {'Authorization': f'Bearer {supabase_key}', 'apikey': supabase_key}
    r = requests.get(url, headers=headers, timeout=30)
    if r.status_code == 200:
        return Response(r.content, mimetype=r.headers.get('Content-Type', 'image/jpeg'))
    return 'Not found', 404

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
    athletes = Athlete.query.join(Team).filter(Team.status.in_(['pending', 'approved'])).order_by(Athlete.created_at.desc()).all()
    wb = Workbook(); ws = wb.active; ws.title = "报名记录"
    ws.append(['编号', '姓名', '性别', '手机号', '小红书', '攀岩频率', '攀岩年限', '来馆交通耗时', '主要时段', '紧急联系人姓名', '紧急联系人电话', '所属团队', '是否为队长', '审核状态', '报名时间'])
    for athlete in athletes:
        if athlete.team:
            status_map = {'draft': '草稿', 'pending': '审核中', 'approved': '已通过'}
            team_status = status_map.get(athlete.team.status, '未知')
        else:
            team_status = '个人'
        ws.append([
            athlete.number or '', athlete.name, athlete.gender or '', athlete.phone, athlete.xiaohongshu or '',
            athlete.climbing_freq or '', athlete.climbing_years or '', athlete.commute_time or '', athlete.visit_days or '',
            athlete.emergency_name or '', athlete.emergency_phone or '', athlete.team.name if athlete.team else '个人', '是' if athlete.is_captain else '否', team_status,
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
        athlete = Athlete.query.join(Team).filter(Athlete.team_id.isnot(None), Athlete.name == raw_name).first()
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
    athletes = Athlete.query.join(Team).filter(Athlete.team_id.isnot(None), Athlete.number.isnot(None)).all()
    for athlete in athletes:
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
    athletes = Athlete.query.join(Team).filter(Athlete.team_id.isnot(None)).all()
    routes = Route.query.all()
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