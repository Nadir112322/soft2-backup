import os
import uuid
from io import BytesIO
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from functools import wraps

from flask import Flask, flash, redirect, render_template, render_template_string, render_template_string, request, session, url_for, send_file, jsonify
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy.exc import IntegrityError, OperationalError
from werkzeug.utils import secure_filename
from werkzeug.security import check_password_hash, generate_password_hash
from openpyxl import Workbook


db = SQLAlchemy()

STUDENT_STATUSES = ['Aktiv', 'Kutuvda', 'To\'xtadi', 'Ketdi', 'Sababsiz', 'Probniy', 'Arxiv']
GROUP_STATUSES = ['Aktiv', 'Kutuv', 'Yakunladi', 'Ketdi', 'Boshqa sabab', 'Arxiv']
PAYMENT_TYPES = ['Naqd', 'Click', 'Terminal']
ADMIN_MODULES = ['dashboard', 'branches', 'admins', 'students', 'payments', 'debtors', 'attendance', 'staff', 'archive', 'settings', 'test', 'reports', 'logs', 'groups', 'finance', 'backdate_payments']
ENDPOINT_MODULE_MAP = {
    'dashboard': 'dashboard',
    'students': 'students',
    'student_profile': 'students',
    'student_edit': 'students',
    'enrollment_edit': 'students',
    'enrollment_archive': 'students',
    'enrollment_delete': 'students',
    'student_archive': 'students',
    'student_restore': 'archive',
    'student_delete': 'students',
    'attendance_admin': 'attendance',
    'payments': 'payments',
    'payment_edit': 'payments',
    'student_quick_edit': 'payments',
    'payment_receipt': 'payments',
    'payment_cancel': 'payments',
    'debtors': 'debtors',
    'debtors_archive_student': 'debtors',
    'staff': 'staff',
    'staff_edit': 'staff',
    'staff_archive': 'staff',
    'staff_restore': 'archive',
    'archive': 'archive',
    'settings_admin': 'settings',
    'groups': 'settings',
    'test': 'test',
    'teacher_attendance': 'attendance',
    'teacher_attendance_mark': 'attendance',
    'supervisor_dashboard': 'dashboard',
    'supervisor_teachers': 'staff',
    'supervisor_attendance': 'attendance',
    'supervisor_finance': ('payments', 'finance'),
    'supervisor_reports': 'reports',
    'director_dashboard': 'dashboard',
    'director_students': 'students',
    'director_payments': 'payments',
    'director_finance': ('payments', 'finance'),
    'director_debtors': 'debtors',
    'director_attendance': 'attendance',
    'director_teachers': 'staff',
    'director_reports': 'reports',
    'director_groups': 'settings',
    'director_admins': 'admins',
    'director_admin_payments': 'payments',
    'director_today': 'payments',
    'director_student_profile': 'students',
    'director_branch_detail': ('dashboard', 'payments', 'finance'),
    'director_payment_edit': ('payments', 'finance'),
    'director_payment_delete': ('payments', 'finance'),
    'director_attendance_edit': 'attendance',
}


class Branch(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(150), nullable=False)
    phone = db.Column(db.String(30), nullable=False)
    manager_name = db.Column(db.String(120), nullable=False)
    status = db.Column(db.String(20), default='Aktiv')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default='admin')
    permissions = db.Column(db.String(255), default='')
    allowed_branches = db.Column(db.Text, default='')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))
    teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'))
    branch = db.relationship('Branch')


class Teacher(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    phone = db.Column(db.String(30), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class Course(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), nullable=False)
    price = db.Column(db.Float, nullable=False)
    months = db.Column(db.Integer, default=1)
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class LessonDay(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(80), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class LessonTime(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(80), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class Group(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), nullable=False)
    teacher_name = db.Column(db.String(120), nullable=False)
    days = db.Column(db.String(50), nullable=False)
    time_range = db.Column(db.String(50), nullable=False)
    status = db.Column(db.String(30), default='Aktiv')
    start_date = db.Column(db.Date)
    note = db.Column(db.String(300), default='')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    age = db.Column(db.Integer)
    phone = db.Column(db.String(30), nullable=False)
    parent_name = db.Column(db.String(120), default='')
    address = db.Column(db.String(255), default='')
    school = db.Column(db.String(255), default='')
    note = db.Column(db.String(255), default='')
    status = db.Column(db.String(30), default='Aktiv')
    course_name = db.Column(db.String(120), default='')
    group_name = db.Column(db.String(120), default='')
    fee = db.Column(db.Float, default=0)
    start_date = db.Column(db.Date)
    end_date = db.Column(db.Date)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    archived_from = db.Column(db.String(40), default='')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class Enrollment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    course_name = db.Column(db.String(120), nullable=False)
    group_name = db.Column(db.String(120), nullable=False)
    fee = db.Column(db.Float, default=0)
    start_date = db.Column(db.Date)
    end_date = db.Column(db.Date)
    status = db.Column(db.String(30), default='Aktiv')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class Payment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_name = db.Column(db.String(120), nullable=False)
    course_name = db.Column(db.String(120), nullable=False)
    amount = db.Column(db.Float, nullable=False)
    payment_type = db.Column(db.String(20), nullable=False)
    payment_month = db.Column(db.String(20), default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    created_by = db.Column(db.Integer, db.ForeignKey('user.id'))
    status = db.Column(db.String(20), default='Aktiv')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class AuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    actor_user_id = db.Column(db.Integer, db.ForeignKey('user.id'))
    action = db.Column(db.String(120), nullable=False)
    target_type = db.Column(db.String(80), nullable=False)
    target_id = db.Column(db.Integer)
    payload = db.Column(db.String(500), default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class Staff(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    age = db.Column(db.Integer)
    phone = db.Column(db.String(30), nullable=False)
    extra_phone = db.Column(db.String(30), default='')
    telegram_user = db.Column(db.String(120), default='')
    position = db.Column(db.String(120), default='')
    languages = db.Column(db.String(120), default='')
    address = db.Column(db.String(255), default='')
    photo_path = db.Column(db.String(255), default='')
    cv_path = db.Column(db.String(255), default='')
    status = db.Column(db.String(20), default='Aktiv')
    archived_from = db.Column(db.String(40), default='')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class DebtCallLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_name = db.Column(db.String(120), nullable=False)
    status = db.Column(db.String(50), nullable=False)
    reminder_at = db.Column(db.DateTime, nullable=False)
    note = db.Column(db.String(255), default='')
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'))


class Attendance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    attendance_date = db.Column(db.Date, nullable=False, index=True)
    status = db.Column(db.String(10), nullable=False, default='present')
    note = db.Column(db.String(255), default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    group_name = db.Column(db.String(120), nullable=False, default='')
    teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'))
    marked_by_user_id = db.Column(db.Integer, db.ForeignKey('user.id'))
    branch_id = db.Column(db.Integer, db.ForeignKey('branch.id'), nullable=False)
    __table_args__ = (db.UniqueConstraint('student_id', 'group_name', 'attendance_date', name='uq_attendance_once_per_day'),)


def parse_date(value):
    if not value:
        return None
    return datetime.strptime(value, '%Y-%m-%d').date()


def last_6_month_labels():
    now = datetime.utcnow().replace(day=1)
    months = []
    for i in range(5, -1, -1):
        d = (now - timedelta(days=32 * i)).replace(day=1)
        months.append(d)
    return months


def build_debtors(students, payments):
    paid_by_student = {s.full_name: 0 for s in students}
    for p in payments:
        paid_by_student[p.student_name] = paid_by_student.get(p.student_name, 0) + p.amount

    debtors = []
    total_debt = 0
    for s in students:
        debt = max((s.fee or 0) - paid_by_student.get(s.full_name, 0), 0)
        if debt > 0:
            debtors.append((s, debt))
            total_debt += debt
    return debtors, total_debt


def enrollment_based_student_count(branch_id):
    enrollment_count = (
        db.session.query(Enrollment)
        .join(Student, Enrollment.student_id == Student.id)
        .filter(Student.branch_id == branch_id)
        .filter(Student.status != 'Arxiv')
        .count()
    )
    students_without_enrollment = (
        db.session.query(Student)
        .outerjoin(Enrollment, Enrollment.student_id == Student.id)
        .filter(Student.branch_id == branch_id)
        .filter(Student.status != 'Arxiv')
        .filter(Enrollment.id.is_(None))
        .count()
    )
    return enrollment_count + students_without_enrollment


def format_money(value):
    try:
        amount = int(round(float(value or 0)))
    except (TypeError, ValueError):
        amount = 0
    return f'{amount:,}'.replace(',', ' ')


def send_telegram_message(text):
    try:
        import requests
    except Exception:
        return False, 'requests kutubxonasi topilmadi'
    token = os.getenv('TELEGRAM_BOT_TOKEN', '').strip()
    chat_id = os.getenv('TELEGRAM_CHAT_ID', '').strip()
    if not token or not chat_id:
        return False, 'telegram sozlanmagan'
    try:
        requests.post(
            f'https://api.telegram.org/bot{token}/sendMessage',
            json={'chat_id': chat_id, 'text': text},
            timeout=8,
        )
        return True, ''
    except Exception as exc:
        return False, str(exc)


def create_app():
    app = Flask(__name__)
    app.config['SECRET_KEY'] = os.getenv('SECRET_KEY', 'dev-secret-change-me')
    app.config['SQLALCHEMY_DATABASE_URI'] = os.getenv('DATABASE_URL', 'sqlite:///crm.db')
    app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
    app.config['UPLOAD_FOLDER'] = os.path.join(app.static_folder, 'uploads')
    db.init_app(app)
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

    @app.context_processor
    def inject_header_context():
        branch_name = 'Barcha filiallar'
        if session.get('branch_id'):
            b = Branch.query.get(session.get('branch_id'))
            branch_name = b.name if b else 'Filial topilmadi'
        perms = session.get('permissions', [])
        return {'header_branch_name': branch_name, 'format_money': format_money, 'admin_permissions': perms}

    @app.template_filter('fmt_dt')
    def fmt_dt(value):
        if not value:
            return '-'
        try:
            return value.strftime('%d-%m-%Y %H:%M')
        except Exception:
            return str(value)

    @app.template_filter('fmt_d')
    def fmt_d(value):
        if not value:
            return '-'
        try:
            return value.strftime('%d-%m-%Y')
        except Exception:
            return str(value)

    def login_required(role=None):
        def decorator(view_func):
            @wraps(view_func)
            def wrapped(*args, **kwargs):
                if 'user_id' not in session:
                    return redirect(url_for('login'))
                if role and session.get('role') != role:
                    flash('Bu sahifaga kirish huquqi yo‘q.', 'warning')
                    return redirect(url_for('home'))
                if session.get('role') in ['admin', 'supervisor', 'director']:
                    module = ENDPOINT_MODULE_MAP.get(request.endpoint or '')
                    perms = get_effective_permissions()
                    if module:
                        allowed_modules = set(module) if isinstance(module, (list, tuple, set)) else {module}
                        if allowed_modules.isdisjoint(perms):
                            flash('Bu bo‘lim sizga yopiq.', 'warning')
                            fallback_endpoint = first_allowed_endpoint(perms)
                            return redirect(url_for(fallback_endpoint))
                return view_func(*args, **kwargs)
            return wrapped

        return decorator

    def log_action(action, target_type, target_id=None, payload=''):
        try:
            entry = AuditLog(
                actor_user_id=session.get('user_id'),
                action=action,
                target_type=target_type,
                target_id=target_id,
                payload=(payload or '')[:500],
            )
            db.session.add(entry)
            db.session.commit()
        except Exception:
            db.session.rollback()


    def permission_label(module):
        labels = {
            'dashboard': 'Dashboard',
            'students': "O‘quvchilar",
            'payments': "To‘lovlar",
            'debtors': 'Qarzdorlar',
            'attendance': 'Davomat',
            'staff': 'Ustozlar/Hodimlar',
            'archive': 'Arxiv',
            'settings': 'Sozlamalar',
            'test': 'Test',
            'reports': 'Hisobotlar',
            'branches': 'Filiallar',
            'admins': 'Adminlar',
            'logs': 'Loglar',
            'finance': 'Moliya',
            'backdate_payments': 'Eski sana bilan to‘lov'
        }
        return labels.get(module, module)

    def get_effective_permissions():
        role = session.get('role')
        if role not in ['admin', 'supervisor', 'director']:
            return set(ADMIN_MODULES)
        raw = session.get('permissions', [])
        if isinstance(raw, str):
            raw = [x.strip() for x in raw.split(',') if x.strip()]
        perms = set(raw or [])
        if perms:
            return perms
        if role == 'admin':
            return set(ADMIN_MODULES)
        return set()

    def first_allowed_endpoint(perms):
        if session.get('role') == 'supervisor':
            module_to_endpoint = {
                'dashboard': 'supervisor_dashboard',
                'students': 'supervisor_finance',
                'payments': 'supervisor_finance',
                'debtors': 'supervisor_reports',
                'attendance': 'supervisor_attendance',
                'staff': 'supervisor_teachers',
                'reports': 'supervisor_reports',
                'finance': 'supervisor_finance',
            }
            for module in ADMIN_MODULES:
                if module in perms:
                    return module_to_endpoint.get(module, 'supervisor_dashboard')
            return 'supervisor_dashboard'

        if session.get('role') == 'director':
            module_to_endpoint = {
                'dashboard': 'director_dashboard',
                'students': 'director_students',
                'payments': 'director_finance',
                'finance': 'director_finance',
                'debtors': 'director_debtors',
                'attendance': 'director_attendance',
                'staff': 'director_teachers',
                'test': 'director_dashboard',
                'reports': 'director_reports',
            }
            for module in ADMIN_MODULES:
                if module in perms:
                    return module_to_endpoint.get(module, 'director_dashboard')
            return 'director_dashboard'

        module_to_endpoint = {
            'dashboard': 'dashboard',
            'students': 'students',
            'payments': 'payments',
            'debtors': 'debtors',
            'attendance': 'attendance_admin',
            'staff': 'staff',
            'archive': 'archive',
            'settings': 'settings_admin',
        }
        for module in ADMIN_MODULES:
            if module in perms:
                return module_to_endpoint.get(module, 'dashboard')
        return 'dashboard'

    def current_branch_id():
        if session.get('role') == 'super_admin':
            return request.args.get('branch_id', type=int)
        return session.get('branch_id')

    def parse_allowed_branch_ids(user=None):
        raw = (user.allowed_branches or '') if user else ''
        ids = []
        for x in raw.split(','):
            x = x.strip()
            if x.isdigit():
                ids.append(int(x))
        return ids

    def course_group_from_form(branch_id, course_key='course_id', group_key='group_id'):
        course = Course.query.filter_by(id=request.form.get(course_key, type=int), branch_id=branch_id).first()
        group = Group.query.filter_by(id=request.form.get(group_key, type=int), branch_id=branch_id).first()
        return course, group

    def add_enrollment_for_student(student, course, group, fee=None, start_date=None, end_date=None, status='Aktiv'):
        if not course or not group:
            return None
        enrollment = Enrollment(
            student_id=student.id,
            course_name=course.name,
            group_name=group.name,
            fee=(fee if fee is not None else course.price) or 0,
            start_date=start_date,
            end_date=end_date,
            status=status or 'Aktiv',
        )
        db.session.add(enrollment)
        return enrollment

    @app.route('/bootstrap')
    def bootstrap():
        token = request.args.get('token', '')
        expected = os.getenv('BOOTSTRAP_TOKEN', '')
        if not expected or token != expected:
            return 'Forbidden', 403
        db.create_all()
        if not Branch.query.first():
            branch = Branch(name='Chilonzor filiali', phone='+998901234567', manager_name='Ali Valiyev')
            db.session.add(branch)
            db.session.flush()
            super_admin = User(
                full_name='Boshqaruvchi Admin',
                username='superadmin',
                role='super_admin',
                permissions='',
                password_hash=generate_password_hash(os.getenv('SUPERADMIN_PASSWORD', 'admin123')),
            )
            admin = User(
                full_name='Oddiy Admin',
                username='admin',
                role='admin',
                permissions=','.join(ADMIN_MODULES),
                branch_id=branch.id,
                password_hash=generate_password_hash(os.getenv('ADMIN_PASSWORD', 'admin123')),
            )
            db.session.add_all([super_admin, admin])
            db.session.commit()
        return 'Bootstrap done'

    @app.get('/health')
    def health():
        return {'status': 'ok'}

    @app.route('/')
    def home():
        if 'user_id' not in session:
            return redirect(url_for('login'))
        if session.get('role') == 'super_admin':
            return redirect(url_for('super_dashboard'))
        if session.get('role') == 'teacher':
            return redirect(url_for('teacher_attendance'))
        if session.get('role') == 'supervisor':
            return redirect(url_for('supervisor_dashboard'))
        if session.get('role') == 'director':
            return redirect(url_for('director_dashboard'))
        return redirect(url_for('dashboard'))

    @app.route('/login', methods=['GET', 'POST'])
    def login():
        if request.method == 'POST':
            user = User.query.filter_by(username=request.form['username'].strip()).first()
            if user and check_password_hash(user.password_hash, request.form['password']):
                session['user_id'] = user.id
                session['role'] = user.role
                session['full_name'] = user.full_name
                session['branch_id'] = user.branch_id
                perms = [x.strip() for x in (user.permissions or '').split(',') if x.strip()]
                session['permissions'] = perms
                return redirect(url_for('home'))
            flash('Login yoki parol xato', 'danger')
        return render_template('login.html')

    @app.route('/logout')
    def logout():
        session.clear()
        return redirect(url_for('login'))


    def can_backdate_payments():
        role = session.get('role')
        if role in ['super_admin', 'superadmin']:
            return True
        perms = get_effective_permissions()
        return 'backdate_payments' in perms

    def enforce_payment_date_permission(payment_date_value):
        if can_backdate_payments():
            return True
        if not payment_date_value:
            return True
        try:
            selected = datetime.strptime(payment_date_value, '%Y-%m-%d').date()
        except Exception:
            return True
        today = datetime.now().date()
        return selected >= today


    @app.context_processor
    def inject_payment_permissions():
        user = User.query.get(session.get('user_id')) if session.get('user_id') else None
        perms = set(x.strip() for x in (user.permissions or '').split(',') if x.strip()) if user else set()
        can_backdate = session.get('role') in ['super_admin','superadmin'] or 'backdate_payments' in perms
        return {
            'can_backdate_payments': can_backdate,
            'current_date': datetime.now(ZoneInfo('Asia/Tashkent')).strftime('%Y-%m-%d')
        }

    @app.route('/admin/dashboard')
    @login_required('admin')
    def dashboard():
        branch_id = current_branch_id()
        user_id = session.get('user_id')
        stats = {
            'students': enrollment_based_student_count(branch_id),
            'groups': Group.query.filter_by(branch_id=branch_id).count(),
            'teachers': Teacher.query.filter_by(branch_id=branch_id).count(),
            'staff': Staff.query.filter_by(branch_id=branch_id).count(),
        }
        all_branch_payments = Payment.query.filter_by(branch_id=branch_id).filter(Payment.status != 'Arxiv').all()
        admin_payments = Payment.query.filter_by(branch_id=branch_id, created_by=user_id).filter(Payment.status != 'Arxiv').all()
        today = datetime.now(ZoneInfo('Asia/Tashkent')).date()
        today_admin_payments = [p for p in admin_payments if p.created_at and p.created_at.date() == today]
        cash = sum(p.amount for p in today_admin_payments if p.payment_type == 'Naqd')
        click = sum(p.amount for p in today_admin_payments if p.payment_type == 'Click')
        terminal = sum(p.amount for p in today_admin_payments if p.payment_type == 'Terminal')

        month_points = last_6_month_labels()
        month_labels = [m.strftime('%b %Y') for m in month_points]
        income_values = []
        debt_values = []
        students = Student.query.filter_by(branch_id=branch_id).all()
        for m in month_points:
            m_start = m
            m_end = (m + timedelta(days=32)).replace(day=1)
            m_payments = [p for p in admin_payments if m_start <= p.created_at < m_end]
            income_values.append(round(sum(p.amount for p in m_payments), 2))

            total_debt = 0
            for s in students:
                paid = sum(p.amount for p in all_branch_payments if p.student_name == s.full_name and p.created_at < m_end)
                total_debt += max((s.fee or 0) - paid, 0)
            debt_values.append(round(total_debt, 2))

        return render_template(
            'dashboard_admin.html',
            stats=stats,
            cash=cash,
            click=click,
            terminal=terminal,
            total=cash + click + terminal,
            month_labels=month_labels,
            income_values=income_values,
            debt_values=debt_values,
        )

    @app.route('/admin/students', methods=['GET', 'POST'])
    @login_required('admin')
    def students():
        branch_id = current_branch_id()
        if request.method == 'POST':
            course, group = course_group_from_form(branch_id)
            if not course or not group:
                flash('Kurs va guruhni to‘g‘ri tanlang.', 'warning')
                return redirect(url_for('students'))

            fee = request.form.get('fee', type=float)
            s = Student(
                full_name=request.form['full_name'].strip(),
                age=request.form.get('age', type=int),
                phone=request.form['phone'].strip(),
                parent_name=request.form.get('parent_name', '').strip(),
                address=request.form.get('address', '').strip(),
                school=request.form.get('school', '').strip(),
                note=request.form.get('note', '').strip(),
                status=request.form.get('status', 'Aktiv'),
                course_name=course.name,
                group_name=group.name,
                fee=(fee if fee is not None else course.price) or 0,
                start_date=parse_date(request.form.get('start_date')),
                end_date=parse_date(request.form.get('end_date')),
                branch_id=branch_id,
            )
            db.session.add(s)
            db.session.flush()
            add_enrollment_for_student(s, course, group, s.fee, s.start_date, s.end_date, s.status)

            extra_courses = request.form.getlist('extra_course_id[]')
            extra_groups = request.form.getlist('extra_group_id[]')
            extra_fees = request.form.getlist('extra_fee[]')
            extra_starts = request.form.getlist('extra_start_date[]')
            extra_ends = request.form.getlist('extra_end_date[]')
            extra_statuses = request.form.getlist('extra_status[]')
            for i, course_id in enumerate(extra_courses):
                group_id = extra_groups[i] if i < len(extra_groups) else ''
                if not course_id or not group_id:
                    continue
                c = Course.query.filter_by(id=int(course_id), branch_id=branch_id).first() if str(course_id).isdigit() else None
                g = Group.query.filter_by(id=int(group_id), branch_id=branch_id).first() if str(group_id).isdigit() else None
                try:
                    e_fee = float(extra_fees[i]) if i < len(extra_fees) and extra_fees[i] else (c.price if c else 0)
                except ValueError:
                    e_fee = c.price if c else 0
                add_enrollment_for_student(
                    s, c, g, e_fee,
                    parse_date(extra_starts[i]) if i < len(extra_starts) else None,
                    parse_date(extra_ends[i]) if i < len(extra_ends) else None,
                    extra_statuses[i] if i < len(extra_statuses) and extra_statuses[i] else 'Aktiv',
                )

            db.session.commit()
            log_action('student_created', 'student', s.id, f'name={s.full_name};branch={branch_id}')
            flash('O‘quvchi saqlandi.', 'success')
            return redirect(url_for('students'))

        q = request.args.get('q', '').strip()
        date_from = request.args.get('date_from', '').strip()
        date_to = request.args.get('date_to', '').strip()
        status = request.args.get('status', '').strip()
        selected_group = request.args.get('group', '').strip()
        query = Student.query.filter_by(branch_id=branch_id)
        if q:
            query = query.filter(Student.full_name.ilike(f'%{q}%'))
        if date_from:
            query = query.filter(Student.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
        if date_to:
            query = query.filter(Student.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
        if status:
            query = query.filter(Student.status == status)
        if selected_group:
            enrollment_ids = [e.student_id for e in Enrollment.query.filter_by(group_name=selected_group).all()]
            query = query.filter(db.or_(Student.group_name == selected_group, Student.id.in_(enrollment_ids)))

        students_data = query.order_by(Student.id.desc()).all()
        student_rows = []
        for s in students_data:
            enrollments = Enrollment.query.filter_by(student_id=s.id).all()
            active_enrollments = [e for e in enrollments if (e.status or 'Aktiv') != 'Arxiv']
            summa = sum((e.fee or 0) for e in active_enrollments) or (s.fee or 0)
            group_names = [e.group_name for e in active_enrollments if e.group_name]
            student_rows.append({
                'student': s,
                'summa': summa,
                'skidka': 0,
                'group_display': ', '.join(dict.fromkeys(group_names)) or s.group_name or '-',
            })

        groups = Group.query.filter_by(branch_id=branch_id).order_by(Group.name.asc()).all()
        selected_group_count = sum(1 for row in student_rows if selected_group and selected_group in (row['group_display'] or ''))
        return render_template(
            'students.html',
            student_rows=student_rows,
            statuses=STUDENT_STATUSES,
            groups=groups,
            courses=Course.query.filter_by(branch_id=branch_id).order_by(Course.name.asc()).all(),
            selected_group=selected_group,
            selected_group_count=selected_group_count,
            all_student_names=[s.full_name for s in Student.query.filter_by(branch_id=branch_id).order_by(Student.full_name.asc()).all()],
        )

    @app.get('/admin/students/<int:student_id>')
    @login_required('admin')
    def student_profile(student_id: int):
        branch_id = current_branch_id()
        student = Student.query.filter_by(id=student_id, branch_id=branch_id).first_or_404()
        date_from = request.args.get('date_from', '').strip()
        date_to = request.args.get('date_to', '').strip()
        pay_query = Payment.query.filter_by(branch_id=branch_id, student_name=student.full_name).filter(Payment.status != 'Arxiv')
        att_query = Attendance.query.filter_by(branch_id=branch_id, student_id=student.id)
        if date_from:
            parsed = parse_date(date_from)
            pay_query = pay_query.filter(Payment.created_at >= datetime.combine(parsed, datetime.min.time()))
            att_query = att_query.filter(Attendance.attendance_date >= parsed)
        if date_to:
            parsed = parse_date(date_to)
            pay_query = pay_query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
            att_query = att_query.filter(Attendance.attendance_date <= parsed)
        enrollments = Enrollment.query.filter_by(student_id=student.id).order_by(Enrollment.id.desc()).all()
        active_enrollments = [e for e in enrollments if (e.status or 'Aktiv') != 'Arxiv']
        total_fee = sum((e.fee or 0) for e in active_enrollments) or (student.fee or 0)
        payments_data = pay_query.order_by(Payment.created_at.desc()).all()
        total_paid = sum((p.amount or 0) for p in payments_data)
        return render_template(
            'student_profile.html',
            student=student,
            enrollments=enrollments,
            payments=payments_data,
            attendance_rows=att_query.order_by(Attendance.attendance_date.desc()).limit(200).all(),
            total_fee=total_fee,
            total_paid=total_paid,
            debt=max(total_fee - total_paid, 0),
            courses=Course.query.filter_by(branch_id=branch_id).order_by(Course.name.asc()).all(),
            groups=Group.query.filter_by(branch_id=branch_id).order_by(Group.name.asc()).all(),
            statuses=STUDENT_STATUSES,
            selected_date_from=date_from,
            selected_date_to=date_to,
        )

    @app.post('/admin/students/<int:student_id>/edit')
    @login_required('admin')
    def student_edit(student_id: int):
        branch_id = current_branch_id()
        student = Student.query.filter_by(id=student_id, branch_id=branch_id).first_or_404()
        old_name = student.full_name
        student.full_name = request.form.get('full_name', student.full_name).strip() or student.full_name
        student.age = request.form.get('age', type=int)
        student.phone = request.form.get('phone', student.phone).strip() or student.phone
        student.parent_name = request.form.get('parent_name', student.parent_name).strip()
        student.address = request.form.get('address', student.address).strip()
        student.school = request.form.get('school', student.school).strip()
        student.note = request.form.get('stop_reason') or request.form.get('note', student.note).strip()
        student.status = request.form.get('status', student.status)
        course, group = course_group_from_form(branch_id)
        if course:
            student.course_name = course.name
        if group:
            student.group_name = group.name
        student.fee = request.form.get('fee', type=float) or student.fee or 0
        student.start_date = parse_date(request.form.get('start_date'))
        student.end_date = parse_date(request.form.get('end_date'))
        if old_name != student.full_name:
            Payment.query.filter_by(branch_id=branch_id, student_name=old_name).update({'student_name': student.full_name}, synchronize_session=False)

        extra_course = Course.query.filter_by(id=request.form.get('extra_course_id', type=int), branch_id=branch_id).first()
        extra_group = Group.query.filter_by(id=request.form.get('extra_group_id', type=int), branch_id=branch_id).first()
        if extra_course and extra_group:
            add_enrollment_for_student(
                student, extra_course, extra_group,
                request.form.get('extra_fee', type=float) or extra_course.price,
                parse_date(request.form.get('extra_start_date')),
                parse_date(request.form.get('extra_end_date')),
                request.form.get('extra_status') or 'Aktiv',
            )
        db.session.commit()
        log_action('student_edited', 'student', student.id, f'name={student.full_name}')
        flash('O‘quvchi yangilandi.', 'success')
        return redirect(url_for('student_profile', student_id=student.id))

    @app.post('/admin/enrollments/<int:enrollment_id>/edit')
    @login_required('admin')
    def enrollment_edit(enrollment_id: int):
        branch_id = current_branch_id()
        enrollment = Enrollment.query.get_or_404(enrollment_id)
        student = Student.query.filter_by(id=enrollment.student_id, branch_id=branch_id).first_or_404()
        course, group = course_group_from_form(branch_id)
        if course:
            enrollment.course_name = course.name
        if group:
            enrollment.group_name = group.name
        enrollment.fee = request.form.get('fee', type=float) or enrollment.fee or 0
        enrollment.start_date = parse_date(request.form.get('start_date'))
        enrollment.end_date = parse_date(request.form.get('end_date'))
        enrollment.status = request.form.get('status', enrollment.status)
        db.session.commit()
        return redirect(url_for('student_profile', student_id=student.id))

    @app.post('/admin/enrollments/<int:enrollment_id>/archive')
    @login_required('admin')
    def enrollment_archive(enrollment_id: int):
        enrollment = Enrollment.query.get_or_404(enrollment_id)
        student = Student.query.filter_by(id=enrollment.student_id, branch_id=current_branch_id()).first_or_404()
        enrollment.status = 'Arxiv'
        db.session.commit()
        return redirect(url_for('student_profile', student_id=student.id))

    @app.post('/admin/enrollments/<int:enrollment_id>/delete')
    @login_required('admin')
    def enrollment_delete(enrollment_id: int):
        enrollment = Enrollment.query.get_or_404(enrollment_id)
        student = Student.query.filter_by(id=enrollment.student_id, branch_id=current_branch_id()).first_or_404()
        enrollment.status = 'Arxiv'
        db.session.commit()
        flash('Enrollment ma’lumotlari o‘chirilmadi, arxivga olindi.', 'info')
        return redirect(url_for('student_profile', student_id=student.id))

    @app.post('/admin/students/<int:student_id>/archive')
    @login_required('admin')
    def student_archive(student_id: int):
        student = Student.query.filter_by(id=student_id, branch_id=current_branch_id()).first_or_404()
        student.status = 'Arxiv'
        student.archived_from = request.form.get('from_page', '').strip() or 'students'
        db.session.commit()
        flash('O‘quvchi arxivga olindi.', 'warning')
        return redirect(url_for('students'))

    @app.post('/admin/students/<int:student_id>/restore')
    @login_required('admin')
    def student_restore(student_id: int):
        student = Student.query.filter_by(id=student_id, branch_id=current_branch_id()).first_or_404()
        student.status = 'Aktiv'
        student.archived_from = ''
        db.session.commit()
        flash('O‘quvchi arxivdan qaytarildi.', 'success')
        return redirect(url_for('archive'))

    @app.post('/admin/students/<int:student_id>/delete')
    @login_required('admin')
    def student_delete(student_id: int):
        student = Student.query.filter_by(id=student_id, branch_id=current_branch_id()).first_or_404()
        student.status = 'Arxiv'
        student.archived_from = 'students'
        db.session.commit()
        flash('Ma’lumotlar o‘chirilmadi: xavfsizlik uchun o‘quvchi arxivga olindi.', 'info')
        return redirect(url_for('students'))

    @app.route('/admin/payments', methods=['GET', 'POST'])
    @login_required('admin')
    def payments():
        branch_id = current_branch_id()
        if request.method == 'POST':
            amount = request.form.get('amount', type=float) or 0
            if amount <= 0:
                flash('To‘lov miqdori 0 dan katta bo‘lishi kerak.', 'warning')
                return redirect(url_for('payments'))

            raw_payment_date = request.form.get('payment_date')

            if not enforce_payment_date_permission(raw_payment_date):
                flash('Sizda eski sana bilan to‘lov kiritish ruxsati yo‘q.', 'danger')
                return redirect(url_for('payments'))

            pay_date = parse_date(raw_payment_date) or datetime.now(ZoneInfo('Asia/Tashkent')).date()
            pay_time = datetime.now(ZoneInfo('Asia/Tashkent')).time().replace(microsecond=0)
            p = Payment(
                student_name=request.form['student_name'],
                course_name=request.form['course_name'],
                amount=amount,
                payment_type=request.form['payment_type'],
                payment_month=request.form.get('payment_month', ''),
                created_at=datetime.combine(pay_date, pay_time),
                created_by=session.get('user_id'),
                branch_id=branch_id,
            )
            db.session.add(p)
            db.session.commit()
            log_action('payment_created', 'payment', p.id, f'student={p.student_name};amount={p.amount}')
            return redirect(url_for('payments'))

        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        student_q = request.args.get('student_q', '').strip()
        group_q = request.args.get('group_q', '').strip()
        teacher_q = request.args.get('teacher_q', '').strip()
        course_q = request.args.get('course_q', '').strip()
        payment_month_q = request.args.get('payment_month', '').strip()
        query = Payment.query.filter_by(branch_id=branch_id).filter(Payment.status != 'Arxiv')
        if date_from:
            query = query.filter(Payment.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
        if date_to:
            query = query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
        if student_q:
            query = query.filter(Payment.student_name.ilike(f'%{student_q}%'))
        if course_q:
            query = query.filter(Payment.course_name.ilike(f'%{course_q}%'))
        if payment_month_q:
            query = query.filter(Payment.payment_month == payment_month_q)
        if group_q or teacher_q:
            student_query = Student.query.filter_by(branch_id=branch_id)
            if group_q:
                student_query = student_query.filter(Student.group_name == group_q)
            if teacher_q:
                teacher_group_names = [g.name for g in Group.query.filter_by(branch_id=branch_id, teacher_name=teacher_q).all()]
                if teacher_group_names:
                    student_query = student_query.filter(Student.group_name.in_(teacher_group_names))
                else:
                    student_query = student_query.filter(Student.id == 0)
            student_names = [s.full_name for s in student_query.all()]
            if student_names:
                query = query.filter(Payment.student_name.in_(student_names))
            else:
                query = query.filter(Payment.id == -1)
        data = query.order_by(Payment.created_at.desc()).all()
        students_query = Student.query.filter_by(branch_id=branch_id)
        if student_q:
            students_query = students_query.filter(Student.full_name.ilike(f'%{student_q}%'))
        if group_q:
            students_query = students_query.filter(Student.group_name == group_q)
        if teacher_q:
            teacher_group_names = [g.name for g in Group.query.filter_by(branch_id=branch_id, teacher_name=teacher_q).all()]
            if teacher_group_names:
                enrollment_student_ids = [e.student_id for e in Enrollment.query.filter(Enrollment.group_name.in_(teacher_group_names)).all()]
                students_query = students_query.filter(
                    db.or_(Student.group_name.in_(teacher_group_names), Student.id.in_(enrollment_student_ids))
                )
            else:
                students_query = students_query.filter(Student.id == 0)
        if course_q:
            students_query = students_query.filter(Student.course_name.ilike(f'%{course_q}%'))
        if payment_month_q:
            paid_names_for_month = [
                x[0] for x in db.session.query(Payment.student_name)
                .filter_by(branch_id=branch_id)
                .filter(Payment.status != 'Arxiv')
                .filter(db.func.trim(Payment.payment_month) == payment_month_q)
                .distinct()
                .all()
            ]
            if paid_names_for_month:
                students_query = students_query.filter(Student.full_name.in_(paid_names_for_month))
            else:
                students_query = students_query.filter(Student.id == -1)

        students = students_query.order_by(Student.full_name.asc()).all()
        groups = Group.query.filter_by(branch_id=branch_id).order_by(Group.name.asc()).all()
        teachers = Teacher.query.filter_by(branch_id=branch_id).order_by(Teacher.full_name.asc()).all()
        courses = Course.query.filter_by(branch_id=branch_id).order_by(Course.name.asc()).all()
        student_details = {}
        for s in students:
            s_payments = (
                Payment.query.filter_by(branch_id=branch_id, student_name=s.full_name)
                .filter(Payment.status != 'Arxiv')
                .order_by(Payment.created_at.desc())
                .all()
            )
            s_enrollments = Enrollment.query.filter_by(student_id=s.id).all()
            total_fee = sum((e.fee or 0) for e in s_enrollments) or (s.fee or 0)
            total_paid = sum((p.amount or 0) for p in s_payments)
            student_details[s.id] = {
                'debt': max(total_fee - total_paid, 0),
                'payments': s_payments,
                'enrollments': s_enrollments,
            }
        return render_template(
            'payments.html',
            payments=data,
            payment_types=PAYMENT_TYPES,
            students=students,
            groups=groups,
            teachers=teachers,
            courses=courses,
            student_details=student_details,
            all_student_names=[s.full_name for s in Student.query.filter_by(branch_id=branch_id).order_by(Student.full_name.asc()).all()],
        )

    @app.post('/admin/payments/<int:payment_id>/edit')
    @login_required('admin')
    def payment_edit(payment_id: int):
        branch_id = current_branch_id()
        payment = Payment.query.filter_by(id=payment_id, branch_id=branch_id).first_or_404()
        amount = request.form.get('amount', type=float) or 0
        if amount <= 0:
            flash('To‘lov miqdori 0 dan katta bo‘lishi kerak.', 'warning')
            return redirect(url_for('payments'))
        payment.amount = amount
        payment.payment_type = request.form.get('payment_type', payment.payment_type)
        payment.payment_month = request.form.get('payment_month', payment.payment_month)
        payment.course_name = request.form.get('course_name', payment.course_name)
        edit_date = parse_date(request.form.get('payment_date'))
        if edit_date:
            today_tashkent = datetime.now(ZoneInfo('Asia/Tashkent')).date()
            if edit_date < today_tashkent:
                flash('Admin eski sana bilan to‘lovni tahrirlay olmaydi. Buni faqat superadmin tuzatadi.', 'danger')
                return redirect(url_for('payments'))

            old_time = payment.created_at.time().replace(microsecond=0) if payment.created_at else datetime.now(ZoneInfo('Asia/Tashkent')).time().replace(microsecond=0)
            payment.created_at = datetime.combine(edit_date, old_time)
        db.session.commit()
        log_action('payment_edited', 'payment', payment.id, f'student={payment.student_name};amount={payment.amount}')
        flash('To‘lov ma’lumoti yangilandi.', 'success')
        return redirect(url_for('payments'))

    @app.post('/admin/payments/<int:payment_id>/cancel')
    @login_required('admin')
    def payment_cancel(payment_id: int):
        branch_id = current_branch_id()
        payment = Payment.query.filter_by(id=payment_id, branch_id=branch_id).first_or_404()
        payment.status = 'Arxiv'
        db.session.commit()
        flash('To‘lov bekor qilindi va qarzdorlikka qaytdi.', 'warning')
        return redirect(url_for('payments'))

    @app.post('/admin/students/<int:student_id>/quick-edit')
    @login_required('admin')
    def student_quick_edit(student_id: int):
        branch_id = current_branch_id()
        s = Student.query.filter_by(id=student_id, branch_id=branch_id).first_or_404()
        s.phone = request.form.get('phone', s.phone).strip() or s.phone
        s.status = request.form.get('status', s.status)
        course_id = request.form.get('course_id', type=int)
        group_id = request.form.get('group_id', type=int)
        if course_id:
            c = Course.query.filter_by(id=course_id, branch_id=branch_id).first()
            if c:
                s.course_name = c.name
        if group_id:
            g = Group.query.filter_by(id=group_id, branch_id=branch_id).first()
            if g:
                s.group_name = g.name
        fee_val = request.form.get('fee', type=float)
        if fee_val is not None:
            s.fee = fee_val
        db.session.commit()
        log_action('student_quick_edited', 'student', s.id, f'name={s.full_name}')
        flash('O‘quvchi ma’lumoti yangilandi.', 'success')
        return redirect(url_for('payments'))

    @app.get('/admin/payments/receipt/<int:student_id>')
    @login_required('admin')
    def payment_receipt(student_id: int):
        branch_id = current_branch_id()
        student = Student.query.filter_by(id=student_id, branch_id=branch_id).first_or_404()
        payments = Payment.query.filter_by(branch_id=branch_id, student_name=student.full_name).order_by(Payment.created_at.desc()).all()
        enrollments = Enrollment.query.filter_by(student_id=student.id).all()
        total_fee = sum((e.fee or 0) for e in enrollments) or (student.fee or 0)
        total_paid = sum((p.amount or 0) for p in payments)
        return render_template('receipt.html', student=student, payments=payments, total_fee=total_fee, debt=max(total_fee-total_paid, 0))

    @app.route('/admin/debtors', methods=['GET', 'POST'])
    @login_required('admin')
    def debtors():
        branch_id = current_branch_id()
        if request.method == 'POST':
            log = DebtCallLog(
                student_name=request.form['student_name'],
                status=request.form['status'],
                reminder_at=datetime.strptime(request.form['reminder_at'], '%Y-%m-%dT%H:%M'),
                note=request.form.get('note', ''),
                branch_id=branch_id,
            )
            db.session.add(log)
            db.session.commit()
            log_action('debtor_followup_created', 'debt_call', log.id, f'student={log.student_name};status={log.status}')
            if request.form.get('send_telegram') == '1':
                msg = (
                    f"Qarzdor eslatma\n"
                    f"O‘quvchi: {log.student_name}\n"
                    f"Status: {log.status}\n"
                    f"Vaqt: {log.reminder_at.strftime('%Y-%m-%d %H:%M')}\n"
                    f"Izoh: {log.note or '-'}"
                )
                ok, err = send_telegram_message(msg)
                flash('Telegram guruhga yuborildi.' if ok else f'Telegram yuborilmadi: {err}', 'info' if ok else 'warning')
            return redirect(url_for('debtors'))

        selected_group = request.args.get('group_name', '')
        selected_teacher = request.args.get('teacher_name', '')
        students_data = (
            Student.query.filter_by(branch_id=branch_id)
            .filter(Student.fee > 0)
            .filter(Student.status != 'Arxiv')
            .all()
        )
        payments = Payment.query.filter_by(branch_id=branch_id).filter(Payment.status != 'Arxiv').all()
        debtors, total_debt = build_debtors(students_data, payments)
        debtors_list = [{'name': s.full_name, 'group': s.group_name, 'debt': debt} for s, debt in debtors]

        if selected_group:
            debtors_list = [d for d in debtors_list if d['group'] == selected_group]
        if selected_teacher:
            teacher_groups = {g.name for g in Group.query.filter_by(branch_id=branch_id, teacher_name=selected_teacher).all()}
            debtors_list = [d for d in debtors_list if d['group'] in teacher_groups]

        logs = DebtCallLog.query.filter_by(branch_id=branch_id).order_by(DebtCallLog.reminder_at.desc()).all()
        now = datetime.utcnow()
        due_logs = [l for l in logs if l.reminder_at and l.reminder_at <= now][:8]
        return render_template(
            'debtors.html',
            debtors=debtors_list,
            total_debt=total_debt,
            logs=logs,
            due_logs=due_logs,
            groups=Group.query.filter_by(branch_id=branch_id).all(),
            teachers=Teacher.query.filter_by(branch_id=branch_id).all(),
            selected_group=selected_group,
            selected_teacher=selected_teacher,
        )

    @app.post('/admin/debtors/archive-student')
    @login_required('admin')
    def debtors_archive_student():
        branch_id = current_branch_id()
        student_name = request.form.get('student_name', '').strip()
        student = Student.query.filter_by(branch_id=branch_id, full_name=student_name).first()
        if student:
            student.status = 'Arxiv'
            student.archived_from = request.form.get('from_page', '').strip() or 'debtors'
            Payment.query.filter_by(branch_id=branch_id, student_name=student.full_name).update({'status': 'Arxiv'}, synchronize_session=False)
            db.session.commit()
            flash(f'{student_name} arxivga yuborildi.', 'warning')
        return redirect(url_for('debtors'))

    @app.get('/admin/attendance')
    @login_required('admin')
    def attendance_admin():
        branch_id = current_branch_id()
        date_from = request.args.get('date_from', '').strip()
        date_to = request.args.get('date_to', '').strip()
        teacher_id = request.args.get('teacher_id', type=int)
        group_name = request.args.get('group_name', '').strip()
        student_q = request.args.get('student_q', '').strip()

        query = Attendance.query.filter_by(branch_id=branch_id)
        if date_from:
            query = query.filter(Attendance.attendance_date >= parse_date(date_from))
        if date_to:
            query = query.filter(Attendance.attendance_date <= parse_date(date_to))
        if teacher_id:
            query = query.filter_by(teacher_id=teacher_id)
        if group_name:
            query = query.filter_by(group_name=group_name)
        if student_q:
            student_ids = [s.id for s in Student.query.filter_by(branch_id=branch_id).filter(Student.full_name.ilike(f'%{student_q}%')).all()]
            query = query.filter(Attendance.student_id.in_(student_ids)) if student_ids else query.filter(Attendance.id == -1)

        rows = query.order_by(Attendance.attendance_date.desc(), Attendance.id.desc()).limit(500).all()
        student_map = {s.id: s for s in Student.query.filter(Student.id.in_([r.student_id for r in rows])).all()} if rows else {}
        teacher_map = {t.id: t for t in Teacher.query.filter(Teacher.id.in_([r.teacher_id for r in rows if r.teacher_id])).all()} if rows else {}
        daily_stats = {}
        for r in rows:
            k = str(r.attendance_date)
            if k not in daily_stats:
                daily_stats[k] = {'present': 0, 'absent': 0}
            daily_stats[k]['present' if r.status == 'present' else 'absent'] += 1
        daily_stats_rows = sorted(daily_stats.items(), key=lambda x: x[0], reverse=True)
        return render_template(
            'attendance_admin.html',
            rows=rows,
            student_map=student_map,
            teacher_map=teacher_map,
            teachers=Teacher.query.filter_by(branch_id=branch_id).order_by(Teacher.full_name.asc()).all(),
            groups=Group.query.filter_by(branch_id=branch_id).order_by(Group.name.asc()).all(),
            daily_stats_rows=daily_stats_rows,
            selected_date_from=date_from,
            selected_date_to=date_to,
            selected_teacher_id=teacher_id,
            selected_group_name=group_name,
            selected_student_q=student_q,
        )

    @app.get('/teacher/attendance')
    @login_required('teacher')
    def teacher_attendance():
        user = User.query.get(session.get('user_id'))
        teacher = Teacher.query.get(user.teacher_id) if user and user.teacher_id else None
        if not teacher and user:
            teacher = Teacher.query.filter_by(branch_id=user.branch_id, full_name=user.full_name).first()
        if not teacher:
            flash('Ustoz profili topilmadi. Superadmin/admin orqali teacher_id bog‘lang.', 'warning')
            return redirect(url_for('logout'))

        groups = Group.query.filter_by(branch_id=teacher.branch_id, teacher_name=teacher.full_name).order_by(Group.name.asc()).all()
        selected_group_id = request.args.get('group_id', type=int)
        selected_group = None
        if selected_group_id:
            selected_group = Group.query.filter_by(id=selected_group_id, branch_id=teacher.branch_id, teacher_name=teacher.full_name).first()
        if not selected_group and groups:
            selected_group = groups[0]

        students = []
        attendance_map = {}
        attendance_date = datetime.now(ZoneInfo('Asia/Tashkent')).date()
        if selected_group:
            enrollment_ids = [e.student_id for e in Enrollment.query.filter_by(group_name=selected_group.name).filter(Enrollment.status != 'Arxiv').all()]
            students = (
                Student.query.filter_by(branch_id=teacher.branch_id)
                .filter(Student.status != 'Arxiv')
                .filter(db.or_(Student.group_name == selected_group.name, Student.id.in_(enrollment_ids)))
                .order_by(Student.full_name.asc())
                .all()
            )
            rows = Attendance.query.filter_by(
                branch_id=teacher.branch_id,
                group_name=selected_group.name,
                attendance_date=attendance_date,
            ).all()
            attendance_map = {r.student_id: r for r in rows}

        return render_template(
            'teacher_attendance.html',
            teacher=teacher,
            groups=groups,
            selected_group=selected_group,
            students=students,
            attendance_map=attendance_map,
            attendance_date=attendance_date,
        )

    @app.post('/teacher/attendance/<int:group_id>/mark')
    @login_required('teacher')
    def teacher_attendance_mark(group_id: int):
        user = User.query.get(session.get('user_id'))
        teacher = Teacher.query.get(user.teacher_id) if user and user.teacher_id else None
        if not teacher and user:
            teacher = Teacher.query.filter_by(branch_id=user.branch_id, full_name=user.full_name).first()
        if not teacher:
            flash('Ustoz profili topilmadi.', 'warning')
            return redirect(url_for('home'))
        group = Group.query.filter_by(id=group_id, branch_id=teacher.branch_id, teacher_name=teacher.full_name).first_or_404()
        student = Student.query.filter_by(id=request.form.get('student_id', type=int), branch_id=teacher.branch_id).first_or_404()
        status = request.form.get('mark')
        if status not in {'present', 'absent'}:
            flash('Davomat belgisi noto‘g‘ri.', 'warning')
            return redirect(url_for('teacher_attendance', group_id=group.id))
        attendance_date = datetime.now(ZoneInfo('Asia/Tashkent')).date()
        row = Attendance(
            attendance_date=attendance_date,
            status=status,
            note='' if status == 'present' else request.form.get('note', '').strip(),
            student_id=student.id,
            group_name=group.name,
            teacher_id=teacher.id,
            marked_by_user_id=user.id if user else None,
            branch_id=teacher.branch_id,
        )
        db.session.add(row)
        try:
            db.session.commit()
        except IntegrityError:
            db.session.rollback()
            flash('Bu o‘quvchi bugun ushbu guruhda allaqachon belgilangan.', 'info')
        return redirect(url_for('teacher_attendance', group_id=group.id))

    @app.route('/admin/staff', methods=['GET', 'POST'])
    @login_required('admin')
    def staff():
        branch_id = current_branch_id()
        if request.method == 'POST':
            photo_file = request.files.get('photo')
            cv_file = request.files.get('cv_file')
            photo_rel = ''
            cv_rel = ''
            if photo_file and photo_file.filename:
                ext = os.path.splitext(photo_file.filename)[1].lower()
                photo_name = secure_filename(f"staff_photo_{uuid.uuid4().hex}{ext}")
                photo_abs = os.path.join(app.config['UPLOAD_FOLDER'], photo_name)
                photo_file.save(photo_abs)
                photo_rel = f'uploads/{photo_name}'
            if cv_file and cv_file.filename:
                ext = os.path.splitext(cv_file.filename)[1].lower()
                cv_name = secure_filename(f"staff_cv_{uuid.uuid4().hex}{ext}")
                cv_abs = os.path.join(app.config['UPLOAD_FOLDER'], cv_name)
                cv_file.save(cv_abs)
                cv_rel = f'uploads/{cv_name}'
            st = Staff(
                full_name=request.form['full_name'],
                age=request.form.get('age', type=int),
                phone=request.form['phone'],
                extra_phone=request.form.get('extra_phone', ''),
                telegram_user=request.form.get('telegram_user', ''),
                position=request.form.get('position', ''),
                languages=request.form.get('languages', ''),
                address=request.form.get('address', ''),
                photo_path=photo_rel,
                cv_path=cv_rel,
                status='Aktiv',
                branch_id=branch_id,
            )
            db.session.add(st)
            db.session.commit()
            return redirect(url_for('staff'))
        return render_template('staff.html', staff=Staff.query.filter_by(branch_id=branch_id).order_by(Staff.id.desc()).all())

    @app.post('/admin/staff/<int:staff_id>/edit')
    @login_required('admin')
    def staff_edit(staff_id: int):
        branch_id = current_branch_id()
        st = Staff.query.filter_by(id=staff_id, branch_id=branch_id).first_or_404()
        st.full_name = request.form.get('full_name', st.full_name)
        st.phone = request.form.get('phone', st.phone)
        st.position = request.form.get('position', st.position)
        st.languages = request.form.get('languages', st.languages)
        st.status = request.form.get('status', st.status)
        db.session.commit()
        return redirect(url_for('staff'))

    @app.post('/admin/staff/<int:staff_id>/archive')
    @login_required('admin')
    def staff_archive(staff_id: int):
        branch_id = current_branch_id()
        st = Staff.query.filter_by(id=staff_id, branch_id=branch_id).first_or_404()
        st.status = 'Arxiv'
        st.archived_from = request.form.get('from_page', '').strip() or 'staff'
        db.session.commit()
        return redirect(url_for('staff'))

    @app.post('/admin/staff/<int:staff_id>/restore')
    @login_required('admin')
    def staff_restore(staff_id: int):
        branch_id = current_branch_id()
        st = Staff.query.filter_by(id=staff_id, branch_id=branch_id).first_or_404()
        restore_to = st.archived_from or 'staff'
        st.status = 'Aktiv'
        st.archived_from = ''
        db.session.commit()
        flash('Hodim arxivdan qaytarildi.', 'success')
        if restore_to == 'archive':
            return redirect(url_for('archive'))
        return redirect(url_for('staff'))

    @app.route('/admin/archive')
    @login_required('admin')
    def archive():
        branch_id = current_branch_id()
        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        query = Student.query.filter_by(branch_id=branch_id, status='Arxiv')
        if date_from:
            query = query.filter(Student.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
        if date_to:
            query = query.filter(Student.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
        archived_students = query.order_by(Student.id.desc()).all()
        archived_staff = Staff.query.filter_by(branch_id=branch_id, status='Arxiv').order_by(Staff.id.desc()).all()
        return render_template('simple_page.html', title='Arxiv', archived_students=archived_students, archived_staff=archived_staff)

    @app.route('/admin/settings', methods=['GET', 'POST'])
    @login_required('admin')
    def settings_admin():
        branch_id = current_branch_id()
        if request.method == 'POST':
            if request.form.get('type') == 'course':
                c = Course(
                    name=request.form['name'],
                    price=request.form.get('price', type=float) or 0,
                    months=request.form.get('months', type=int) or 1,
                    branch_id=branch_id,
                )
                db.session.add(c)
            if request.form.get('type') == 'course_edit':
                c_id = request.form.get('course_id', type=int)
                c = Course.query.filter_by(id=c_id, branch_id=branch_id).first()
                if c:
                    c.name = request.form.get('name', c.name)
                    c.price = request.form.get('price', type=float) or c.price
                    c.months = request.form.get('months', type=int) or c.months
            if request.form.get('type') == 'course_archive':
                c_id = request.form.get('course_id', type=int)
                c = Course.query.filter_by(id=c_id, branch_id=branch_id).first()
                if c:
                    c.name = f"{c.name} [ARXIV]"
            if request.form.get('type') == 'course_delete':
                c_id = request.form.get('course_id', type=int)
                c = Course.query.filter_by(id=c_id, branch_id=branch_id).first()
                if c:
                    db.session.delete(c)
            if request.form.get('type') == 'teacher':
                t = Teacher(full_name=request.form['full_name'], phone=request.form['phone'], branch_id=branch_id)
                db.session.add(t)
                db.session.flush()
                teacher_username = request.form.get('teacher_username', '').strip()
                teacher_password = request.form.get('teacher_password', '').strip()
                if teacher_username and teacher_password:
                    exists = User.query.filter_by(username=teacher_username).first()
                    if exists:
                        flash('Ustoz logini band, faqat ustoz ma’lumoti saqlandi.', 'warning')
                    else:
                        db.session.add(
                            User(
                                full_name=t.full_name,
                                username=teacher_username,
                                password_hash=generate_password_hash(teacher_password),
                                role='teacher',
                                permissions='',
                                branch_id=branch_id,
                                teacher_id=t.id,
                            )
                        )
            if request.form.get('type') == 'teacher_edit':
                t_id = request.form.get('teacher_id', type=int)
                t = Teacher.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    t.full_name = request.form.get('full_name', t.full_name)
                    t.phone = request.form.get('phone', t.phone)
                    teacher_user = User.query.filter_by(role='teacher', teacher_id=t.id, branch_id=branch_id).first()
                    if teacher_user:
                        teacher_user.full_name = t.full_name
                    new_username = request.form.get('teacher_username', '').strip()
                    new_password = request.form.get('teacher_password', '').strip()
                    if new_username:
                        exists = User.query.filter(User.id != (teacher_user.id if teacher_user else 0), User.username == new_username).first()
                        if exists:
                            flash('Ustoz logini band, login yangilanmadi.', 'warning')
                        elif teacher_user:
                            teacher_user.username = new_username
                        else:
                            teacher_user = User(
                                full_name=t.full_name,
                                username=new_username,
                                password_hash=generate_password_hash(new_password or 'teacher123'),
                                role='teacher',
                                permissions='',
                                branch_id=branch_id,
                                teacher_id=t.id,
                            )
                            db.session.add(teacher_user)
                    if new_password and teacher_user:
                        teacher_user.password_hash = generate_password_hash(new_password)
            if request.form.get('type') == 'teacher_archive':
                t_id = request.form.get('teacher_id', type=int)
                t = Teacher.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    t.full_name = f"{t.full_name} [ARXIV]"
            if request.form.get('type') == 'teacher_delete':
                t_id = request.form.get('teacher_id', type=int)
                t = Teacher.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    User.query.filter_by(role='teacher', teacher_id=t.id, branch_id=branch_id).delete()
                    db.session.delete(t)
            if request.form.get('type') == 'lesson_day':
                d = LessonDay(title=request.form['title'], branch_id=branch_id)
                db.session.add(d)
            if request.form.get('type') == 'lesson_day_edit':
                d_id = request.form.get('day_id', type=int)
                d = LessonDay.query.filter_by(id=d_id, branch_id=branch_id).first()
                if d:
                    d.title = request.form.get('title', d.title)
            if request.form.get('type') == 'lesson_day_archive':
                d_id = request.form.get('day_id', type=int)
                d = LessonDay.query.filter_by(id=d_id, branch_id=branch_id).first()
                if d:
                    d.title = f"{d.title} [ARXIV]"
            if request.form.get('type') == 'lesson_day_delete':
                d_id = request.form.get('day_id', type=int)
                d = LessonDay.query.filter_by(id=d_id, branch_id=branch_id).first()
                if d:
                    db.session.delete(d)
            if request.form.get('type') == 'lesson_time':
                t = LessonTime(title=request.form['title'], branch_id=branch_id)
                db.session.add(t)
            if request.form.get('type') == 'lesson_time_edit':
                t_id = request.form.get('time_id', type=int)
                t = LessonTime.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    t.title = request.form.get('title', t.title)
            if request.form.get('type') == 'lesson_time_archive':
                t_id = request.form.get('time_id', type=int)
                t = LessonTime.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    t.title = f"{t.title} [ARXIV]"
            if request.form.get('type') == 'lesson_time_delete':
                t_id = request.form.get('time_id', type=int)
                t = LessonTime.query.filter_by(id=t_id, branch_id=branch_id).first()
                if t:
                    db.session.delete(t)
            if request.form.get('type') == 'group':
                teacher_id = request.form.get('teacher_id', type=int)
                teacher_obj = Teacher.query.filter_by(id=teacher_id, branch_id=branch_id).first()
                day_id = request.form.get('lesson_day_id', type=int)
                time_id = request.form.get('lesson_time_id', type=int)
                day_obj = LessonDay.query.filter_by(id=day_id, branch_id=branch_id).first() if day_id else None
                time_obj = LessonTime.query.filter_by(id=time_id, branch_id=branch_id).first() if time_id else None
                db.session.add(
                    Group(
                        name=request.form['name'],
                        teacher_name=teacher_obj.full_name if teacher_obj else '',
                        days=day_obj.title if day_obj else request.form.get('days', ''),
                        time_range=time_obj.title if time_obj else request.form.get('time_range', ''),
                        status=request.form.get('status', 'Aktiv'),
                        start_date=parse_date(request.form.get('start_date')),
                        note=request.form.get('note', ''),
                        branch_id=branch_id,
                    )
                )
            if request.form.get('type') == 'group_edit':
                group_id = request.form.get('group_id', type=int)
                group = Group.query.filter_by(id=group_id, branch_id=branch_id).first()
                if group:
                    old_group_name = group.name
                    old_teacher_name = group.teacher_name

                    new_group_name = request.form.get('name', group.name).strip() or group.name
                    teacher_id = request.form.get('teacher_id', type=int)
                    teacher_obj = Teacher.query.filter_by(id=teacher_id, branch_id=branch_id).first() if teacher_id else None
                    day_id = request.form.get('lesson_day_id', type=int)
                    time_id = request.form.get('lesson_time_id', type=int)
                    day_obj = LessonDay.query.filter_by(id=day_id, branch_id=branch_id).first() if day_id else None
                    time_obj = LessonTime.query.filter_by(id=time_id, branch_id=branch_id).first() if time_id else None

                    group.name = new_group_name
                    if teacher_obj:
                        group.teacher_name = teacher_obj.full_name

                    group.days = day_obj.title if day_obj else (request.form.get('days', group.days) or group.days)
                    group.time_range = time_obj.title if time_obj else (request.form.get('time_range', group.time_range) or group.time_range)
                    group.status = request.form.get('status', group.status)
                    group.start_date = parse_date(request.form.get('start_date')) or group.start_date
                    group.note = request.form.get('note', group.note)

                    # Agar guruh nomi o'zgarsa, shu guruhdagi o'quvchilar va enrollmentlar ham yangi nomga o'tadi
                    if new_group_name != old_group_name:
                        Student.query.filter_by(branch_id=branch_id, group_name=old_group_name).update(
                            {'group_name': new_group_name},
                            synchronize_session=False
                        )
                        Enrollment.query.filter_by(group_name=old_group_name).update(
                            {'group_name': new_group_name},
                            synchronize_session=False
                        )
                        Attendance.query.filter_by(branch_id=branch_id, group_name=old_group_name).update(
                            {'group_name': new_group_name},
                            synchronize_session=False
                        )

                    # Agar ustoz almashtirilsa, shu guruhdagi davomat yozuvlari ham yangi ustozga bog'lanadi
                    if teacher_obj and teacher_obj.full_name != old_teacher_name:
                        Attendance.query.filter_by(branch_id=branch_id, group_name=new_group_name).update(
                            {'teacher_id': teacher_obj.id},
                            synchronize_session=False
                        )

            if request.form.get('type') == 'group_delete':
                group_id = request.form.get('group_id', type=int)
                group = Group.query.filter_by(id=group_id, branch_id=branch_id).first()
                if group:
                    old_group_name = group.name

                    # Guruhga bog'langan aktiv kurs yozuvlari tozalanadi
                    Enrollment.query.filter_by(group_name=old_group_name).delete(synchronize_session=False)

                    # O'quvchining asosiy guruhi shu bo'lsa, bo'shatiladi. O'quvchi o'chirilmaydi.
                    Student.query.filter_by(branch_id=branch_id, group_name=old_group_name).update(
                        {'group_name': ''},
                        synchronize_session=False
                    )

                    # Guruhning o'zi bazadan butunlay o'chadi
                    db.session.delete(group)

            if request.form.get('type') == 'group_archive':
                group_id = request.form.get('group_id', type=int)
                group = Group.query.filter_by(id=group_id, branch_id=branch_id).first()
                if group:
                    group.status = 'Arxiv'
            if request.form.get('type') == 'group_restore':
                group_id = request.form.get('group_id', type=int)
                group = Group.query.filter_by(id=group_id, branch_id=branch_id).first()
                if group:
                    group.status = 'Aktiv'
            db.session.commit()
            log_action('settings_updated', 'settings', None, f"type={request.form.get('type')}")
            return redirect(url_for('settings_admin'))
        return render_template(
            'settings_admin.html',
            courses=Course.query.filter_by(branch_id=branch_id).order_by(Course.name.asc()).all(),
            teachers=Teacher.query.filter_by(branch_id=branch_id).order_by(Teacher.full_name.asc()).all(),
            teacher_users={u.teacher_id: u for u in User.query.filter_by(role='teacher', branch_id=branch_id).all() if u.teacher_id},
            lesson_days=LessonDay.query.filter_by(branch_id=branch_id).order_by(LessonDay.title.asc()).all(),
            lesson_times=LessonTime.query.filter_by(branch_id=branch_id).order_by(LessonTime.title.asc()).all(),
            groups=Group.query.filter_by(branch_id=branch_id).order_by(Group.name.asc()).all(),
            group_statuses=GROUP_STATUSES,
        )

    @app.get('/reports/export/students.xlsx')
    @login_required()
    def export_students():
        branch_id = request.args.get('branch_id', type=int) if session.get('role') == 'super_admin' else current_branch_id()
        query = Student.query
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        rows = query.order_by(Student.id.desc()).all()

        wb = Workbook()
        ws = wb.active
        ws.title = "Students"
        ws.append(["ID", "FISH", "Telefon", "Status", "Kurs", "Guruh", "Summa"])
        for s in rows:
            ws.append([s.id, s.full_name, s.phone, s.status, s.course_name, s.group_name, s.fee])

        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name='students.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    @app.get('/reports/export/payments.xlsx')
    @login_required()
    def export_payments():
        branch_id = request.args.get('branch_id', type=int) if session.get('role') == 'super_admin' else current_branch_id()
        query = Payment.query
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        rows = query.order_by(Payment.created_at.desc()).all()

        wb = Workbook()
        ws = wb.active
        ws.title = "Payments"
        ws.append(["ID", "O'quvchi", "Kurs", "Miqdor", "To'lov turi", "Sana"])
        for p in rows:
            ws.append([p.id, p.student_name, p.course_name, p.amount, p.payment_type, p.created_at.strftime('%Y-%m-%d %H:%M')])

        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name='payments.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    @app.get('/reports/export/debtors.xlsx')
    @login_required()
    def export_debtors():
        branch_id = request.args.get('branch_id', type=int) if session.get('role') == 'super_admin' else current_branch_id()
        students_query = Student.query.filter(Student.fee > 0)
        payments_query = Payment.query
        if branch_id:
            students_query = students_query.filter_by(branch_id=branch_id)
            payments_query = payments_query.filter_by(branch_id=branch_id)

        students = students_query.all()
        payments = payments_query.all()
        debtors, _ = build_debtors(students, payments)

        wb = Workbook()
        ws = wb.active
        ws.title = "Debtors"
        ws.append(["ID", "FISH", "Telefon", "Guruh", "Qarz"])
        for s, debt in debtors:
            ws.append([s.id, s.full_name, s.phone, s.group_name, debt])

        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name='debtors.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    @app.get('/jobs/debt-reminder')
    def debt_reminder_job():
        token = request.args.get('token', '')
        expected = os.getenv('CRON_TOKEN', '')
        if not expected or token != expected:
            return jsonify({'ok': False, 'error': 'forbidden'}), 403

        result = []
        for b in Branch.query.all():
            students = Student.query.filter_by(branch_id=b.id).filter(Student.fee > 0).all()
            payments = Payment.query.filter_by(branch_id=b.id).all()
            debtors, total_debt = build_debtors(students, payments)
            result.append({
                'branch': b.name,
                'debtors_count': len(debtors),
                'total_debt': round(total_debt, 2),
            })
        return jsonify({'ok': True, 'generated_at': datetime.utcnow().isoformat(), 'branches': result})

    @app.route('/super/dashboard')
    @login_required('super_admin')
    def super_dashboard():
        branches = Branch.query.order_by(Branch.id.desc()).all()
        data = []

        now = datetime.utcnow()
        today_start = now.replace(hour=0, minute=0, second=0, microsecond=0)
        month_start = now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)

        totals = {
            'branches': len(branches), 'active_branches': 0, 'archived_branches': 0,
            'students': 0, 'groups': 0, 'teachers': 0,
            'payments': 0, 'payments_today': 0, 'payments_month': 0,
            'expected': 0, 'debt': 0, 'debtors_count': 0, 'collection_rate': 0,
        }

        for b in branches:
            if (b.status or 'Aktiv') == 'Arxiv':
                totals['archived_branches'] += 1
            else:
                totals['active_branches'] += 1

            students = [s for s in Student.query.filter_by(branch_id=b.id).all() if (s.status or 'Aktiv') != 'Arxiv']
            payments = [p for p in Payment.query.filter_by(branch_id=b.id).all() if (p.status or 'Aktiv') != 'Arxiv']

            students_count = len(students)
            groups_count = Group.query.filter_by(branch_id=b.id).count()
            teachers_count = Teacher.query.filter_by(branch_id=b.id).count()
            payments_sum = sum((p.amount or 0) for p in payments)
            today_sum = sum((p.amount or 0) for p in payments if p.created_at and p.created_at >= today_start)
            month_sum = sum((p.amount or 0) for p in payments if p.created_at and p.created_at >= month_start)
            expected = sum((s.fee or 0) for s in students)
            debtors, debt = build_debtors(students, payments)
            rate = round((payments_sum / expected * 100), 1) if expected else 0

            totals['students'] += students_count
            totals['groups'] += groups_count
            totals['teachers'] += teachers_count
            totals['payments'] += payments_sum
            totals['payments_today'] += today_sum
            totals['payments_month'] += month_sum
            totals['expected'] += expected
            totals['debt'] += debt
            totals['debtors_count'] += len(debtors)

            data.append({
                'id': b.id, 'name': b.name, 'status': b.status,
                'students': students_count, 'groups': groups_count, 'teachers': teachers_count,
                'payments': payments_sum, 'today_payments': today_sum, 'month_payments': month_sum,
                'expected': expected, 'debt': debt, 'debtors_count': len(debtors),
                'collection_rate': rate,
            })

        totals['collection_rate'] = round((totals['payments'] / totals['expected'] * 100), 1) if totals['expected'] else 0

        return render_template(
            'dashboard_super.html',
            branches=data,
            totals=totals,
            top_income=sorted(data, key=lambda x: x['payments'], reverse=True)[:5],
            top_debt=sorted(data, key=lambda x: x['debt'], reverse=True)[:5],
            top_debtors=sorted(data, key=lambda x: x['debtors_count'], reverse=True)[:5],
            branch_labels=[x['name'] for x in data],
            branch_payments=[round(x['payments'], 2) for x in data],
            branch_debts=[round(x['debt'], 2) for x in data],
            branch_students=[x['students'] for x in data],
        )

    @app.route('/super/branches', methods=['GET', 'POST'])
    @login_required('super_admin')
    def super_branches():
        if request.method == 'POST':
            b = Branch(
                name=request.form['name'],
                phone=request.form['phone'],
                manager_name=request.form['manager_name'],
                status='Aktiv',
            )
            db.session.add(b)
            db.session.commit()
            log_action('branch_created', 'branch', b.id, f'name={b.name}')
            return redirect(url_for('super_branches'))
        status = request.args.get('status', '').strip()
        query = Branch.query
        if status:
            query = query.filter_by(status=status)
        branches = query.order_by(Branch.id.desc()).all()
        return render_template('super_branches.html', branches=branches, selected_status=status)

    @app.post('/super/branches/<int:branch_id>/edit')
    @login_required('super_admin')
    def super_branch_edit(branch_id: int):
        b = Branch.query.get_or_404(branch_id)
        b.name = request.form.get('name', b.name).strip() or b.name
        b.manager_name = request.form.get('manager_name', b.manager_name).strip() or b.manager_name
        b.phone = request.form.get('phone', b.phone).strip() or b.phone
        db.session.commit()
        log_action('branch_edited', 'branch', b.id, f'name={b.name}')
        return redirect(url_for('super_branches'))

    @app.post('/super/branches/<int:branch_id>/archive')
    @login_required('super_admin')
    def super_branch_archive(branch_id: int):
        b = Branch.query.get_or_404(branch_id)
        b.status = 'Arxiv'
        db.session.commit()
        log_action('branch_archived', 'branch', b.id, f'name={b.name}')
        return redirect(url_for('super_branches'))

    @app.post('/super/branches/<int:branch_id>/activate')
    @login_required('super_admin')
    def super_branch_activate(branch_id: int):
        b = Branch.query.get_or_404(branch_id)
        b.status = 'Aktiv'
        db.session.commit()
        log_action('branch_activated', 'branch', b.id, f'name={b.name}')
        return redirect(url_for('super_branches'))

    @app.post('/super/branches/<int:branch_id>/delete')
    @login_required('super_admin')
    def super_branch_delete(branch_id: int):
        b = Branch.query.get_or_404(branch_id)
        branch_admin_ids = [u.id for u in User.query.filter_by(branch_id=b.id, role='admin').all()]
        linked_count = (
            Student.query.filter_by(branch_id=b.id).count()
            + Payment.query.filter_by(branch_id=b.id).count()
            + Teacher.query.filter_by(branch_id=b.id).count()
            + Group.query.filter_by(branch_id=b.id).count()
            + Staff.query.filter_by(branch_id=b.id).count()
        )
        if linked_count > 0:
            flash('Filial bog‘langan ma’lumotlarga ega, avval arxiv qiling.', 'warning')
            return redirect(url_for('super_branches'))
        if branch_admin_ids:
            Payment.query.filter(Payment.created_by.in_(branch_admin_ids)).update(
                {'created_by': None},
                synchronize_session=False,
            )
            User.query.filter(User.id.in_(branch_admin_ids)).delete(synchronize_session=False)
        db.session.delete(b)
        db.session.commit()
        log_action('branch_deleted', 'branch', branch_id, f'name={b.name}')
        flash('Filial o‘chirildi.', 'success')
        return redirect(url_for('super_branches'))

    @app.get('/super/branches/<int:branch_id>')
    @login_required('super_admin')
    def super_branch_detail(branch_id: int):
        branch = Branch.query.get_or_404(branch_id)
        students = Student.query.filter_by(branch_id=branch.id).filter(Student.status != 'Arxiv').order_by(Student.full_name.asc()).all()
        groups = Group.query.filter_by(branch_id=branch.id).all()
        teachers = Teacher.query.filter_by(branch_id=branch.id).all()
        payments = Payment.query.filter_by(branch_id=branch.id).filter(Payment.status != 'Arxiv').order_by(Payment.created_at.desc()).all()

        total_payments = sum((p.amount or 0) for p in payments)
        cash = sum((p.amount or 0) for p in payments if p.payment_type == 'Naqd')
        click = sum((p.amount or 0) for p in payments if p.payment_type == 'Click')
        terminal = sum((p.amount or 0) for p in payments if p.payment_type == 'Terminal')
        debtors, total_debt = build_debtors(students, payments)
        expected = sum((s.fee or 0) for s in students)
        collection_rate = round((total_payments / expected * 100), 1) if expected else 0

        return render_template(
            'super_branch_detail.html',
            branch=branch,
            students=students,
            payments=payments,
            stats={
                'students': enrollment_based_student_count(branch.id),
                'groups': len(groups),
                'teachers': len(teachers),
                'total_payments': total_payments,
                'cash': cash,
                'click': click,
                'terminal': terminal,
                'expected': expected,
                'total_debt': total_debt,
                'debtors_count': len(debtors),
                'collection_rate': collection_rate,
                'payment_count': len(payments),
            },
            debtors=debtors[:10],
            payment_types=PAYMENT_TYPES,
            groups=Group.query.filter_by(branch_id=branch.id).order_by(Group.name.asc()).all(),
            student_map={s.full_name: s for s in students},
        )


    @app.post('/super/payments/<int:payment_id>/edit')
    @login_required('super_admin')
    def super_payment_edit(payment_id: int):
        payment = Payment.query.get_or_404(payment_id)
        branch_id = payment.branch_id

        amount = request.form.get('amount', type=float) or 0
        if amount <= 0:
            flash('To‘lov miqdori 0 dan katta bo‘lishi kerak.', 'warning')
            return redirect(url_for('super_branch_detail', branch_id=branch_id))

        payment.amount = amount
        payment.payment_type = request.form.get('payment_type', payment.payment_type)

        new_group_name = request.form.get('group_name', '').strip()
        student = Student.query.filter_by(branch_id=branch_id, full_name=payment.student_name).first()

        if new_group_name:
            group = Group.query.filter_by(branch_id=branch_id, name=new_group_name).first()
            if group and student:
                student.group_name = group.name

                en = Enrollment.query.filter_by(student_id=student.id, group_name=group.name).first()
                if en:
                    student.course_name = en.course_name
                    student.fee = en.fee
                    payment.course_name = en.course_name

        pay_date = parse_date(request.form.get('payment_date'))
        if pay_date:
            old_time = payment.created_at.time().replace(microsecond=0) if payment.created_at else datetime.utcnow().time().replace(microsecond=0)
            payment.created_at = datetime.combine(pay_date, old_time)

        db.session.commit()
        log_action('super_payment_edited', 'payment', payment.id, f'student={payment.student_name};amount={payment.amount}')
        flash('To‘lov superadmin tomonidan tahrirlandi.', 'success')
        return redirect(url_for('super_branch_detail', branch_id=branch_id))


    @app.post('/super/payments/<int:payment_id>/delete')
    @login_required('super_admin')
    def super_payment_delete(payment_id: int):
        payment = Payment.query.get_or_404(payment_id)
        branch_id = payment.branch_id
        student_name = payment.student_name
        amount = payment.amount

        db.session.delete(payment)
        db.session.commit()
        log_action('super_payment_deleted', 'payment', payment_id, f'student={student_name};amount={amount}')
        flash('To‘lov bazadan o‘chirildi.', 'success')
        return redirect(url_for('super_branch_detail', branch_id=branch_id))


    @app.route('/super/admins', methods=['GET', 'POST'])
    @login_required('super_admin')
    def super_admins():
        branches = Branch.query.order_by(Branch.name.asc()).all()
        admin_modules = ['dashboard', 'students', 'payments', 'debtors', 'attendance', 'staff', 'archive', 'settings', 'test', 'reports']

        if request.method == 'POST':
            full_name = request.form.get('full_name', '').strip()
            username = request.form.get('username', '').strip()
            password = request.form.get('password', '').strip()
            role = request.form.get('role', 'admin').strip()
            if role not in ['admin', 'supervisor', 'director']:
                role = 'admin'

            if not full_name or not username or not password:
                flash('FISH, login va parol majburiy.', 'warning')
                return redirect(url_for('super_admins'))

            if User.query.filter_by(username=username).first():
                flash('Bu login allaqachon mavjud.', 'warning')
                return redirect(url_for('super_admins'))

            if role in ['supervisor', 'director']:
                allowed = request.form.getlist('allowed_branches')
                allowed_branches = ','.join([x for x in allowed if str(x).isdigit()])
                branch_id = None
                permissions = ','.join(request.form.getlist('supervisor_permissions'))
            else:
                role = 'admin'
                branch_id = request.form.get('branch_id', type=int)
                allowed_branches = ''
                permissions = ','.join(request.form.getlist('permissions'))

            user = User(
                full_name=full_name,
                username=username,
                password_hash=generate_password_hash(password),
                role=role,
                branch_id=branch_id,
                permissions=permissions,
                allowed_branches=allowed_branches,
            )
            db.session.add(user)
            db.session.commit()
            log_action('admin_created', 'user', user.id, f'username={username};role={role};branches={allowed_branches or branch_id}')
            flash('Foydalanuvchi yaratildi.', 'success')
            return redirect(url_for('super_admins'))

        selected_branch = request.args.get('branch_id', type=int)
        selected_perm = request.args.get('perm', '')
        selected_role = request.args.get('role', '')

        users_q = User.query.filter(User.role.in_(['admin', 'supervisor', 'director'])).order_by(User.id.desc())

        if selected_role:
            users_q = users_q.filter_by(role=selected_role)

        if selected_branch:
            users_q = users_q.filter(
                db.or_(
                    User.branch_id == selected_branch,
                    User.allowed_branches.like(f'%{selected_branch}%')
                )
            )

        users = users_q.all()
        rows = []

        for u in users:
            permissions = [x.strip() for x in (u.permissions or '').split(',') if x.strip()]
            allowed_ids = []
            if u.role in ['supervisor', 'director']:
                for x in (u.allowed_branches or '').split(','):
                    x = x.strip()
                    if x.isdigit():
                        allowed_ids.append(int(x))

            if selected_perm and selected_perm not in permissions:
                continue

            if u.role in ['supervisor', 'director']:
                branch_objs = [b for b in branches if b.id in allowed_ids]
            else:
                branch_objs = [u.branch] if u.branch else []

            accepted = Payment.query.filter_by(created_by=u.id).filter(Payment.status != 'Arxiv').all()
            accepted_sum = sum((p.amount or 0) for p in accepted)

            branch_total = 0
            for b in branch_objs:
                pays = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv').all()
                branch_total += sum((p.amount or 0) for p in pays)

            rows.append({
                'admin': u,
                'permissions': permissions,
                'allowed_ids': allowed_ids,
                'branches': branch_objs,
                'accepted': accepted_sum,
                'branch_total': branch_total,
            })

        return render_template(
            'super_admins.html',
            rows=rows,
            branches=branches,
            admin_modules=admin_modules,
            selected_branch=selected_branch,
            selected_perm=selected_perm,
            selected_role=selected_role,
        )

    @app.route('/super/teachers')
    @login_required('super_admin')
    def super_teachers():
        branch_id = request.args.get('branch_id', type=int)
        query = Teacher.query
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        teachers = query.order_by(Teacher.id.desc()).all()
        branches = Branch.query.all()
        branch_lookup = {b.id: b.name for b in branches}
        return render_template('super_teachers.html', teachers=teachers, branches=branches, selected_branch=branch_id, branch_lookup=branch_lookup)

    @app.get('/super/teachers/<int:teacher_id>')
    @login_required('super_admin')
    def super_teacher_profile(teacher_id: int):
        teacher = Teacher.query.get_or_404(teacher_id)
        groups = Group.query.filter_by(branch_id=teacher.branch_id, teacher_name=teacher.full_name).all()
        group_names = [g.name for g in groups]
        students_q = Student.query.filter_by(branch_id=teacher.branch_id)
        if group_names:
            students_q = students_q.filter(Student.group_name.in_(group_names))
        else:
            students_q = students_q.filter(Student.id == 0)
        students = students_q.all()
        payments = Payment.query.filter_by(branch_id=teacher.branch_id).all()
        total_paid = sum((p.amount or 0) for p in payments if p.student_name in {s.full_name for s in students})
        return render_template(
            'super_teacher_profile.html',
            teacher=teacher,
            groups=groups,
            students=students,
            total_paid=total_paid,
        )

    @app.route('/super/finance')
    @login_required('super_admin')
    def super_finance():
        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        branch_id = request.args.get('branch_id', type=int)

        rows = []
        branches = Branch.query.order_by(Branch.name.asc()).all()
        totals = {
            'branches': 0, 'cash': 0, 'click': 0, 'terminal': 0,
            'expected': 0, 'debt': 0, 'all': 0,
            'payments_count': 0, 'students': 0, 'debtors_count': 0,
            'average_payment': 0, 'collection_rate': 0,
        }

        all_payments_for_list = []

        for b in branches:
            if branch_id and b.id != branch_id:
                continue

            pays_query = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv')
            if date_from:
                pays_query = pays_query.filter(Payment.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
            if date_to:
                pays_query = pays_query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))

            pays = pays_query.order_by(Payment.created_at.desc()).all()
            all_payments_for_list.extend(pays)

            cash = sum((p.amount or 0) for p in pays if p.payment_type == 'Naqd')
            click = sum((p.amount or 0) for p in pays if p.payment_type == 'Click')
            terminal = sum((p.amount or 0) for p in pays if p.payment_type == 'Terminal')
            total = cash + click + terminal

            students = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
            expected = sum((s.fee or 0) for s in students)
            debtors, debt = build_debtors(students, pays)
            collection_rate = round((total / expected * 100), 1) if expected else 0

            totals['branches'] += 1
            totals['cash'] += cash
            totals['click'] += click
            totals['terminal'] += terminal
            totals['expected'] += expected
            totals['debt'] += debt
            totals['all'] += total
            totals['payments_count'] += len(pays)
            totals['students'] += len(students)
            totals['debtors_count'] += len(debtors)

            rows.append({
                'id': b.id,
                'branch': b.name,
                'students': len(students),
                'payments_count': len(pays),
                'cash': cash,
                'click': click,
                'terminal': terminal,
                'expected': expected,
                'debt': debt,
                'debtors_count': len(debtors),
                'collection_rate': collection_rate,
                'total': total,
            })

        totals['average_payment'] = round(totals['all'] / totals['payments_count'], 2) if totals['payments_count'] else 0
        totals['collection_rate'] = round(totals['all'] / totals['expected'] * 100, 1) if totals['expected'] else 0

        recent_payments = sorted(all_payments_for_list, key=lambda p: p.created_at or datetime.min, reverse=True)[:20]

        return render_template(
            'super_finance.html',
            rows=rows,
            branches=branches,
            selected_branch=branch_id,
            totals=totals,
            recent_payments=recent_payments,
            branch_map={b.id: b for b in branches},
            layout_template='base.html',
            detail_endpoint='super_branch_detail',
        )

    @app.route('/super/reports')
    @login_required('super_admin')
    def super_reports():
        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        branch_id = request.args.get('branch_id', type=int)

        branches = Branch.query.order_by(Branch.name.asc()).all()
        rows = []
        summary = {
            'branches': 0, 'students': 0, 'groups': 0, 'teachers': 0,
            'payments': 0, 'expected': 0, 'debt': 0, 'debtors': 0,
            'payments_count': 0, 'rate': 0,
        }

        for b in branches:
            if branch_id and b.id != branch_id:
                continue

            students_list = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
            students = enrollment_based_student_count(b.id)
            groups = Group.query.filter_by(branch_id=b.id).count()
            teachers = Teacher.query.filter_by(branch_id=b.id).count()
            expected = sum((s.fee or 0) for s in students_list)

            pays_query = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv')
            if date_from:
                pays_query = pays_query.filter(Payment.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
            if date_to:
                pays_query = pays_query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))

            pays = pays_query.all()
            payments = sum((p.amount or 0) for p in pays)
            debtors, debt = build_debtors(students_list, pays)
            rate = (payments / expected * 100) if expected > 0 else 0

            summary['branches'] += 1
            summary['students'] += students
            summary['groups'] += groups
            summary['teachers'] += teachers
            summary['payments'] += payments
            summary['expected'] += expected
            summary['debt'] += debt
            summary['debtors'] += len(debtors)
            summary['payments_count'] += len(pays)

            rows.append({
                'id': b.id,
                'branch': b.name,
                'students': students,
                'groups': groups,
                'teachers': teachers,
                'expected': expected,
                'payments': payments,
                'debt': debt,
                'debtors': len(debtors),
                'payments_count': len(pays),
                'rate': rate,
            })

        summary['rate'] = (summary['payments'] / summary['expected'] * 100) if summary['expected'] > 0 else 0
        rows = sorted(rows, key=lambda x: x['payments'], reverse=True)

        return render_template('super_reports.html', rows=rows, summary=summary, branches=branches, selected_branch=branch_id)

    @app.route('/super/logs')
    @login_required('super_admin')
    def super_logs():
        actor_id = request.args.get('actor_id', type=int)
        action = request.args.get('action', '').strip()
        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        query = AuditLog.query
        if actor_id:
            query = query.filter_by(actor_user_id=actor_id)
        if action:
            query = query.filter(AuditLog.action.ilike(f'%{action}%'))
        if date_from:
            query = query.filter(AuditLog.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
        if date_to:
            query = query.filter(AuditLog.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
        logs = query.order_by(AuditLog.id.desc()).limit(500).all()
        users = User.query.order_by(User.full_name.asc()).all()
        user_map = {u.id: u.full_name for u in users}
        return render_template('super_logs.html', logs=logs, users=users, user_map=user_map)

    @app.get('/super/attendance')
    @login_required('super_admin')
    def super_attendance():
        branch_id = request.args.get('branch_id', type=int)
        status = request.args.get('status', '').strip()
        q = request.args.get('q', '').strip()
        date_str = request.args.get('date', '').strip()
        attendance_date = parse_date(date_str) if date_str else None

        query = Attendance.query
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        if status in {'present', 'absent'}:
            query = query.filter_by(status=status)
        if attendance_date:
            query = query.filter_by(attendance_date=attendance_date)
        if q:
            student_ids = [s.id for s in Student.query.filter(Student.full_name.ilike(f'%{q}%')).all()]
            if student_ids:
                query = query.filter(Attendance.student_id.in_(student_ids))
            else:
                query = query.filter(Attendance.id == -1)

        rows = query.order_by(Attendance.attendance_date.desc(), Attendance.id.desc()).limit(300).all()
        student_map = {s.id: s for s in Student.query.filter(Student.id.in_([r.student_id for r in rows])).all()} if rows else {}
        teacher_map = {t.id: t for t in Teacher.query.filter(Teacher.id.in_([r.teacher_id for r in rows if r.teacher_id])).all()} if rows else {}
        branch_map = {b.id: b for b in Branch.query.filter(Branch.id.in_([r.branch_id for r in rows])).all()} if rows else {}
        return render_template(
            'super_attendance.html',
            rows=rows,
            branches=Branch.query.order_by(Branch.name.asc()).all(),
            selected_branch=branch_id,
            selected_status=status,
            selected_date=date_str,
            selected_q=q,
            student_map=student_map,
            teacher_map=teacher_map,
            branch_map=branch_map,
        )

    @app.post('/super/attendance/<int:attendance_id>/edit')
    @login_required('super_admin')
    def super_attendance_edit(attendance_id: int):
        row = Attendance.query.get_or_404(attendance_id)
        new_status = request.form.get('status', '').strip()
        if new_status not in {'present', 'absent'}:
            flash('Status noto‘g‘ri.', 'warning')
            return redirect(url_for('super_attendance'))
        row.status = new_status
        note = request.form.get('note', '').strip()
        row.note = '' if new_status == 'present' else note
        db.session.commit()
        log_action('attendance_corrected', 'attendance', row.id, f'status={new_status}')
        flash('Davomat superadmin tomonidan yangilandi.', 'success')
        return redirect(url_for('super_attendance'))

    @app.route('/super/settings')
    @login_required('super_admin')
    def super_settings():
        last_actions = AuditLog.query.order_by(AuditLog.id.desc()).limit(15).all()
        return render_template(
            'super_settings.html',
            cron_configured=bool(os.getenv('CRON_TOKEN', '').strip()),
            telegram_configured=bool(os.getenv('TELEGRAM_BOT_TOKEN', '').strip() and os.getenv('TELEGRAM_CHAT_ID', '').strip()),
            last_actions=last_actions,
        )

    def supervisor_branch_ids():
        return parse_allowed_branch_ids(User.query.get(session.get('user_id')))


    @app.route('/supervisor/dashboard')
    @login_required('supervisor')
    def supervisor_dashboard():
        branch_ids = supervisor_branch_ids()
        branches = Branch.query.filter(Branch.id.in_(branch_ids)).order_by(Branch.name.asc()).all() if branch_ids else []

        total_students = 0
        total_groups = 0
        total_teachers = 0
        total_payments = 0
        month_payments = 0
        today_payments = 0
        expected_total = 0
        total_debt = 0
        debtors_count = 0

        today = datetime.utcnow().date()
        month_start = today.replace(day=1)

        rows = []
        branch_names = []
        branch_payments = []
        branch_debts = []

        for b in branches:
            students = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
            groups = Group.query.filter_by(branch_id=b.id).count()
            teachers = Teacher.query.filter_by(branch_id=b.id).count()
            payments = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv').all()

            b_total = sum((p.amount or 0) for p in payments)
            b_month = sum((p.amount or 0) for p in payments if p.created_at and p.created_at.date() >= month_start)
            b_today = sum((p.amount or 0) for p in payments if p.created_at and p.created_at.date() == today)
            b_expected = sum((s.fee or 0) for s in students)
            debtors, b_debt = build_debtors(students, payments)

            total_students += len(students)
            total_groups += groups
            total_teachers += teachers
            total_payments += b_total
            month_payments += b_month
            today_payments += b_today
            expected_total += b_expected
            total_debt += b_debt
            debtors_count += len(debtors)

            branch_names.append(b.name)
            branch_payments.append(b_total)
            branch_debts.append(b_debt)

            rows.append({
                'branch': b,
                'students': len(students),
                'groups': groups,
                'teachers': teachers,
                'payments': b_total,
                'month': b_month,
                'today': b_today,
                'expected': b_expected,
                'debt': b_debt,
                'debtors': len(debtors),
                'rate': round((b_total / b_expected * 100), 1) if b_expected else 0,
            })

        stats = {
            'branches': len(branches),
            'students': total_students,
            'groups': total_groups,
            'teachers': total_teachers,
            'payments': total_payments,
            'month_payments': month_payments,
            'today_payments': today_payments,
            'expected': expected_total,
            'debt': total_debt,
            'debtors': debtors_count,
            'rate': round((total_payments / expected_total * 100), 1) if expected_total else 0,
        }

        return render_template(
            'supervisor_dashboard.html',
            stats=stats,
            rows=rows,
            branch_names=branch_names,
            branch_payments=branch_payments,
            branch_debts=branch_debts,
        )


    @app.route('/supervisor/branches')
    @login_required('supervisor')
    def supervisor_branches():
        return redirect(url_for('supervisor_dashboard'))






    @app.context_processor
    def inject_current_permissions():
        user = User.query.get(session.get('user_id')) if session.get('user_id') else None
        perms = []
        if user and user.permissions:
            perms = [x.strip() for x in user.permissions.split(',') if x.strip()]
        return dict(current_permissions=perms)


    @app.post('/super/admin-user/<int:user_id>/edit')
    @login_required('super_admin')
    def super_admin_user_edit(user_id):
        user = User.query.get_or_404(user_id)

        user.full_name = request.form.get('full_name', user.full_name).strip()
        user.username = request.form.get('username', user.username).strip()
        role = request.form.get('role', user.role).strip()

        if role not in ['admin', 'supervisor', 'director']:
            role = 'admin'

        if role in ['supervisor', 'director']:
            user.role = role
            user.branch_id = None
            user.allowed_branches = ','.join(request.form.getlist('allowed_branches'))
            user.permissions = ','.join(request.form.getlist('supervisor_permissions'))
        else:
            user.role = 'admin'
            user.branch_id = request.form.get('branch_id', type=int)
            user.allowed_branches = ''
            user.permissions = ','.join(request.form.getlist('permissions'))

        db.session.commit()
        flash('Foydalanuvchi yangilandi.', 'success')
        return redirect(url_for('super_admins'))


    @app.post('/super/admin-user/<int:user_id>/password')
    @login_required('super_admin')
    def super_admin_user_password(user_id):
        user = User.query.get_or_404(user_id)
        password = request.form.get('new_password', '').strip()
        if password:
            user.password_hash = generate_password_hash(password)
            db.session.commit()
            flash('Parol yangilandi.', 'success')
        return redirect(url_for('super_admins'))

    @app.post('/super/admin-user/<int:user_id>/delete')
    @login_required('super_admin')
    def super_admin_user_delete(user_id):
        user = User.query.get_or_404(user_id)
        if user.role == 'super_admin':
            flash('Superadmin o‘chirilmaydi.', 'danger')
            return redirect(url_for('super_admins'))
        db.session.delete(user)
        db.session.commit()
        flash('Foydalanuvchi o‘chirildi.', 'success')
        return redirect(url_for('super_admins'))


    @app.route('/supervisor/teachers')
    @login_required('supervisor')
    def supervisor_teachers():
        branch_ids = supervisor_branch_ids()
        teachers = Teacher.query.filter(Teacher.branch_id.in_(branch_ids)).order_by(Teacher.full_name.asc()).all() if branch_ids else []
        branches = Branch.query.filter(Branch.id.in_(branch_ids)).order_by(Branch.name.asc()).all() if branch_ids else []
        return render_template_string("""
        {% extends 'supervisor_base.html' %}
        {% block content %}
        <h3>👨‍🏫 Ustozlar</h3>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Ustoz</th><th>Telefon</th><th>Filial</th></tr>
            {% for t in teachers %}
            <tr><td><b>{{ t.full_name }}</b></td><td>{{ t.phone }}</td><td>{{ branch_map.get(t.branch_id, '-') }}</td></tr>
            {% else %}<tr><td colspan="3" class="text-secondary">Ustozlar topilmadi</td></tr>{% endfor %}
          </table>
        </div>
        {% endblock %}
        """, teachers=teachers, branch_map={b.id: b.name for b in branches})

    @app.route('/supervisor/attendance')
    @login_required('supervisor')
    def supervisor_attendance():
        branch_ids = supervisor_branch_ids()
        branch_id = request.args.get('branch_id', type=int)
        if branch_id and branch_id not in branch_ids:
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('supervisor_attendance'))
        query = Attendance.query.filter(Attendance.branch_id.in_(branch_ids)) if branch_ids else Attendance.query.filter(False)
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        date_str = request.args.get('date', '').strip()
        status = request.args.get('status', '').strip()
        if date_str:
            query = query.filter_by(attendance_date=parse_date(date_str))
        if status in {'present', 'absent'}:
            query = query.filter_by(status=status)
        rows = query.order_by(Attendance.attendance_date.desc(), Attendance.id.desc()).limit(500).all()
        student_map = {s.id: s for s in Student.query.filter(Student.id.in_([r.student_id for r in rows])).all()} if rows else {}
        branch_map = {b.id: b for b in Branch.query.filter(Branch.id.in_(branch_ids)).all()} if branch_ids else {}
        return render_template_string("""
        {% extends 'supervisor_base.html' %}
        {% block content %}
        <h3>✅ Davomat</h3>
        <form class="card p-3 mb-3 row g-2" method="get">
          <div class="col-md-3"><input class="form-control" type="date" name="date" value="{{ request.args.get('date','') }}"></div>
          <div class="col-md-3"><select class="form-select" name="branch_id"><option value="">Barcha filiallar</option>{% for b in branches %}<option value="{{ b.id }}" {% if selected_branch==b.id %}selected{% endif %}>{{ b.name }}</option>{% endfor %}</select></div>
          <div class="col-md-3"><select class="form-select" name="status"><option value="">Barcha status</option><option value="present" {% if selected_status=='present' %}selected{% endif %}>Qatnashdi</option><option value="absent" {% if selected_status=='absent' %}selected{% endif %}>Kelmagan</option></select></div>
          <div class="col-md-3 d-grid"><button class="btn btn-primary">Filtrlash</button></div>
        </form>
        <div class="card p-3"><table class="table table-bordered align-middle"><tr><th>Sana</th><th>Filial</th><th>O‘quvchi</th><th>Guruh</th><th>Status</th><th>Izoh</th></tr>{% for r in rows %}{% set s=student_map.get(r.student_id) %}<tr><td>{{ r.attendance_date }}</td><td>{{ branch_map.get(r.branch_id).name if branch_map.get(r.branch_id) else '-' }}</td><td>{{ s.full_name if s else r.student_id }}</td><td>{{ r.group_name }}</td><td>{{ r.status }}</td><td>{{ r.note or '-' }}</td></tr>{% else %}<tr><td colspan="6" class="text-secondary">Ma’lumot yo‘q</td></tr>{% endfor %}</table></div>
        {% endblock %}
        """, rows=rows, branches=list(branch_map.values()), selected_branch=branch_id, selected_status=status, student_map=student_map, branch_map=branch_map)

    @app.route('/supervisor/finance')
    @login_required('supervisor')
    def supervisor_finance():
        branch_ids = supervisor_branch_ids()
        branch_id = request.args.get('branch_id', type=int)
        if branch_id and branch_id not in branch_ids:
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('supervisor_finance'))
        query = Payment.query.filter(Payment.branch_id.in_(branch_ids)).filter(Payment.status != 'Arxiv') if branch_ids else Payment.query.filter(False)
        if branch_id:
            query = query.filter_by(branch_id=branch_id)
        date_from = request.args.get('date_from', '').strip()
        date_to = request.args.get('date_to', '').strip()
        if date_from:
            query = query.filter(Payment.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
        if date_to:
            query = query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
        payments_data = query.order_by(Payment.created_at.desc()).limit(1000).all()
        branches = Branch.query.filter(Branch.id.in_(branch_ids)).order_by(Branch.name.asc()).all() if branch_ids else []
        branch_map = {b.id: b for b in branches}
        totals = {
            'cash': sum((p.amount or 0) for p in payments_data if p.payment_type == 'Naqd'),
            'click': sum((p.amount or 0) for p in payments_data if p.payment_type == 'Click'),
            'terminal': sum((p.amount or 0) for p in payments_data if p.payment_type == 'Terminal'),
        }
        totals['all'] = totals['cash'] + totals['click'] + totals['terminal']
        return render_template_string("""
        {% extends 'supervisor_base.html' %}
        {% block content %}
        <h3>💰 Moliya</h3>
        <form class="card p-3 mb-3 row g-2" method="get">
          <div class="col-md-3"><input class="form-control" type="date" name="date_from" value="{{ request.args.get('date_from','') }}"></div>
          <div class="col-md-3"><input class="form-control" type="date" name="date_to" value="{{ request.args.get('date_to','') }}"></div>
          <div class="col-md-3"><select class="form-select" name="branch_id"><option value="">Barcha filiallar</option>{% for b in branches %}<option value="{{ b.id }}" {% if selected_branch==b.id %}selected{% endif %}>{{ b.name }}</option>{% endfor %}</select></div>
          <div class="col-md-3 d-grid"><button class="btn btn-primary">Filtrlash</button></div>
        </form>
        <div class="row g-3 mb-3"><div class="col-md-3"><div class="card p-3"><small>Jami</small><h4>{{ format_money(totals.all) }}</h4></div></div><div class="col-md-3"><div class="card p-3"><small>Naqd</small><h4>{{ format_money(totals.cash) }}</h4></div></div><div class="col-md-3"><div class="card p-3"><small>Click</small><h4>{{ format_money(totals.click) }}</h4></div></div><div class="col-md-3"><div class="card p-3"><small>Terminal</small><h4>{{ format_money(totals.terminal) }}</h4></div></div></div>
        <div class="card p-3"><table class="table table-bordered align-middle"><tr><th>Sana</th><th>Filial</th><th>O‘quvchi</th><th>Kurs</th><th>Turi</th><th>Miqdor</th></tr>{% for p in payments %}<tr><td>{{ p.created_at|fmt_dt }}</td><td>{{ branch_map.get(p.branch_id).name if branch_map.get(p.branch_id) else '-' }}</td><td>{{ p.student_name }}</td><td>{{ p.course_name }}</td><td>{{ p.payment_type }}</td><td><b>{{ format_money(p.amount) }}</b></td></tr>{% else %}<tr><td colspan="6" class="text-secondary">To‘lovlar yo‘q</td></tr>{% endfor %}</table></div>
        {% endblock %}
        """, payments=payments_data, branches=branches, selected_branch=branch_id, branch_map=branch_map, totals=totals)

    @app.route('/supervisor/reports')
    @login_required('supervisor')
    def supervisor_reports():
        return supervisor_dashboard()

    def director_branch_ids():
        user = User.query.get(session.get('user_id'))
        raw = (user.allowed_branches or '') if user else ''
        return [int(x) for x in raw.split(',') if x.strip().isdigit()]

    def build_branch_finance_rows(branches, date_from=None, date_to=None):
        rows = []
        totals = {
            'branches': 0, 'cash': 0, 'click': 0, 'terminal': 0,
            'expected': 0, 'debt': 0, 'all': 0,
            'payments_count': 0, 'students': 0, 'debtors_count': 0,
            'average_payment': 0, 'collection_rate': 0,
        }
        all_payments_for_list = []

        for b in branches:
            pays_query = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv')
            if date_from:
                pays_query = pays_query.filter(Payment.created_at >= datetime.strptime(date_from, '%Y-%m-%d'))
            if date_to:
                pays_query = pays_query.filter(Payment.created_at <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))

            pays = pays_query.order_by(Payment.created_at.desc()).all()
            all_payments_for_list.extend(pays)

            cash = sum((p.amount or 0) for p in pays if p.payment_type == 'Naqd')
            click = sum((p.amount or 0) for p in pays if p.payment_type == 'Click')
            terminal = sum((p.amount or 0) for p in pays if p.payment_type == 'Terminal')
            total = cash + click + terminal
            students = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
            expected = sum((s.fee or 0) for s in students)
            debtors, debt = build_debtors(students, pays)
            collection_rate = round((total / expected * 100), 1) if expected else 0

            totals['branches'] += 1
            totals['cash'] += cash
            totals['click'] += click
            totals['terminal'] += terminal
            totals['expected'] += expected
            totals['debt'] += debt
            totals['all'] += total
            totals['payments_count'] += len(pays)
            totals['students'] += len(students)
            totals['debtors_count'] += len(debtors)

            rows.append({
                'id': b.id,
                'branch': b.name,
                'students': len(students),
                'payments_count': len(pays),
                'cash': cash,
                'click': click,
                'terminal': terminal,
                'expected': expected,
                'debt': debt,
                'debtors_count': len(debtors),
                'collection_rate': collection_rate,
                'total': total,
            })

        totals['average_payment'] = round(totals['all'] / totals['payments_count'], 2) if totals['payments_count'] else 0
        totals['collection_rate'] = round(totals['all'] / totals['expected'] * 100, 1) if totals['expected'] else 0
        recent_payments = sorted(all_payments_for_list, key=lambda p: p.created_at or datetime.min, reverse=True)[:20]
        return rows, totals, recent_payments

    @app.route('/director/dashboard')
    @login_required('director')
    def director_dashboard():
        ids = director_branch_ids()
        branches = Branch.query.filter(Branch.id.in_(ids)).order_by(Branch.name.asc()).all() if ids else []

        data = []
        totals = {
            'branches': len(branches),
            'students': 0,
            'groups': 0,
            'teachers': 0,
            'payments': 0,
            'debt': 0,
            'debtors': 0,
            'coverage': 0
        }

        for b in branches:
            students = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
            groups = Group.query.filter_by(branch_id=b.id).count()
            teachers = Teacher.query.filter_by(branch_id=b.id).count()
            payments = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv').all()

            pay_sum = sum((p.amount or 0) for p in payments)
            debtors, debt = build_debtors(students, payments)
            expected = pay_sum + debt
            coverage = round((pay_sum / expected * 100), 1) if expected else 0

            totals['students'] += len(students)
            totals['groups'] += groups
            totals['teachers'] += teachers
            totals['payments'] += pay_sum
            totals['debt'] += debt
            totals['debtors'] += len(debtors)

            data.append({
                'branch': b,
                'students': len(students),
                'groups': groups,
                'teachers': teachers,
                'payments': pay_sum,
                'debt': debt,
                'debtors': len(debtors),
                'coverage': coverage
            })

        total_expected = totals['payments'] + totals['debt']
        totals['coverage'] = round((totals['payments'] / total_expected * 100), 1) if total_expected else 0

        top_income = sorted(data, key=lambda x: x['payments'], reverse=True)
        top_debt = sorted(data, key=lambda x: x['debt'], reverse=True)
        top_debtors = sorted(data, key=lambda x: x['debtors'], reverse=True)

        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}

        <div class="card mb-3 p-3">
          <div class="d-flex justify-content-between align-items-center">
            <div>
              <small class="text-secondary">Filial</small>
              <h5 class="fw-bold mb-0">Biriktirilgan filiallar</h5>
            </div>
            <span class="badge bg-primary">Filial direktori</span>
          </div>
        </div>

        <h2 class="fw-bold mb-1">📊 Filial Direktori Dashboard</h2>
        <p class="text-secondary mb-3">Faqat biriktirilgan filiallar bo‘yicha kengaytirilgan monitoring</p>

        <div class="row g-3 mb-3">
          <div class="col-md-3"><div class="card p-3"><small>Filiallar</small><h3>{{ totals.branches }}</h3></div></div>
          <div class="col-md-3"><div class="card p-3"><small>O‘quvchilar</small><h3>{{ totals.students }}</h3><small>Guruhlar: {{ totals.groups }}</small></div></div>
          <div class="col-md-3"><div class="card p-3"><small>O‘qituvchilar</small><h3>{{ totals.teachers }}</h3><small>Qarzdorlar: {{ totals.debtors }}</small></div></div>
          <div class="col-md-3"><div class="card p-3"><small>Jami tushum</small><h3>{{ format_money(totals.payments) }}</h3></div></div>

          <div class="col-md-4"><div class="card p-3"><small>Kutilgan summa</small><h3>{{ format_money(totals.payments + totals.debt) }}</h3></div></div>
          <div class="col-md-4"><div class="card p-3"><small>Jami qarz</small><h3>{{ format_money(totals.debt) }}</h3></div></div>
          <div class="col-md-4"><div class="card p-3"><small>Qoplanish</small><h3>{{ totals.coverage }}%</h3></div></div>
        </div>

        <div class="row g-3 mb-3">
          <div class="col-md-7">
            <div class="card p-3">
              <h5 class="fw-bold">Top tushum filiallar</h5>
              {% for r in top_income %}
              <div class="d-flex justify-content-between border-bottom py-2">
                <span>{{ r.branch.name }}</span>
                <b>{{ format_money(r.payments) }}</b>
              </div>
              {% endfor %}
            </div>
          </div>

          <div class="col-md-5">
            <div class="card p-3">
              <h5 class="fw-bold">Eng ko‘p qarzdor filiallar</h5>
              {% for r in top_debtors %}
              <div class="d-flex justify-content-between border-bottom py-2">
                <span>{{ r.branch.name }}</span>
                <b>{{ r.debtors }} ta</b>
              </div>
              {% endfor %}
            </div>
          </div>
        </div>

        <div class="card p-3">
          <h5 class="fw-bold mb-3">🏫 Biriktirilgan filiallar</h5>
          <div class="table-responsive">
            <table class="table align-middle">
              <thead class="table-light">
                <tr>
                  <th>Filial</th>
                  <th>Status</th>
                  <th>O‘quvchi</th>
                  <th>Guruh</th>
                  <th>O‘qituvchi</th>
                  <th>Tushum</th>
                  <th>Qarz</th>
                  <th>Qarzdor</th>
                  <th>Qoplanish</th>
                  <th>Amal</th>
                </tr>
              </thead>
              <tbody>
              {% for r in data %}
                <tr>
                  <td><b>{{ r.branch.name }}</b></td>
                  <td><span class="badge bg-success">Aktiv</span></td>
                  <td>{{ r.students }}</td>
                  <td>{{ r.groups }}</td>
                  <td>{{ r.teachers }}</td>
                  <td><b>{{ format_money(r.payments) }}</b></td>
                  <td>{{ format_money(r.debt) }}</td>
                  <td>{{ r.debtors }}</td>
                  <td>{{ r.coverage }}%</td>
                  <td><a class="btn btn-sm btn-outline-primary" href="{{ url_for('director_branch_detail', branch_id=r.branch.id) }}">Ko‘rish</a></td>
                </tr>
              {% endfor %}
              </tbody>
            </table>
          </div>
        </div>

        {% endblock %}
        """, data=data, totals=totals, top_income=top_income, top_debt=top_debt, top_debtors=top_debtors, format_money=format_money)

    @app.get('/director/branches/<int:branch_id>')
    @login_required('director')
    def director_branch_detail(branch_id: int):
        perms = get_effective_permissions()
        if not ({'dashboard', 'payments', 'finance'} & set(perms)):
            flash('Bu filial tafsilotlarini ko‘rish uchun ruxsat yo‘q.', 'warning')
            return redirect(url_for('home'))
        ids = director_branch_ids()
        if branch_id not in ids:
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_dashboard'))

        can_manage_payments = bool({'payments', 'finance'} & set(perms))
        branch = Branch.query.get_or_404(branch_id)
        students = Student.query.filter_by(branch_id=branch.id).filter(Student.status != 'Arxiv').order_by(Student.full_name.asc()).all()
        groups = Group.query.filter_by(branch_id=branch.id).all()
        teachers = Teacher.query.filter_by(branch_id=branch.id).all()
        payments = Payment.query.filter_by(branch_id=branch.id).filter(Payment.status != 'Arxiv').order_by(Payment.created_at.desc()).all()
        total_payments = sum((p.amount or 0) for p in payments)
        cash = sum((p.amount or 0) for p in payments if p.payment_type == 'Naqd')
        click = sum((p.amount or 0) for p in payments if p.payment_type == 'Click')
        terminal = sum((p.amount or 0) for p in payments if p.payment_type == 'Terminal')
        debtors, total_debt = build_debtors(students, payments)
        expected = sum((s.fee or 0) for s in students)
        collection_rate = round((total_payments / expected * 100), 1) if expected else 0
        return render_template(
            'super_branch_detail.html',
            branch=branch,
            students=students,
            payments=payments,
            stats={
                'students': enrollment_based_student_count(branch.id),
                'groups': len(groups),
                'teachers': len(teachers),
                'total_payments': total_payments,
                'cash': cash,
                'click': click,
                'terminal': terminal,
                'expected': expected,
                'total_debt': total_debt,
                'debtors_count': len(debtors),
                'collection_rate': collection_rate,
                'payment_count': len(payments),
            },
            debtors=debtors[:10],
            payment_types=PAYMENT_TYPES,
            groups=Group.query.filter_by(branch_id=branch.id).order_by(Group.name.asc()).all(),
            student_map={s.full_name: s for s in students},
            layout_template='director_base.html',
            back_endpoint='director_finance' if can_manage_payments else 'director_dashboard',
            readonly=not can_manage_payments,
            payment_edit_endpoint='director_payment_edit',
            payment_delete_endpoint='director_payment_delete',
        )


    @app.post('/director/payments/<int:payment_id>/edit')
    @login_required('director')
    def director_payment_edit(payment_id: int):
        payment = Payment.query.get_or_404(payment_id)
        if payment.branch_id not in director_branch_ids():
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_finance'))

        amount = request.form.get('amount', type=float) or 0
        if amount <= 0:
            flash('To‘lov miqdori 0 dan katta bo‘lishi kerak.', 'warning')
            return redirect(url_for('director_branch_detail', branch_id=payment.branch_id))

        payment.amount = amount
        payment.payment_type = request.form.get('payment_type', payment.payment_type)

        new_group_name = request.form.get('group_name', '').strip()
        student = Student.query.filter_by(branch_id=payment.branch_id, full_name=payment.student_name).first()
        if new_group_name:
            group = Group.query.filter_by(branch_id=payment.branch_id, name=new_group_name).first()
            if group and student:
                student.group_name = group.name
                en = Enrollment.query.filter_by(student_id=student.id, group_name=group.name).first()
                if en:
                    student.course_name = en.course_name
                    student.fee = en.fee
                    payment.course_name = en.course_name

        pay_date = parse_date(request.form.get('payment_date'))
        if pay_date:
            old_time = payment.created_at.time().replace(microsecond=0) if payment.created_at else datetime.utcnow().time().replace(microsecond=0)
            payment.created_at = datetime.combine(pay_date, old_time)

        db.session.commit()
        log_action('director_payment_edited', 'payment', payment.id, f'student={payment.student_name};amount={payment.amount}')
        flash('To‘lov direktor tomonidan yangilandi.', 'success')
        return redirect(url_for('director_branch_detail', branch_id=payment.branch_id))


    @app.post('/director/payments/<int:payment_id>/delete')
    @login_required('director')
    def director_payment_delete(payment_id: int):
        payment = Payment.query.get_or_404(payment_id)
        if payment.branch_id not in director_branch_ids():
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_finance'))
        branch_id = payment.branch_id
        student_name = payment.student_name
        amount = payment.amount
        db.session.delete(payment)
        db.session.commit()
        log_action('director_payment_deleted', 'payment', payment_id, f'student={student_name};amount={amount}')
        flash('To‘lov direktor tomonidan o‘chirildi.', 'success')
        return redirect(url_for('director_branch_detail', branch_id=branch_id))


    @app.route('/director/teachers')
    @login_required('director')
    def director_teachers():
        ids = director_branch_ids()
        teachers = Teacher.query.filter(Teacher.branch_id.in_(ids)).order_by(Teacher.full_name.asc()).all() if ids else []
        branch_map = {b.id: b for b in Branch.query.filter(Branch.id.in_(ids)).all()} if ids else {}
        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}
        <h3>👨‍🏫 Ustozlar</h3>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Ustoz</th><th>Filial</th><th>Telefon</th></tr>
            {% for t in teachers %}
            <tr><td><b>{{ t.full_name }}</b></td><td>{{ branch_map.get(t.branch_id).name if branch_map.get(t.branch_id) else '-' }}</td><td>{{ t.phone or '-' }}</td></tr>
            {% endfor %}
          </table>
        </div>
        {% endblock %}
        """, teachers=teachers, branch_map=branch_map)

    @app.route('/director/finance')
    @login_required('director')
    def director_finance():
        ids = director_branch_ids()
        selected_branch = request.args.get('branch_id', type=int)
        if selected_branch and selected_branch not in ids:
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_finance'))
        branches_query = Branch.query.filter(Branch.id.in_(ids)) if ids else Branch.query.filter(False)
        if selected_branch:
            branches_query = branches_query.filter(Branch.id == selected_branch)
        branches = branches_query.order_by(Branch.name.asc()).all()
        all_allowed_branches = Branch.query.filter(Branch.id.in_(ids)).order_by(Branch.name.asc()).all() if ids else []
        date_from = request.args.get('date_from')
        date_to = request.args.get('date_to')
        rows, totals, recent_payments = build_branch_finance_rows(branches, date_from, date_to)
        return render_template(
            'super_finance.html',
            rows=rows,
            branches=all_allowed_branches,
            selected_branch=selected_branch,
            totals=totals,
            recent_payments=recent_payments,
            branch_map={b.id: b for b in all_allowed_branches},
            layout_template='director_base.html',
            detail_endpoint='director_branch_detail',
            page_title='💰 Moliya',
            page_subtitle='Faqat biriktirilgan filiallar bo‘yicha tushum, qarz va to‘lovlar monitoringi',
        )

    @app.route('/director/reports')
    @login_required('director')
    def director_reports():
        return director_dashboard()

    @app.route('/director/attendance')
    @login_required('director')
    def director_attendance():
        ids = director_branch_ids()
        selected_branch = request.args.get('branch_id', type=int)
        status = request.args.get('status', '').strip()
        q = request.args.get('q', '').strip()
        date_str = request.args.get('date', '').strip()
        attendance_date = parse_date(date_str) if date_str else None

        if selected_branch and selected_branch not in ids:
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_attendance'))

        query = Attendance.query.filter(Attendance.branch_id.in_(ids)) if ids else Attendance.query.filter(False)
        if selected_branch:
            query = query.filter_by(branch_id=selected_branch)
        if status in {'present', 'absent'}:
            query = query.filter_by(status=status)
        if attendance_date:
            query = query.filter_by(attendance_date=attendance_date)
        if q:
            student_ids = [s.id for s in Student.query.filter(Student.branch_id.in_(ids)).filter(Student.full_name.ilike(f'%{q}%')).all()] if ids else []
            query = query.filter(Attendance.student_id.in_(student_ids)) if student_ids else query.filter(Attendance.id == -1)

        rows = query.order_by(Attendance.attendance_date.desc(), Attendance.id.desc()).limit(300).all()
        student_map = {s.id: s for s in Student.query.filter(Student.id.in_([r.student_id for r in rows])).all()} if rows else {}
        teacher_map = {t.id: t for t in Teacher.query.filter(Teacher.id.in_([r.teacher_id for r in rows if r.teacher_id])).all()} if rows else {}
        branch_map = {b.id: b for b in Branch.query.filter(Branch.id.in_(ids)).all()} if ids else {}
        branches = [branch_map[x] for x in ids if x in branch_map]
        return render_template(
            'super_attendance.html',
            rows=rows,
            branches=branches,
            selected_branch=selected_branch,
            selected_status=status,
            selected_date=date_str,
            selected_q=q,
            student_map=student_map,
            teacher_map=teacher_map,
            branch_map=branch_map,
            layout_template='director_base.html',
            page_title='Davomat nazorati',
            edit_endpoint='director_attendance_edit',
        )


    @app.post('/director/attendance/<int:attendance_id>/edit')
    @login_required('director')
    def director_attendance_edit(attendance_id: int):
        row = Attendance.query.get_or_404(attendance_id)
        if row.branch_id not in director_branch_ids():
            flash('Bu filial sizga biriktirilmagan.', 'warning')
            return redirect(url_for('director_attendance'))
        new_status = request.form.get('status', '').strip()
        if new_status not in {'present', 'absent'}:
            flash('Status noto‘g‘ri.', 'warning')
            return redirect(url_for('director_attendance'))
        row.status = new_status
        note = request.form.get('note', '').strip()
        row.note = '' if new_status == 'present' else note
        db.session.commit()
        log_action('director_attendance_corrected', 'attendance', row.id, f'status={new_status}')
        flash('Davomat direktor tomonidan yangilandi.', 'success')
        return redirect(request.referrer or url_for('director_attendance'))


    @app.route('/director/students')
    @login_required('director')
    def director_students():
        ids = director_branch_ids()
        q = request.args.get('q', '').strip()
        branch_id = request.args.get('branch_id', type=int)

        branches = Branch.query.filter(Branch.id.in_(ids)).order_by(Branch.name.asc()).all() if ids else []

        query = Student.query.filter(Student.branch_id.in_(ids)).filter(Student.status != 'Arxiv') if ids else Student.query.filter(False)

        if branch_id:
            query = query.filter(Student.branch_id == branch_id)

        if q:
            like = f"%{q}%"
            query = query.filter(db.or_(Student.full_name.like(like), Student.phone.like(like)))

        students = query.order_by(Student.full_name.asc()).limit(1000).all()
        branch_map = {b.id: b for b in branches}

        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}

        <div class="card mb-3 p-3">
          <div>
            <small class="text-secondary">Filial</small>
            <h5 class="fw-bold mb-0">Biriktirilgan filiallar</h5>
          </div>
        </div>

        <h2 class="fw-bold mb-3">🎒 O‘quvchilar</h2>

        <div class="card p-3 mb-3">
          <form class="row g-2">
            <div class="col-md-5">
              <label class="form-label">O‘quvchi qidiruvi</label>
              <input class="form-control" name="q" value="{{ request.args.get('q','') }}" placeholder="FISH yoki telefon">
            </div>

            <div class="col-md-5">
              <label class="form-label">Filial</label>
              <select class="form-select" name="branch_id">
                <option value="">Barcha filiallar</option>
                {% for b in branches %}
                <option value="{{ b.id }}" {% if request.args.get('branch_id', type=int)==b.id %}selected{% endif %}>{{ b.name }}</option>
                {% endfor %}
              </select>
            </div>

            <div class="col-md-2 d-grid">
              <label class="form-label">&nbsp;</label>
              <button class="btn btn-primary">Filtrlash</button>
            </div>
          </form>
        </div>

        <div class="card p-3">
          <h5 class="fw-bold mb-3">Topilgan o‘quvchilar</h5>
          <div class="table-responsive">
            <table class="table align-middle">
              <thead class="table-light">
                <tr>
                  <th>O‘quvchi</th>
                  <th>Telefon</th>
                  <th>Kurs</th>
                  <th>Filial</th>
                  <th>Status</th>
                  <th>Amal</th>
                </tr>
              </thead>
              <tbody>
              {% for s in students %}
                <tr>
                  <td><b>{{ s.full_name }}</b></td>
                  <td>{{ s.phone or '-' }}</td>
                  <td>{{ s.course_name or '-' }}</td>
                  <td>{{ branch_map.get(s.branch_id).name if branch_map.get(s.branch_id) else '-' }}</td>
                  <td><span class="badge bg-success">{{ s.status or 'Aktiv' }}</span></td>
                  <td>
                    <a class="btn btn-sm btn-outline-primary" href="{{ url_for('director_student_profile', student_id=s.id) }}">Ko‘rish</a>
                  </td>
                </tr>
              {% else %}
                <tr><td colspan="6" class="text-secondary">Ma’lumot topilmadi</td></tr>
              {% endfor %}
              </tbody>
            </table>
          </div>
        </div>

        {% endblock %}
        """, students=students, branches=branches, branch_map=branch_map)


    
    @app.route('/director/students/<int:student_id>')
    @login_required('director')
    def director_student_profile(student_id):
        ids = director_branch_ids()
        student = Student.query.get_or_404(student_id)

        if student.branch_id not in ids:
            flash('Bu o‘quvchi sizga biriktirilgan filialga tegishli emas.', 'warning')
            return redirect(url_for('director_students'))

        enrollments = Enrollment.query.filter_by(student_id=student.id).all() if 'Enrollment' in globals() else []
        payments = Payment.query.filter_by(student_name=student.full_name, branch_id=student.branch_id).filter(Payment.status != 'Arxiv').order_by(Payment.created_at.desc()).all()
        attendance_rows = Attendance.query.filter_by(student_id=student.id).order_by(Attendance.attendance_date.desc()).limit(100).all()

        total_course = sum((e.fee or 0) for e in enrollments if (e.status or 'Aktiv') != 'Arxiv') if enrollments else (student.fee or 0)
        total_paid = sum((p.amount or 0) for p in payments)
        debt = max(total_course - total_paid, 0)

        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}

        <div class="card mb-3 p-3">
          <div class="d-flex justify-content-between align-items-center">
            <div>
              <small class="text-secondary">O‘quvchi profili</small>
              <h4 class="fw-bold mb-0">{{ student.full_name }}</h4>
            </div>
            <a class="btn btn-outline-secondary" href="{{ url_for('director_students') }}">← Orqaga</a>
          </div>
        </div>

        <div class="card p-3 mb-3">
          <div class="row g-3">
            <div class="col-md-3"><b>FISH:</b> {{ student.full_name }}</div>
            <div class="col-md-3"><b>Yosh:</b> {{ student.age or '-' }}</div>
            <div class="col-md-3"><b>Telefon:</b> {{ student.phone or '-' }}</div>
            <div class="col-md-3"><b>Status:</b> {{ student.status or 'Aktiv' }}</div>
            <div class="col-md-3"><b>Filial:</b> {{ student.branch.name if student.branch else '-' }}</div>
            <div class="col-md-3"><b>Kurs:</b> {{ student.course_name or '-' }}</div>
            <div class="col-md-3"><b>Guruh:</b> {{ student.group_name or '-' }}</div>
            <div class="col-md-3"><b>Kelgan sana:</b> {{ student.created_at|fmt_dt if student.created_at else '-' }}</div>
          </div>
        </div>

        <div class="row g-3 mb-3">
          <div class="col-md-4"><div class="card p-3"><small>Jami kurs summasi</small><h3>{{ format_money(total_course) }}</h3></div></div>
          <div class="col-md-4"><div class="card p-3"><small>To‘langan</small><h3>{{ format_money(total_paid) }}</h3></div></div>
          <div class="col-md-4"><div class="card p-3"><small>Qarz</small><h3 class="text-danger">{{ format_money(debt) }}</h3></div></div>
        </div>

        <div class="card p-3 mb-3">
          <h5 class="fw-bold">To‘lovlar tarixi</h5>
          <div class="table-responsive">
            <table class="table align-middle">
              <thead class="table-light">
                <tr><th>Sana</th><th>Kurs</th><th>Qaysi oy uchun</th><th>Miqdor</th><th>To‘lov turi</th></tr>
              </thead>
              <tbody>
                {% for p in payments %}
                <tr>
                  <td>{{ p.created_at|fmt_dt }}</td>
                  <td>{{ p.course_name }}</td>
                  <td>{{ p.payment_month or '-' }}</td>
                  <td><b>{{ format_money(p.amount) }}</b></td>
                  <td>{{ p.payment_type }}</td>
                </tr>
                {% else %}
                <tr><td colspan="5" class="text-secondary">To‘lovlar yo‘q</td></tr>
                {% endfor %}
              </tbody>
            </table>
          </div>
        </div>

        <div class="card p-3">
          <h5 class="fw-bold">Davomat tarixi</h5>
          <div class="table-responsive">
            <table class="table align-middle">
              <thead class="table-light">
                <tr><th>Sana</th><th>Guruh</th><th>Status</th><th>Sabab/Izoh</th></tr>
              </thead>
              <tbody>
                {% for a in attendance_rows %}
                <tr>
                  <td>{{ a.attendance_date|fmt_d }}</td>
                  <td>{{ a.group_name or '-' }}</td>
                  <td>{{ a.status }}</td>
                  <td>{{ a.note or '-' }}</td>
                </tr>
                {% else %}
                <tr><td colspan="4" class="text-secondary">Davomat yozuvlari yo‘q</td></tr>
                {% endfor %}
              </tbody>
            </table>
          </div>
        </div>

        {% endblock %}
        """, student=student, enrollments=enrollments, payments=payments, attendance_rows=attendance_rows,
            total_course=total_course, total_paid=total_paid, debt=debt, format_money=format_money)



    @app.route('/director/debtors')
    @login_required('director')
    def director_debtors():
        ids = director_branch_ids()
        rows = []
        if ids:
            branches = Branch.query.filter(Branch.id.in_(ids)).all()
            for b in branches:
                students = Student.query.filter_by(branch_id=b.id).filter(Student.status != 'Arxiv').all()
                payments = Payment.query.filter_by(branch_id=b.id).filter(Payment.status != 'Arxiv').all()
                debtors, total = build_debtors(students, payments)
                for d in debtors:
                    if isinstance(d, tuple):
                        student, debt = d
                        row = {
                            'name': student.full_name,
                            'phone': student.phone,
                            'course': student.group_name or student.course_name,
                            'debt': debt,
                            'branch_name': b.name
                        }
                        rows.append(row)
                    else:
                        d['branch_name'] = b.name
                        rows.append(d)
        rows = sorted(rows, key=lambda x: x.get('debt', 0), reverse=True)[:500]
        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}
        <h3>🔴 Qarzdorlar</h3>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Filial</th><th>O‘quvchi</th><th>Telefon</th><th>Guruh/Kurs</th><th>Qarz</th></tr>
            {% for d in rows %}
            <tr>
              <td>{{ d.branch_name }}</td>
              <td><b>{{ d.name }}</b></td>
              <td>{{ d.phone or '-' }}</td>
              <td>{{ d.course or '-' }}</td>
              <td><b>{{ format_money(d.debt) }}</b></td>
            </tr>
            {% endfor %}
          </table>
        </div>
        {% endblock %}
        """, rows=rows)

    @app.route('/director/groups')
    @login_required('director')
    def director_groups():
        ids = director_branch_ids()
        groups = Group.query.filter(Group.branch_id.in_(ids)).order_by(Group.name.asc()).all() if ids else []
        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}
        <h3>👥 Guruhlar</h3>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Guruh</th><th>Filial</th><th>Ustoz</th><th>O‘quvchilar</th></tr>
            {% for g in groups %}
            <tr>
              <td><b>{{ g.name }}</b></td>
              <td>{{ g.branch.name if g.branch else '-' }}</td>
              <td>{{ g.teacher.full_name if g.teacher else '-' }}</td>
              <td>{{ g.students|length if g.students is defined else '-' }}</td>
            </tr>
            {% endfor %}
          </table>
        </div>
        {% endblock %}
        """, groups=groups)


    @app.route('/director/admin-payments')
    @login_required('director')
    def director_admin_payments():
        ids = director_branch_ids()
        admins = User.query.filter(User.role=='admin', User.branch_id.in_(ids)).all() if ids else []
        rows = []
        for a in admins:
            total = db.session.query(db.func.coalesce(db.func.sum(Payment.amount), 0)).filter(Payment.branch_id==a.branch_id).scalar() or 0
            rows.append({'admin': a, 'total': total})
        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}
        <h3>👨‍💼 Adminlar qabul qilgan to‘lovlar</h3>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Admin</th><th>Login</th><th>Filial</th><th>Filial tushumi</th></tr>
            {% for r in rows %}
            <tr><td><b>{{ r.admin.full_name }}</b></td><td>{{ r.admin.username }}</td><td>{{ r.admin.branch.name if r.admin.branch else '-' }}</td><td><b>{{ format_money(r.total) }}</b></td></tr>
            {% endfor %}
          </table>
        </div>
        {% endblock %}
        """, rows=rows)

    @app.route('/director/today')
    @login_required('director')
    def director_today():
        from datetime import datetime
        ids = director_branch_ids()
        today = datetime.utcnow().date()
        payments = Payment.query.filter(Payment.branch_id.in_(ids)).filter(Payment.status != 'Arxiv').all() if ids else []
        today_payments = [p for p in payments if p.created_at and p.created_at.date() == today]
        total = sum((p.amount or 0) for p in today_payments)
        by_type = {}
        for p in today_payments:
            by_type[p.payment_type or 'Noma’lum'] = by_type.get(p.payment_type or 'Noma’lum', 0) + (p.amount or 0)
        return render_template_string("""
        {% extends 'director_base.html' %}
        {% block content %}
        <h3>📅 Bugungi tushum</h3>
        <div class="row g-2 mb-3">
          <div class="col-md-3"><div class="card p-3"><small>Bugun jami</small><h4>{{ format_money(total) }}</h4></div></div>
          {% for k,v in by_type.items() %}
          <div class="col-md-3"><div class="card p-3"><small>{{ k }}</small><h4>{{ format_money(v) }}</h4></div></div>
          {% endfor %}
        </div>
        <div class="card p-3">
          <table class="table table-bordered align-middle">
            <tr><th>Sana</th><th>Filial</th><th>O‘quvchi</th><th>Turi</th><th>Miqdor</th></tr>
            {% for p in today_payments %}
            <tr><td>{{ p.created_at.strftime('%H:%M') if p.created_at else '-' }}</td><td>{{ p.branch.name if p.branch else '-' }}</td><td>{{ p.student_name }}</td><td>{{ p.payment_type }}</td><td><b>{{ format_money(p.amount) }}</b></td></tr>
            {% endfor %}
          </table>
        </div>
        {% endblock %}
        """, total=total, by_type=by_type, today_payments=today_payments)


    with app.app_context():
        db.create_all()
        alter_stmts = [
            "ALTER TABLE staff ADD COLUMN photo_path VARCHAR(255) DEFAULT ''",
            "ALTER TABLE staff ADD COLUMN cv_path VARCHAR(255) DEFAULT ''",
            "ALTER TABLE staff ADD COLUMN status VARCHAR(20) DEFAULT 'Aktiv'",
            "ALTER TABLE \"group\" ADD COLUMN start_date DATE",
            "ALTER TABLE branch ADD COLUMN status VARCHAR(20) DEFAULT 'Aktiv'",
            "ALTER TABLE branch ADD COLUMN created_at DATETIME",
            "ALTER TABLE payment ADD COLUMN created_by INTEGER",
            "ALTER TABLE payment ADD COLUMN status VARCHAR(20) DEFAULT 'Aktiv'",
            "ALTER TABLE user ADD COLUMN permissions VARCHAR(255) DEFAULT ''",
            "ALTER TABLE user ADD COLUMN teacher_id INTEGER",
            "ALTER TABLE user ADD COLUMN allowed_branches TEXT DEFAULT '',"
            "ALTER TABLE student ADD COLUMN archived_from VARCHAR(40) DEFAULT ''",
            "ALTER TABLE staff ADD COLUMN archived_from VARCHAR(40) DEFAULT ''",
            "ALTER TABLE attendance ADD COLUMN branch_id INTEGER",
            "ALTER TABLE attendance ADD COLUMN note VARCHAR(255) DEFAULT ''",
            "ALTER TABLE attendance ADD COLUMN marked_by_user_id INTEGER",
            "ALTER TABLE enrollment ADD COLUMN created_at DATETIME",
        ]
        for stmt in alter_stmts:
            try:
                db.session.execute(db.text(stmt))
                db.session.commit()
            except Exception:
                db.session.rollback()
        try:
            db.session.execute(db.text("UPDATE branch SET status='Aktiv' WHERE status IS NULL OR status=''"))
            db.session.execute(db.text("UPDATE branch SET created_at=CURRENT_TIMESTAMP WHERE created_at IS NULL"))
            db.session.execute(db.text("UPDATE payment SET status='Aktiv' WHERE status IS NULL OR status=''"))
            db.session.execute(db.text("UPDATE user SET permissions=:allp WHERE role='admin' AND (permissions IS NULL OR permissions='')"), {'allp': ','.join(ADMIN_MODULES)})
            db.session.commit()
        except Exception:
            db.session.rollback()

    return app


app = create_app()



# === ADMIN PAYMENT DATE GUARD ===
@app.before_request
def _admin_payment_date_guard():
    from flask import request, session, flash, redirect
    from datetime import datetime
    from zoneinfo import ZoneInfo

    if request.method != 'POST':
        return None

    if session.get('role') != 'admin':
        return None

    if not request.path.startswith('/admin/payments'):
        return None

    raw_date = (request.form.get('payment_date') or '').strip()
    if not raw_date:
        return None

    parsed = None
    for fmt in ('%Y-%m-%d', '%d.%m.%Y', '%d-%m-%Y'):
        try:
            parsed = datetime.strptime(raw_date, fmt).date()
            break
        except ValueError:
            pass

    if not parsed:
        flash('To‘lov sanasi noto‘g‘ri formatda.', 'danger')
        return redirect(request.referrer or '/admin/payments')

    today = datetime.now(ZoneInfo('Asia/Tashkent')).date()

    if parsed < today:
        flash('Admin eski sana bilan to‘lov kirita olmaydi. Eski sanani faqat superadmin tuzatadi.', 'danger')
        return redirect(request.referrer or '/admin/payments')

    return None
# === /ADMIN PAYMENT DATE GUARD ===


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.getenv('PORT', '8000')), debug=os.getenv('FLASK_DEBUG', '0') == '1')
