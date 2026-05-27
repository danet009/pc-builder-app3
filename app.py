from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, send_file, session
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime
import pandas as pd
import os
import json
import threading
import time
import random
from functools import wraps
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import tempfile

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-here'
app.config['SQLALCHEMY_DATABASE_URI'] = 'postgresql://postgres:12345@localhost/pc_builder'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'

# ==================== МОДЕЛИ ====================

class User(UserMixin, db.Model):
    __tablename__ = 'user'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(100), unique=True, nullable=False)
    email = db.Column(db.String(100), unique=True, nullable=False)
    password = db.Column(db.String(200), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    is_admin = db.Column(db.Boolean, default=False)

class CPU(db.Model):
    __tablename__ = 'cpu'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    socket = db.Column(db.String(50))
    tdp = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class Motherboard(db.Model):
    __tablename__ = 'motherboard'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    socket = db.Column(db.String(50))
    form_factor = db.Column(db.String(50))
    ram_type = db.Column(db.String(20))
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class RAM(db.Model):
    __tablename__ = 'ram'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    ram_type = db.Column(db.String(20))
    capacity = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class VideoCard(db.Model):
    __tablename__ = 'videocard'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    chipset = db.Column(db.String(100))
    power_consumption = db.Column(db.Integer)
    min_psu_wattage = db.Column(db.Integer)
    length = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class PowerSupply(db.Model):
    __tablename__ = 'powersupply'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    wattage = db.Column(db.Integer)
    rating = db.Column(db.String(50))
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class Storage(db.Model):
    __tablename__ = 'storage'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    storage_type = db.Column(db.String(20))
    interface = db.Column(db.String(20))
    capacity = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class Case(db.Model):
    __tablename__ = 'case'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    form_factor = db.Column(db.String(50))
    max_gpu_length = db.Column(db.Integer)
    max_cooler_height = db.Column(db.Integer)
    fans_included = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class Cooler(db.Model):
    __tablename__ = 'cooler'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    socket = db.Column(db.String(50))
    cooler_type = db.Column(db.String(50))
    tdp = db.Column(db.Integer)
    height = db.Column(db.Integer)
    radiator_size = db.Column(db.Integer)
    fan_count = db.Column(db.Integer)
    price = db.Column(db.Integer, nullable=False)
    reliability = db.Column(db.Float, default=3.0)

class SavedBuild(db.Model):
    __tablename__ = 'saved_build'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'))
    name = db.Column(db.String(200), nullable=False)
    cpu_id = db.Column(db.Integer, db.ForeignKey('cpu.id'))
    motherboard_id = db.Column(db.Integer, db.ForeignKey('motherboard.id'))
    ram_id = db.Column(db.Integer, db.ForeignKey('ram.id'))
    gpu_id = db.Column(db.Integer, db.ForeignKey('videocard.id'))
    psu_id = db.Column(db.Integer, db.ForeignKey('powersupply.id'))
    storage_id = db.Column(db.Integer, db.ForeignKey('storage.id'))
    case_id = db.Column(db.Integer, db.ForeignKey('case.id'))
    cooler_id = db.Column(db.Integer, db.ForeignKey('cooler.id'), nullable=True)
    total_price = db.Column(db.Integer)
    avg_reliability = db.Column(db.Float)
    total_power = db.Column(db.Integer)
    profit_score = db.Column(db.Float)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    user = db.relationship('User', backref='builds')
    cpu = db.relationship('CPU')
    motherboard = db.relationship('Motherboard')
    ram = db.relationship('RAM')
    gpu = db.relationship('VideoCard')
    psu = db.relationship('PowerSupply')
    storage = db.relationship('Storage')
    case = db.relationship('Case')
    cooler = db.relationship('Cooler')

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

# ==================== ДЕКОРАТОР АДМИНА ====================

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not current_user.is_authenticated or not current_user.is_admin:
            flash('⛔ Доступ запрещён. Требуются права администратора.')
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function

# ==================== МАРШРУТЫ ====================

@app.route('/')
def index():
    cpus = [{'id': c.id, 'name': c.name, 'socket': c.socket, 'price': c.price} for c in CPU.query.all()]
    motherboards = [{'id': m.id, 'name': m.name, 'socket': m.socket, 'ram_type': m.ram_type, 'form_factor': m.form_factor, 'price': m.price} for m in Motherboard.query.all()]
    rams = [{'id': r.id, 'name': r.name, 'ram_type': r.ram_type, 'capacity': r.capacity, 'price': r.price} for r in RAM.query.all()]
    gpus = [{'id': g.id, 'name': g.name, 'chipset': g.chipset, 'power_consumption': g.power_consumption, 'length': g.length, 'price': g.price} for g in VideoCard.query.all()]
    psus = [{'id': p.id, 'name': p.name, 'wattage': p.wattage, 'rating': p.rating, 'price': p.price} for p in PowerSupply.query.all()]
    storages = [{'id': s.id, 'name': s.name, 'storage_type': s.storage_type, 'interface': s.interface, 'capacity': s.capacity, 'price': s.price} for s in Storage.query.all()]
    cases = [{'id': c.id, 'name': c.name, 'form_factor': c.form_factor, 'max_gpu_length': c.max_gpu_length, 'max_cooler_height': c.max_cooler_height, 'price': c.price} for c in Case.query.all()]
    coolers = [{'id': co.id, 'name': co.name, 'socket': co.socket, 'cooler_type': co.cooler_type, 'tdp': co.tdp, 'height': co.height, 'price': co.price} for co in Cooler.query.all()]
    
    return render_template('index.html', 
                         cpus=cpus, motherboards=motherboards, rams=rams,
                         gpus=gpus, psus=psus, storages=storages, cases=cases,
                         coolers=coolers)

@app.route('/catalog')
def catalog():
    cpus = CPU.query.all()
    motherboards = Motherboard.query.all()
    rams = RAM.query.all()
    gpus = VideoCard.query.all()
    psus = PowerSupply.query.all()
    storages = Storage.query.all()
    cases = Case.query.all()
    coolers = Cooler.query.all()
    return render_template('catalog.html',
                         cpus=cpus, motherboards=motherboards, rams=rams,
                         gpus=gpus, psus=psus, storages=storages, cases=cases,
                         coolers=coolers)

@app.route('/profile')
@login_required
def profile():
    user_builds = SavedBuild.query.filter_by(user_id=current_user.id).order_by(SavedBuild.created_at.desc()).all()
    return render_template('profile.html', builds=user_builds, user=current_user)

@app.route('/save_build', methods=['POST'])
@login_required
def save_build():
    build_name = request.form.get('build_name')
    cpu_id = request.form.get('cpu_id')
    motherboard_id = request.form.get('motherboard_id')
    ram_id = request.form.get('ram_id')
    gpu_id = request.form.get('gpu_id')
    psu_id = request.form.get('psu_id')
    storage_id = request.form.get('storage_id')
    case_id = request.form.get('case_id')
    cooler_id = request.form.get('cooler_id')
    
    cpu = CPU.query.get(cpu_id)
    motherboard = Motherboard.query.get(motherboard_id)
    ram = RAM.query.get(ram_id)
    gpu = VideoCard.query.get(gpu_id)
    psu = PowerSupply.query.get(psu_id)
    storage = Storage.query.get(storage_id)
    case = Case.query.get(case_id)
    cooler = Cooler.query.get(cooler_id) if cooler_id else None
    
    total_price = sum(filter(None, [
        cpu.price if cpu else 0,
        motherboard.price if motherboard else 0,
        ram.price if ram else 0,
        gpu.price if gpu else 0,
        psu.price if psu else 0,
        storage.price if storage else 0,
        case.price if case else 0,
        cooler.price if cooler else 0
    ]))
    
    avg_reliability = sum(filter(None, [
        cpu.reliability if cpu else 0,
        motherboard.reliability if motherboard else 0,
        ram.reliability if ram else 0,
        gpu.reliability if gpu else 0,
        psu.reliability if psu else 0,
        storage.reliability if storage else 0,
        case.reliability if case else 0,
        cooler.reliability if cooler else 0
    ])) / 8
    
    total_power = (cpu.tdp if cpu else 0) + (gpu.power_consumption if gpu else 0)
    profit_score = total_price / (total_power + 1) if total_power > 0 else total_price
    
    build = SavedBuild(
        user_id=current_user.id,
        name=build_name,
        cpu_id=cpu_id,
        motherboard_id=motherboard_id,
        ram_id=ram_id,
        gpu_id=gpu_id,
        psu_id=psu_id,
        storage_id=storage_id,
        case_id=case_id,
        cooler_id=cooler_id,
        total_price=total_price,
        avg_reliability=avg_reliability,
        total_power=total_power,
        profit_score=profit_score
    )
    
    db.session.add(build)
    db.session.commit()
    flash('✅ Сборка сохранена!')
    return redirect(url_for('profile'))

@app.route('/delete_build/<int:build_id>', methods=['POST'])
@login_required
def delete_build(build_id):
    build = SavedBuild.query.get_or_404(build_id)
    if build.user_id != current_user.id:
        return jsonify({'success': False, 'error': 'Нет прав'})
    db.session.delete(build)
    db.session.commit()
    return jsonify({'success': True})

@app.route('/edit_build/<int:build_id>', methods=['GET', 'POST'])
@login_required
def edit_build(build_id):
    build = SavedBuild.query.get_or_404(build_id)
    
    if build.user_id != current_user.id:
        flash('❌ Нет прав для редактирования этой сборки')
        return redirect(url_for('profile'))
    
    cpus = CPU.query.all()
    motherboards = Motherboard.query.all()
    rams = RAM.query.all()
    gpus = VideoCard.query.all()
    psus = PowerSupply.query.all()
    storages = Storage.query.all()
    cases = Case.query.all()
    coolers = Cooler.query.all()
    
    if request.method == 'POST':
        build.name = request.form.get('build_name')
        build.cpu_id = request.form.get('cpu_id')
        build.motherboard_id = request.form.get('motherboard_id')
        build.ram_id = request.form.get('ram_id')
        build.gpu_id = request.form.get('gpu_id')
        build.psu_id = request.form.get('psu_id')
        build.storage_id = request.form.get('storage_id')
        build.case_id = request.form.get('case_id')
        build.cooler_id = request.form.get('cooler_id') if request.form.get('cooler_id') else None
        
        cpu = CPU.query.get(build.cpu_id)
        motherboard = Motherboard.query.get(build.motherboard_id)
        ram = RAM.query.get(build.ram_id)
        gpu = VideoCard.query.get(build.gpu_id)
        psu = PowerSupply.query.get(build.psu_id)
        storage = Storage.query.get(build.storage_id)
        case = Case.query.get(build.case_id)
        cooler = Cooler.query.get(build.cooler_id) if build.cooler_id else None
        
        total_price = sum(filter(None, [
            cpu.price if cpu else 0,
            motherboard.price if motherboard else 0,
            ram.price if ram else 0,
            gpu.price if gpu else 0,
            psu.price if psu else 0,
            storage.price if storage else 0,
            case.price if case else 0,
            cooler.price if cooler else 0
        ]))
        
        build.total_price = total_price
        
        reliabilities = []
        if cpu: reliabilities.append(cpu.reliability)
        if motherboard: reliabilities.append(motherboard.reliability)
        if ram: reliabilities.append(ram.reliability)
        if gpu: reliabilities.append(gpu.reliability)
        if psu: reliabilities.append(psu.reliability)
        if storage: reliabilities.append(storage.reliability)
        if case: reliabilities.append(case.reliability)
        if cooler: reliabilities.append(cooler.reliability)
        
        build.avg_reliability = sum(reliabilities) / len(reliabilities) if reliabilities else 0
        build.total_power = (cpu.tdp if cpu else 0) + (gpu.power_consumption if gpu else 0)
        build.profit_score = total_price / (build.total_power + 1) if build.total_power > 0 else total_price
        
        db.session.commit()
        flash('✅ Сборка успешно обновлена!')
        return redirect(url_for('profile'))
    
    return render_template('edit_build.html', 
                         build=build,
                         cpus=cpus,
                         motherboards=motherboards,
                         rams=rams,
                         gpus=gpus,
                         psus=psus,
                         storages=storages,
                         cases=cases,
                         coolers=coolers)

# ==================== СРАВНЕНИЕ СБОРОК ====================

@app.route('/compare_builds', methods=['GET', 'POST'])
@login_required
def compare_builds():
    if request.method == 'POST':
        build_ids = request.form.getlist('build_ids')
        if len(build_ids) != 2:
            flash('❌ Для сравнения нужно выбрать ровно 2 сборки')
            return redirect(url_for('profile'))
        
        build1 = SavedBuild.query.get_or_404(build_ids[0])
        build2 = SavedBuild.query.get_or_404(build_ids[1])
        
        if build1.user_id != current_user.id or build2.user_id != current_user.id:
            flash('❌ Нет прав для сравнения этих сборок')
            return redirect(url_for('profile'))
        
        return render_template('compare_builds.html', build1=build1, build2=build2)
    
    builds = SavedBuild.query.filter_by(user_id=current_user.id).order_by(SavedBuild.created_at.desc()).all()
    return render_template('select_builds_to_compare.html', builds=builds)

# ==================== ЭКСПОРТ В EXCEL ====================

@app.route('/export_excel/<int:build_id>')
@login_required
def export_excel(build_id):
    build = SavedBuild.query.get_or_404(build_id)
    if build.user_id != current_user.id:
        flash('Нет прав')
        return redirect(url_for('profile'))
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Сборка ПК"
    
    title_fill = PatternFill(start_color="1a2a6c", end_color="1a2a6c", fill_type="solid")
    header_fill = PatternFill(start_color="b21f1f", end_color="b21f1f", fill_type="solid")
    total_fill = PatternFill(start_color="fdbb4d", end_color="fdbb4d", fill_type="solid")
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    ws.merge_cells('A1:E1')
    ws['A1'] = "ОТЧЁТ О СОБРАННОМ КОМПЬЮТЕРЕ"
    ws['A1'].font = Font(color="FFFFFF", bold=True, size=16)
    ws['A1'].fill = title_fill
    ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    ws.merge_cells('A2:E2')
    ws['A2'] = f"Название сборки: {build.name}"
    ws['A2'].font = Font(size=12, bold=True)
    ws['A2'].alignment = Alignment(horizontal="center")
    
    ws.row_dimensions[3].height = 10
    
    headers = ['№', 'Компонент', 'Производитель / Модель', 'Основные характеристики', 'Цена, руб']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = Font(color="FFFFFF", bold=True, size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    
    row = 5
    num = 1
    
    if build.cpu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Процессор").border = border
        ws.cell(row=row, column=3, value=build.cpu.name).border = border
        ws.cell(row=row, column=4, value=f"Сокет: {build.cpu.socket or '—'} | TDP: {build.cpu.tdp or '—'} Вт").border = border
        ws.cell(row=row, column=5, value=build.cpu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.motherboard:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Материнская плата").border = border
        ws.cell(row=row, column=3, value=build.motherboard.name).border = border
        ws.cell(row=row, column=4, value=f"Сокет: {build.motherboard.socket or '—'} | Форм-фактор: {build.motherboard.form_factor or '—'} | ОЗУ: {build.motherboard.ram_type or '—'}").border = border
        ws.cell(row=row, column=5, value=build.motherboard.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.ram:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Оперативная память").border = border
        ws.cell(row=row, column=3, value=build.ram.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {build.ram.ram_type or '—'} | Объём: {build.ram.capacity or '—'} ГБ").border = border
        ws.cell(row=row, column=5, value=build.ram.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.gpu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Видеокарта").border = border
        ws.cell(row=row, column=3, value=build.gpu.name).border = border
        ws.cell(row=row, column=4, value=f"Чипсет: {build.gpu.chipset or '—'} | Потребление: {build.gpu.power_consumption or '—'} Вт | Длина: {build.gpu.length or '—'} мм").border = border
        ws.cell(row=row, column=5, value=build.gpu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.psu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Блок питания").border = border
        ws.cell(row=row, column=3, value=build.psu.name).border = border
        ws.cell(row=row, column=4, value=f"Мощность: {build.psu.wattage or '—'} Вт | Сертификат: {build.psu.rating or '—'}").border = border
        ws.cell(row=row, column=5, value=build.psu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.storage:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Накопитель").border = border
        ws.cell(row=row, column=3, value=build.storage.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {build.storage.storage_type or '—'} | Интерфейс: {build.storage.interface or '—'} | Объём: {build.storage.capacity or '—'} ГБ").border = border
        ws.cell(row=row, column=5, value=build.storage.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.case:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Корпус").border = border
        ws.cell(row=row, column=3, value=build.case.name).border = border
        ws.cell(row=row, column=4, value=f"Форм-фактор: {build.case.form_factor or '—'} | Макс. GPU: {build.case.max_gpu_length or '—'} мм | Макс. кулер: {build.case.max_cooler_height or '—'} мм").border = border
        ws.cell(row=row, column=5, value=build.case.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if build.cooler:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Система охлаждения").border = border
        ws.cell(row=row, column=3, value=build.cooler.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {build.cooler.cooler_type or '—'} | TDP: {build.cooler.tdp or '—'} Вт | Вентиляторов: {build.cooler.fan_count or '—'} шт").border = border
        ws.cell(row=row, column=5, value=build.cooler.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    cell = ws.cell(row=row, column=1, value="ИТОГО:")
    cell.font = Font(bold=True, size=12, color="1a2a6c")
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = border
    
    cell = ws.cell(row=row, column=5, value=build.total_price)
    cell.font = Font(bold=True, size=12, color="1a2a6c")
    cell.fill = total_fill
    cell.number_format = '#,##0'
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border
    
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 45
    ws.column_dimensions['D'].width = 50
    ws.column_dimensions['E'].width = 15
    
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    temp_filename = temp_file.name
    temp_file.close()
    
    wb.save(temp_filename)
    
    response = send_file(
        temp_filename,
        as_attachment=True,
        download_name=f"build_{build.id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    
    @response.call_on_close
    def cleanup():
        try:
            os.unlink(temp_filename)
        except:
            pass
    
    return response

@app.route('/export_current_excel', methods=['POST'])
@login_required
def export_current_excel():
    import tempfile
    data = request.json
    
    cpu = CPU.query.get(data.get('cpu_id')) if data.get('cpu_id') else None
    motherboard = Motherboard.query.get(data.get('motherboard_id')) if data.get('motherboard_id') else None
    ram = RAM.query.get(data.get('ram_id')) if data.get('ram_id') else None
    gpu = VideoCard.query.get(data.get('gpu_id')) if data.get('gpu_id') else None
    psu = PowerSupply.query.get(data.get('psu_id')) if data.get('psu_id') else None
    storage = Storage.query.get(data.get('storage_id')) if data.get('storage_id') else None
    case = Case.query.get(data.get('case_id')) if data.get('case_id') else None
    cooler = Cooler.query.get(data.get('cooler_id')) if data.get('cooler_id') else None
    
    total_price = sum(filter(None, [
        cpu.price if cpu else 0,
        motherboard.price if motherboard else 0,
        ram.price if ram else 0,
        gpu.price if gpu else 0,
        psu.price if psu else 0,
        storage.price if storage else 0,
        case.price if case else 0,
        cooler.price if cooler else 0
    ]))
    
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    import tempfile
    import os
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Текущая сборка"
    
    title_fill = PatternFill(start_color="1a2a6c", end_color="1a2a6c", fill_type="solid")
    header_fill = PatternFill(start_color="b21f1f", end_color="b21f1f", fill_type="solid")
    total_fill = PatternFill(start_color="fdbb4d", end_color="fdbb4d", fill_type="solid")
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    ws.merge_cells('A1:E1')
    ws['A1'] = "ОТЧЁТ О СОБРАННОМ КОМПЬЮТЕРЕ"
    ws['A1'].font = Font(color="FFFFFF", bold=True, size=16)
    ws['A1'].fill = title_fill
    ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    ws.merge_cells('A2:E2')
    ws['A2'] = "Название сборки: Текущая сборка (не сохранена)"
    ws['A2'].font = Font(size=12, bold=True)
    ws['A2'].alignment = Alignment(horizontal="center")
    
    ws.merge_cells('A3:E3')
    ws['A3'] = f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    ws['A3'].font = Font(size=10, color="666666")
    ws['A3'].alignment = Alignment(horizontal="center")
    
    ws.row_dimensions[4].height = 10
    
    headers = ['№', 'Компонент', 'Производитель / Модель', 'Основные характеристики', 'Цена, руб']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col, value=header)
        cell.font = Font(color="FFFFFF", bold=True, size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    
    row = 6
    num = 1
    
    if cpu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Процессор").border = border
        ws.cell(row=row, column=3, value=cpu.name).border = border
        ws.cell(row=row, column=4, value=f"Сокет: {cpu.socket or '—'} | TDP: {cpu.tdp or '—'} Вт").border = border
        ws.cell(row=row, column=5, value=cpu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if motherboard:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Материнская плата").border = border
        ws.cell(row=row, column=3, value=motherboard.name).border = border
        ws.cell(row=row, column=4, value=f"Сокет: {motherboard.socket or '—'} | Форм-фактор: {motherboard.form_factor or '—'} | ОЗУ: {motherboard.ram_type or '—'}").border = border
        ws.cell(row=row, column=5, value=motherboard.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if ram:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Оперативная память").border = border
        ws.cell(row=row, column=3, value=ram.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {ram.ram_type or '—'} | Объём: {ram.capacity or '—'} ГБ").border = border
        ws.cell(row=row, column=5, value=ram.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if gpu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Видеокарта").border = border
        ws.cell(row=row, column=3, value=gpu.name).border = border
        ws.cell(row=row, column=4, value=f"Чипсет: {gpu.chipset or '—'} | Потребление: {gpu.power_consumption or '—'} Вт | Длина: {gpu.length or '—'} мм").border = border
        ws.cell(row=row, column=5, value=gpu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if psu:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Блок питания").border = border
        ws.cell(row=row, column=3, value=psu.name).border = border
        ws.cell(row=row, column=4, value=f"Мощность: {psu.wattage or '—'} Вт | Сертификат: {psu.rating or '—'}").border = border
        ws.cell(row=row, column=5, value=psu.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if storage:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Накопитель").border = border
        ws.cell(row=row, column=3, value=storage.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {storage.storage_type or '—'} | Интерфейс: {storage.interface or '—'} | Объём: {storage.capacity or '—'} ГБ").border = border
        ws.cell(row=row, column=5, value=storage.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if case:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Корпус").border = border
        ws.cell(row=row, column=3, value=case.name).border = border
        ws.cell(row=row, column=4, value=f"Форм-фактор: {case.form_factor or '—'} | Макс. GPU: {case.max_gpu_length or '—'} мм | Макс. кулер: {case.max_cooler_height or '—'} мм").border = border
        ws.cell(row=row, column=5, value=case.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    if cooler:
        ws.cell(row=row, column=1, value=num).border = border
        ws.cell(row=row, column=2, value="Система охлаждения").border = border
        ws.cell(row=row, column=3, value=cooler.name).border = border
        ws.cell(row=row, column=4, value=f"Тип: {cooler.cooler_type or '—'} | TDP: {cooler.tdp or '—'} Вт | Вентиляторов: {cooler.fan_count or '—'} шт").border = border
        ws.cell(row=row, column=5, value=cooler.price).border = border
        ws.cell(row=row, column=5).number_format = '#,##0'
        ws.cell(row=row, column=5).alignment = Alignment(horizontal="center")
        row += 1
        num += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    cell = ws.cell(row=row, column=1, value="ИТОГО:")
    cell.font = Font(bold=True, size=12, color="1a2a6c")
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = border
    
    cell = ws.cell(row=row, column=5, value=total_price)
    cell.font = Font(bold=True, size=12, color="1a2a6c")
    cell.fill = total_fill
    cell.number_format = '#,##0'
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border
    
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 45
    ws.column_dimensions['D'].width = 50
    ws.column_dimensions['E'].width = 15
    
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    temp_filename = temp_file.name
    temp_file.close()
    
    wb.save(temp_filename)
    
    response = send_file(
        temp_filename,
        as_attachment=True,
        download_name=f"current_build_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    
    @response.call_on_close
    def cleanup():
        try:
            os.unlink(temp_filename)
        except:
            pass
    
    return response

# ==================== ПРОВЕРКА СОВМЕСТИМОСТИ ====================

@app.route('/check_compatibility_ajax', methods=['POST'])
def check_compatibility_ajax():
    data = request.json
    
    issues = []
    
    cpu = CPU.query.get(data.get('cpu_id')) if data.get('cpu_id') else None
    motherboard = Motherboard.query.get(data.get('motherboard_id')) if data.get('motherboard_id') else None
    ram = RAM.query.get(data.get('ram_id')) if data.get('ram_id') else None
    gpu = VideoCard.query.get(data.get('gpu_id')) if data.get('gpu_id') else None
    psu = PowerSupply.query.get(data.get('psu_id')) if data.get('psu_id') else None
    case = Case.query.get(data.get('case_id')) if data.get('case_id') else None
    cooler = Cooler.query.get(data.get('cooler_id')) if data.get('cooler_id') else None
    
    if cpu and motherboard:
        if cpu.socket != motherboard.socket:
            issues.append(f"❌ Процессор {cpu.name} (сокет {cpu.socket}) не совместим с материнской платой {motherboard.name} (сокет {motherboard.socket})")
    
    if ram and motherboard:
        if ram.ram_type != motherboard.ram_type:
            issues.append(f"❌ ОЗУ {ram.name} (тип {ram.ram_type}) не совместимо с материнской платой {motherboard.name} (тип {motherboard.ram_type})")
    
    if psu and cpu and gpu:
        total_power = (cpu.tdp or 0) + (gpu.power_consumption or 0) + 50
        if psu.wattage and psu.wattage < total_power:
            issues.append(f"⚠️ Блок питания {psu.name} ({psu.wattage} Вт) может не справиться с нагрузкой (требуется ~{total_power} Вт)")
    
    if gpu and psu and gpu.min_psu_wattage and psu.wattage and psu.wattage < gpu.min_psu_wattage:
        issues.append(f"⚠️ Для видеокарты {gpu.name} рекомендуется БП от {gpu.min_psu_wattage} Вт")
    
    if case and gpu and case.max_gpu_length and gpu.length and gpu.length > case.max_gpu_length:
        issues.append(f"❌ Видеокарта {gpu.name} (длина {gpu.length} мм) не помещается в корпус {case.name} (макс. {case.max_gpu_length} мм)")
    
    if cooler and cpu:
        if cooler.socket and cooler.socket not in ['Universal', 'Универсальный', cpu.socket]:
            issues.append(f"❌ Кулер {cooler.name} не поддерживает сокет {cpu.socket}")
        if cooler.tdp and cpu.tdp and cooler.tdp < cpu.tdp:
            issues.append(f"⚠️ Кулер {cooler.name} (TDP {cooler.tdp} Вт) может не справиться с процессором {cpu.name} (TDP {cpu.tdp} Вт)")
    
    if cooler and case and cooler.height and case.max_cooler_height and cooler.height > case.max_cooler_height:
        issues.append(f"❌ Кулер высотой {cooler.height} мм не помещается в корпус {case.name} (макс. {case.max_cooler_height} мм)")
    
    return jsonify({'issues': issues})

# ==================== API ДЛЯ ФИЛЬТРАЦИИ ====================

@app.route('/api/filter_options', methods=['POST'])
def filter_options():
    data = request.json
    
    selected_cpu_id = data.get('cpu_id')
    selected_motherboard_id = data.get('motherboard_id')
    selected_gpu_id = data.get('gpu_id')
    selected_psu_id = data.get('psu_id')
    selected_case_id = data.get('case_id')
    
    cpu = CPU.query.get(selected_cpu_id) if selected_cpu_id else None
    motherboard = Motherboard.query.get(selected_motherboard_id) if selected_motherboard_id else None
    gpu = VideoCard.query.get(selected_gpu_id) if selected_gpu_id else None
    psu = PowerSupply.query.get(selected_psu_id) if selected_psu_id else None
    case = Case.query.get(selected_case_id) if selected_case_id else None
    
    all_cpus = [c.id for c in CPU.query.all()]
    all_motherboards = [m.id for m in Motherboard.query.all()]
    all_rams = [r.id for r in RAM.query.all()]
    all_gpus = [g.id for g in VideoCard.query.all()]
    all_psus = [p.id for p in PowerSupply.query.all()]
    all_cases = [c.id for c in Case.query.all()]
    all_coolers = [co.id for co in Cooler.query.all()]
    
    compatible_motherboards = all_motherboards
    if cpu:
        filtered = [m.id for m in Motherboard.query.filter_by(socket=cpu.socket).all()]
        if filtered:
            compatible_motherboards = filtered
    
    compatible_rams = all_rams
    if motherboard and motherboard.ram_type:
        filtered = [r.id for r in RAM.query.filter_by(ram_type=motherboard.ram_type).all()]
        if filtered:
            compatible_rams = filtered
    
    compatible_cpus = all_cpus
    if motherboard and motherboard.socket:
        filtered = [c.id for c in CPU.query.filter_by(socket=motherboard.socket).all()]
        if filtered:
            compatible_cpus = filtered
    
    compatible_psus = all_psus
    required_power = 0
    if cpu:
        required_power += (cpu.tdp or 0)
    if gpu:
        required_power += (gpu.power_consumption or 0)
    if required_power > 0:
        required_power += 50
        filtered = [p.id for p in PowerSupply.query.filter(PowerSupply.wattage >= required_power).all()]
        if filtered:
            compatible_psus = filtered
    
    compatible_gpus = all_gpus
    if psu and psu.wattage:
        filtered = [g.id for g in VideoCard.query.filter(VideoCard.power_consumption <= (psu.wattage - 150)).all()]
        if filtered:
            compatible_gpus = filtered
    
    compatible_cases = all_cases
    if gpu and gpu.length:
        filtered = [c.id for c in Case.query.filter(Case.max_gpu_length >= gpu.length).all()]
        if filtered:
            compatible_cases = filtered
    
    compatible_coolers = all_coolers
    if cpu:
        filtered = [co.id for co in Cooler.query.filter(
            (Cooler.socket == cpu.socket) | (Cooler.socket == 'Universal')
        ).all()]
        if filtered:
            compatible_coolers = filtered
        if cpu.tdp:
            filtered2 = [co.id for co in Cooler.query.filter(
                Cooler.id.in_(compatible_coolers),
                (Cooler.tdp >= cpu.tdp) | (Cooler.tdp == None)
            ).all()]
            if filtered2:
                compatible_coolers = filtered2
    
    if case and case.max_cooler_height and compatible_coolers:
        filtered = [co.id for co in Cooler.query.filter(
            Cooler.id.in_(compatible_coolers),
            (Cooler.height <= case.max_cooler_height) | (Cooler.height == None)
        ).all()]
        if filtered:
            compatible_coolers = filtered
    
    return jsonify({
        'cpus': compatible_cpus,
        'motherboards': compatible_motherboards,
        'rams': compatible_rams,
        'gpus': compatible_gpus,
        'psus': compatible_psus,
        'cases': compatible_cases,
        'coolers': compatible_coolers
    })

# ==================== СТРАНИЦЫ ТОВАРОВ ====================

@app.route('/product/cpu/<int:id>')
def product_cpu(id):
    item = CPU.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='cpu', now=datetime.now())

@app.route('/product/motherboard/<int:id>')
def product_motherboard(id):
    item = Motherboard.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='motherboard', now=datetime.now())

@app.route('/product/ram/<int:id>')
def product_ram(id):
    item = RAM.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='ram', now=datetime.now())

@app.route('/product/gpu/<int:id>')
def product_gpu(id):
    item = VideoCard.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='gpu', now=datetime.now())

@app.route('/product/psu/<int:id>')
def product_psu(id):
    item = PowerSupply.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='psu', now=datetime.now())

@app.route('/product/storage/<int:id>')
def product_storage(id):
    item = Storage.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='storage', now=datetime.now())

@app.route('/product/case/<int:id>')
def product_case(id):
    item = Case.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='case', now=datetime.now())

@app.route('/product/cooler/<int:id>')
def product_cooler(id):
    item = Cooler.query.get_or_404(id)
    return render_template('product_detail.html', item=item, category='cooler', now=datetime.now())

# ==================== КОНФИГУРАТОР ИЗ КАТАЛОГА ====================

@app.route('/add_to_configurator', methods=['POST'])
def add_to_configurator():
    data = request.json
    category = data.get('category')
    item_id = data.get('item_id')
    
    if 'configurator_items' not in session:
        session['configurator_items'] = {}
    
    session['configurator_items'][category] = item_id
    session.modified = True
    
    return jsonify({'success': True, 'message': 'Товар добавлен в конфигуратор'})

@app.route('/get_configurator_items', methods=['GET'])
def get_configurator_items():
    items = session.get('configurator_items', {})
    return jsonify({'items': items})

@app.route('/clear_configurator', methods=['POST'])
def clear_configurator():
    session['configurator_items'] = {}
    session.modified = True
    return jsonify({'success': True})

# ==================== АДМИН-ПАНЕЛЬ ====================

@app.route('/admin')
@login_required
@admin_required
def admin_panel():
    return render_template('admin_panel.html',
                         cpu_count=CPU.query.count(),
                         mb_count=Motherboard.query.count(),
                         ram_count=RAM.query.count(),
                         gpu_count=VideoCard.query.count(),
                         psu_count=PowerSupply.query.count(),
                         storage_count=Storage.query.count(),
                         case_count=Case.query.count(),
                         cooler_count=Cooler.query.count())

@app.route('/admin/list/<category>')
@login_required
@admin_required
def admin_list_components(category):
    model_map = {
        'cpu': CPU, 'motherboard': Motherboard, 'ram': RAM,
        'gpu': VideoCard, 'psu': PowerSupply, 'storage': Storage,
        'case': Case, 'cooler': Cooler
    }
    
    if category not in model_map:
        flash('Неверная категория')
        return redirect(url_for('admin_panel'))
    
    items = model_map[category].query.all()
    return render_template('admin_list.html', items=items, category=category)

@app.route('/admin/edit/<category>/<int:id>', methods=['GET', 'POST'])
@login_required
@admin_required
def admin_edit_component(category, id):
    model_map = {
        'cpu': CPU, 'motherboard': Motherboard, 'ram': RAM,
        'gpu': VideoCard, 'psu': PowerSupply, 'storage': Storage,
        'case': Case, 'cooler': Cooler
    }
    
    if category not in model_map:
        flash('Неверная категория')
        return redirect(url_for('admin_panel'))
    
    item = model_map[category].query.get_or_404(id)
    
    if request.method == 'POST':
        item.name = request.form.get('name')
        item.price = int(request.form.get('price'))
        item.reliability = float(request.form.get('reliability', 4.0))
        
        if category == 'cpu':
            item.socket = request.form.get('socket')
            item.tdp = int(request.form.get('tdp', 0)) if request.form.get('tdp') else None
        elif category == 'motherboard':
            item.socket = request.form.get('socket')
            item.form_factor = request.form.get('form_factor')
            item.ram_type = request.form.get('ram_type')
        elif category == 'ram':
            item.ram_type = request.form.get('ram_type')
            item.capacity = int(request.form.get('capacity', 0)) if request.form.get('capacity') else None
        elif category == 'gpu':
            item.chipset = request.form.get('chipset')
            item.power_consumption = int(request.form.get('power_consumption', 0)) if request.form.get('power_consumption') else None
            item.min_psu_wattage = int(request.form.get('min_psu_wattage', 0)) if request.form.get('min_psu_wattage') else None
            item.length = int(request.form.get('length', 0)) if request.form.get('length') else None
        elif category == 'psu':
            item.wattage = int(request.form.get('wattage', 0)) if request.form.get('wattage') else None
            item.rating = request.form.get('rating')
        elif category == 'storage':
            item.storage_type = request.form.get('storage_type')
            item.interface = request.form.get('interface')
            item.capacity = int(request.form.get('capacity', 0)) if request.form.get('capacity') else None
        elif category == 'case':
            item.form_factor = request.form.get('form_factor')
            item.max_gpu_length = int(request.form.get('max_gpu_length', 0)) if request.form.get('max_gpu_length') else None
            item.max_cooler_height = int(request.form.get('max_cooler_height', 0)) if request.form.get('max_cooler_height') else None
            item.fans_included = int(request.form.get('fans_included', 0)) if request.form.get('fans_included') else None
        elif category == 'cooler':
            item.cooler_type = request.form.get('cooler_type')
            item.socket = request.form.get('socket')
            item.tdp = int(request.form.get('tdp', 0)) if request.form.get('tdp') else None
            item.height = int(request.form.get('height', 0)) if request.form.get('height') else None
            item.fan_count = int(request.form.get('fan_count', 0)) if request.form.get('fan_count') else None
        
        db.session.commit()
        flash(f'✅ {category.upper()} успешно обновлён!')
        return redirect(url_for('admin_panel'))
    
    return render_template('admin_edit.html', item=item, category=category)

@app.route('/admin/delete/<category>/<int:id>')
@login_required
@admin_required
def admin_delete_component(category, id):
    model_map = {
        'cpu': CPU, 'motherboard': Motherboard, 'ram': RAM,
        'gpu': VideoCard, 'psu': PowerSupply, 'storage': Storage,
        'case': Case, 'cooler': Cooler
    }
    
    if category not in model_map:
        flash('Неверная категория')
        return redirect(url_for('admin_panel'))
    
    item = model_map[category].query.get_or_404(id)
    db.session.delete(item)
    db.session.commit()
    flash(f'❌ {category.upper()} "{item.name}" удалён!')
    return redirect(url_for('admin_panel'))

@app.route('/admin/add/<category>', methods=['GET', 'POST'])
@login_required
@admin_required
def admin_add_component(category):
    model_map = {
        'cpu': CPU, 'motherboard': Motherboard, 'ram': RAM,
        'gpu': VideoCard, 'psu': PowerSupply, 'storage': Storage,
        'case': Case, 'cooler': Cooler
    }
    
    if category not in model_map:
        flash('Неверная категория')
        return redirect(url_for('admin_panel'))
    
    if request.method == 'POST':
        name = request.form.get('name')
        price = int(request.form.get('price'))
        
        new_item = model_map[category](name=name, price=price, reliability=4.0)
        
        if category == 'cpu':
            new_item.socket = request.form.get('socket')
            new_item.tdp = int(request.form.get('tdp', 0)) if request.form.get('tdp') else None
        elif category == 'motherboard':
            new_item.socket = request.form.get('socket')
            new_item.form_factor = request.form.get('form_factor')
            new_item.ram_type = request.form.get('ram_type')
        elif category == 'ram':
            new_item.ram_type = request.form.get('ram_type')
            new_item.capacity = int(request.form.get('capacity', 0)) if request.form.get('capacity') else None
        elif category == 'gpu':
            new_item.chipset = request.form.get('chipset')
            new_item.power_consumption = int(request.form.get('power_consumption', 0)) if request.form.get('power_consumption') else None
            new_item.min_psu_wattage = int(request.form.get('min_psu_wattage', 0)) if request.form.get('min_psu_wattage') else None
            new_item.length = int(request.form.get('length', 0)) if request.form.get('length') else None
        elif category == 'psu':
            new_item.wattage = int(request.form.get('wattage', 0)) if request.form.get('wattage') else None
            new_item.rating = request.form.get('rating')
        elif category == 'storage':
            new_item.storage_type = request.form.get('storage_type')
            new_item.interface = request.form.get('interface')
            new_item.capacity = int(request.form.get('capacity', 0)) if request.form.get('capacity') else None
        elif category == 'case':
            new_item.form_factor = request.form.get('form_factor')
            new_item.max_gpu_length = int(request.form.get('max_gpu_length', 0)) if request.form.get('max_gpu_length') else None
            new_item.max_cooler_height = int(request.form.get('max_cooler_height', 0)) if request.form.get('max_cooler_height') else None
            new_item.fans_included = int(request.form.get('fans_included', 0)) if request.form.get('fans_included') else None
        elif category == 'cooler':
            new_item.cooler_type = request.form.get('cooler_type')
            new_item.socket = request.form.get('socket')
            new_item.tdp = int(request.form.get('tdp', 0)) if request.form.get('tdp') else None
            new_item.height = int(request.form.get('height', 0)) if request.form.get('height') else None
            new_item.fan_count = int(request.form.get('fan_count', 0)) if request.form.get('fan_count') else None
        
        db.session.add(new_item)
        db.session.commit()
        flash(f'✅ {category.upper()} "{name}" добавлен!')
        return redirect(url_for('admin_panel'))
    
    return render_template('admin_add.html', category=category)

# ==================== УПРАВЛЕНИЕ ПОЛЬЗОВАТЕЛЯМИ ====================

@app.route('/admin/users')
@login_required
@admin_required
def admin_users():
    if current_user.username != 'admin':
        flash('⛔ Доступ запрещён. Только главный администратор!')
        return redirect(url_for('admin_panel'))
    
    users = User.query.all()
    return render_template('admin_users.html', users=users)

@app.route('/admin/delete_user/<int:user_id>')
@login_required
@admin_required
def admin_delete_user(user_id):
    if current_user.username != 'admin':
        flash('⛔ Доступ запрещён!')
        return redirect(url_for('admin_panel'))
    
    user = User.query.get_or_404(user_id)
    
    if user.id == current_user.id:
        flash('❌ Нельзя удалить самого себя!')
        return redirect(url_for('admin_users'))
    
    if user.username == 'admin':
        flash('❌ Нельзя удалить главного администратора!')
        return redirect(url_for('admin_users'))
    
    username = user.username
    db.session.delete(user)
    db.session.commit()
    flash(f'✅ Пользователь "{username}" удалён!')
    return redirect(url_for('admin_users'))

@app.route('/admin/toggle_admin/<int:user_id>')
@login_required
@admin_required
def admin_toggle_admin(user_id):
    if current_user.username != 'admin':
        flash('⛔ Доступ запрещён!')
        return redirect(url_for('admin_panel'))
    
    user = User.query.get_or_404(user_id)
    
    if user.username == 'admin':
        flash('❌ Нельзя изменить права главного администратора!')
        return redirect(url_for('admin_users'))
    
    if user.id == current_user.id:
        flash('❌ Нельзя изменить свои права!')
        return redirect(url_for('admin_users'))
    
    user.is_admin = not user.is_admin
    db.session.commit()
    
    status = "администратором" if user.is_admin else "обычным пользователем"
    flash(f'✅ {user.username} теперь {status}!')
    return redirect(url_for('admin_users'))

@app.route('/make_me_admin')
@login_required
def make_me_admin():
    if User.query.count() == 1 or current_user.id == 1:
        current_user.is_admin = True
        db.session.commit()
        flash('✅ Вы теперь администратор!')
    else:
        flash('⚠️ Только первый пользователь может стать администратором')
    return redirect(url_for('index'))

# ==================== АВТОРИЗАЦИЯ ====================

@app.route('/register', methods=['GET', 'POST'])
def register():
    session.pop('_flashes', None)
    
    if request.method == 'POST':
        username = request.form['username']
        email = request.form['email']
        password = request.form['password']
        
        if User.query.filter_by(username=username).first():
            flash('❌ Имя пользователя уже существует')
            return redirect(url_for('register'))
        
        if User.query.filter_by(email=email).first():
            flash('❌ Email уже зарегистрирован')
            return redirect(url_for('register'))
        
        if len(password) < 4:
            flash('❌ Пароль должен содержать минимум 4 символа')
            return redirect(url_for('register'))
        
        hashed_password = generate_password_hash(password)
        user = User(username=username, email=email, password=hashed_password)
        db.session.add(user)
        db.session.commit()
        
        login_user(user)
        flash('✅ Регистрация успешна!')
        return redirect(url_for('index'))
    
    return render_template('register.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    session.pop('_flashes', None)
    
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        user = User.query.filter_by(username=username).first()
        
        if user and check_password_hash(user.password, password):
            login_user(user)
            flash(f'✅ Добро пожаловать, {username}!')
            return redirect(url_for('index'))
        
        flash('❌ Неверное имя пользователя или пароль')
    
    return render_template('login.html')

@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('index'))

# ==================== ЗАПУСК ====================

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(debug=True)