from flask import Flask, render_template_string, request, redirect, url_for
import pandas as pd
import os
from datetime import datetime

app = Flask(__name__)

# Конфигурация
EXCEL_FILE = 'правки_бд_по_бс.xlsx'
APP_TITLE = "СИСТЕМА УПРАВЛЕНИЯ БАЗОВЫМИ СТАНЦИЯМИ"

# Стили Билайн (черно-желтые)
CSS_STYLES = """
<style>
    * { margin: 0; padding: 0; box-sizing: border-box; }
    body { 
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
        background: #000000;
        min-height: 100vh;
        padding: 20px;
        color: #333;
    }
    .container { 
        max-width: 1400px; 
        margin: 0 auto; 
        background: white; 
        padding: 30px; 
        border-radius: 10px;
        box-shadow: 0 5px 15px rgba(255,230,0,0.2);
        min-height: 90vh;
    }
    .header { 
        text-align: center; 
        margin-bottom: 30px;
        background: #000000;
        color: #FFE600;
        padding: 25px;
        border-radius: 8px;
        border: 2px solid #FFE600;
    }
    .header h1 { 
        font-size: 2.2em; 
        margin-bottom: 5px;
        font-weight: bold;
    }
    .nav-grid { 
        display: grid; 
        grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); 
        gap: 15px; 
        margin: 25px 0; 
    }
    .nav-card { 
        background: #000000; 
        padding: 20px; 
        border-radius: 8px; 
        text-align: center; 
        text-decoration: none; 
        color: #FFE600;
        border: 1px solid #FFE600;
        transition: all 0.3s ease;
    }
    .nav-card:hover { 
        background: #FFE600; 
        color: #000000;
        transform: translateY(-2px); 
    }
    .nav-card h3 { 
        margin: 10px 0 5px 0;
        font-size: 1.1em;
    }
    .search-box { 
        background: #f8f9fa; 
        padding: 25px; 
        border-radius: 8px; 
        margin: 25px 0; 
        border-left: 4px solid #FFE600;
    }
    .search-form { 
        display: flex; 
        gap: 10px; 
        margin-top: 15px; 
    }
    .search-input { 
        flex: 1; 
        padding: 12px; 
        border: 2px solid #ddd; 
        border-radius: 6px; 
        font-size: 16px; 
    }
    .search-input:focus { 
        outline: none; 
        border-color: #FFE600; 
    }
    .btn { 
        padding: 12px 25px; 
        border: none; 
        border-radius: 6px; 
        font-size: 16px; 
        cursor: pointer; 
        transition: all 0.3s ease; 
        text-decoration: none;
        display: inline-block;
        text-align: center;
        font-weight: 500;
    }
    .btn-primary { 
        background: #000000; 
        color: #FFE600; 
        border: 1px solid #FFE600;
    }
    .btn-primary:hover { 
        background: #FFE600; 
        color: #000000;
    }
    .btn-success { 
        background: #000000; 
        color: #FFE600; 
        border: 1px solid #FFE600;
    }
    .btn-success:hover { 
        background: #FFE600; 
        color: #000000;
    }
    .btn-warning { 
        background: #FFE600; 
        color: #000000; 
        border: 1px solid #000000;
    }
    .btn-warning:hover { 
        background: #000000; 
        color: #FFE600;
    }
    .table-container { 
        background: white; 
        border-radius: 8px; 
        overflow: hidden; 
        margin: 20px 0;
        border: 1px solid #ddd;
    }
    table { 
        width: 100%; 
        border-collapse: collapse; 
    }
    th, td { 
        padding: 12px; 
        text-align: left; 
        border-bottom: 1px solid #e1e5e9; 
    }
    th { 
        background: #000000; 
        font-weight: 600; 
        color: #FFE600;
    }
    tr:hover { 
        background: #f8f9fa; 
    }
    .stats-grid { 
        display: grid; 
        grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); 
        gap: 15px; 
        margin: 25px 0; 
    }
    .stat-card { 
        background: #000000; 
        padding: 20px; 
        border-radius: 8px; 
        text-align: center; 
        border: 1px solid #FFE600;
    }
    .stat-number { 
        font-size: 2em; 
        font-weight: bold; 
        color: #FFE600; 
        margin: 10px 0; 
    }
    .stat-card div:first-child { 
        color: #FFE600;
        font-size: 1.2em;
        margin-bottom: 5px;
    }
    .form-grid { 
        display: grid; 
        grid-template-columns: 1fr 1fr; 
        gap: 25px; 
    }
    .form-section { 
        background: #f8f9fa; 
        padding: 20px; 
        border-radius: 8px; 
        border-left: 4px solid #FFE600;
    }
    .form-group { 
        margin-bottom: 15px; 
    }
    label { 
        display: block; 
        margin-bottom: 8px; 
        font-weight: 600; 
        color: #333; 
    }
    input, select, textarea { 
        width: 100%; 
        padding: 10px; 
        border: 2px solid #e1e5e9; 
        border-radius: 6px; 
        font-size: 16px; 
    }
    input:focus, select:focus { 
        outline: none; 
        border-color: #FFE600; 
    }
    .station-detail { 
        background: white; 
        padding: 25px; 
        border-radius: 8px; 
        margin: 20px 0;
        border: 1px solid #ddd;
    }
    .detail-grid { 
        display: grid; 
        grid-template-columns: 1fr 1fr; 
        gap: 25px; 
    }
    .detail-section h3 { 
        color: #000000; 
        margin-bottom: 15px; 
        padding-bottom: 10px; 
        border-bottom: 2px solid #FFE600; 
    }
    .detail-row { 
        display: flex; 
        justify-content: space-between; 
        padding: 10px 0; 
        border-bottom: 1px solid #f0f0f0; 
    }
    .detail-label { 
        font-weight: 600; 
        color: #666; 
    }
    .detail-value { 
        color: #333; 
        font-weight: 500;
    }
    .alert { 
        padding: 15px; 
        border-radius: 6px; 
        margin: 20px 0; 
        border-left: 4px solid;
    }
    .alert-success { 
        background: #f8fff8; 
        color: #2d5016; 
        border-left-color: #28a745;
    }
    .alert-error { 
        background: #fff8f8; 
        color: #721c24; 
        border-left-color: #dc3545;
    }
    .action-buttons { 
        display: flex; 
        gap: 10px; 
        margin: 20px 0; 
    }
    @media (max-width: 768px) {
        .form-grid, .detail-grid { grid-template-columns: 1fr; }
        .nav-grid { grid-template-columns: 1fr 1fr; }
        .action-buttons { flex-direction: column; }
    }
</style>
"""

def init_excel():
    """Создаем Excel файл если его нет"""
    if not os.path.exists(EXCEL_FILE):
        columns = [
            'Номер станции', 'Название', 'Тип', 'Доступ', 'Получение доступа',
            'Дата обновления', 'Высота ТШ', 'Высота RRU', 'Высота антенны',
            'Высота общей конструкции', 'Ключ', 'Файл источника'
        ]
        df = pd.DataFrame(columns=columns)
        df.to_excel(EXCEL_FILE, index=False)
        return True
    return False

def get_stations():
    """Читаем станции из Excel"""
    try:
        if os.path.exists(EXCEL_FILE):
            df = pd.read_excel(EXCEL_FILE)
            df = df.fillna('')
            return df.to_dict('records')
        return []
    except Exception as e:
        print(f"Ошибка чтения Excel: {e}")
        return []

def save_stations(stations):
    """Сохраняем станции в Excel"""
    try:
        df = pd.DataFrame(stations)
        df.to_excel(EXCEL_FILE, index=False)
        return True
    except Exception as e:
        print(f"Ошибка сохранения Excel: {e}")
        return False

def find_station_by_number(station_number):
    """Находим станцию по номеру"""
    stations = get_stations()
    for station in stations:
        if str(station.get('Номер станции', '')).strip() == str(station_number).strip():
            return station
    return None

# ГЛАВНАЯ СТРАНИЦА
@app.route('/')
def home():
    init_excel()
    stations = get_stations()
    
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>{APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>{APP_TITLE}</h1>
                <p>Билайн | Корпоративная система</p>
            </div>

            <div class="stats-grid">
                <div class="stat-card">
                    <div>Всего станций</div>
                    <div class="stat-number">{len(stations)}</div>
                </div>
                <div class="stat-card">
                    <div>С доступом</div>
                    <div class="stat-number">{len([s for s in stations if s.get('Доступ')])}</div>
                </div>
                <div class="stat-card">
                    <div>Обновлено</div>
                    <div class="stat-number">{len([s for s in stations if s.get('Дата обновления')])}</div>
                </div>
                <div class="stat-card">
                    <div>Файл данных</div>
                    <div class="stat-number">{EXCEL_FILE}</div>
                </div>
            </div>

            <div class="search-box">
                <h2>Поиск базовых станций</h2>
                <form action="/search" method="POST" class="search-form">
                    <input type="text" name="search" placeholder="Введите номер станции, название, тип, ключ..." 
                           class="search-input" required>
                    <button type="submit" class="btn btn-primary">Найти</button>
                </form>
            </div>

            <div class="nav-grid">
                <a href="/all" class="nav-card">
                    <h3>Все станции</h3>
                    <p>Полный список</p>
                </a>
                <a href="/add" class="nav-card">
                    <h3>Добавить станцию</h3>
                    <p>Новая запись</p>
                </a>
                <a href="/search" class="nav-card">
                    <h3>Поиск</h3>
                    <p>Расширенный поиск</p>
                </a>
                <a href="/stats" class="nav-card">
                    <h3>Статистика</h3>
                    <p>Аналитика</p>
                </a>
            </div>

            {f'<div class="alert alert-success">База данных загружена. Станций: {len(stations)}</div>' if stations else ''}
        </div>
    </body>
    </html>
    """
    return html

# ПОИСК СТАНЦИЙ
@app.route('/search', methods=['GET', 'POST'])
def search():
    if request.method == 'POST':
        search_text = request.form.get('search', '').lower().strip()
        stations = get_stations()
        results = []
        
        for station in stations:
            for key, value in station.items():
                if search_text in str(value).lower():
                    results.append(station)
                    break
        
        html = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <title>Результаты поиска - {APP_TITLE}</title>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            {CSS_STYLES}
        </head>
        <body>
            <div class="container">
                <div class="header">
                    <h1>Результаты поиска</h1>
                    <p>По запросу: "{search_text}"</p>
                </div>

                <div class="action-buttons">
                    <a href="/" class="btn btn-primary">Главная</a>
                    <a href="/search" class="btn btn-warning">Новый поиск</a>
                </div>

                <div class="search-box">
                    <form action="/search" method="POST" class="search-form">
                        <input type="text" name="search" value="{search_text}" 
                               class="search-input" placeholder="Попробуйте другой запрос..." required>
                        <button type="submit" class="btn btn-primary">Искать</button>
                    </form>
                </div>
        """
        
        if results:
            html += f"""
                <div class="alert alert-success">Найдено станций: {len(results)}</div>
                <div class="table-container">
                    <table>
                        <thead>
                            <tr>
                                <th>Номер станции</th>
                                <th>Название</th>
                                <th>Тип</th>
                                <th>Доступ</th>
                                <th>Дата обновления</th>
                                <th>Действия</th>
                            </tr>
                        </thead>
                        <tbody>
            """
            
            for station in results:
                html += f"""
                            <tr>
                                <td><strong>{station.get('Номер станции', '')}</strong></td>
                                <td>{station.get('Название', '')}</td>
                                <td>{station.get('Тип', '')}</td>
                                <td>{station.get('Доступ', '')}</td>
                                <td>{station.get('Дата обновления', '')}</td>
                                <td>
                                    <a href="/view/{station.get('Номер станции', '')}" class="btn btn-primary" style="padding: 8px 12px;">Просмотр</a>
                                    <a href="/edit/{station.get('Номер станции', '')}" class="btn btn-warning" style="padding: 8px 12px;">Изменить</a>
                                </td>
                            </tr>
                """
            
            html += """
                        </tbody>
                    </table>
                </div>
            """
        else:
            html += """
                <div class="alert alert-error" style="text-align: center; padding: 40px;">
                    <h2>Ничего не найдено</h2>
                    <p>Попробуйте изменить поисковый запрос</p>
                </div>
            """
        
        html += """
            </div>
        </body>
        </html>
        """
        return html
    
    # GET запрос - форма поиска
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Поиск станций - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Поиск базовых станций</h1>
                <p>Поиск по любым параметрам</p>
            </div>

            <div class="action-buttons">
                <a href="/" class="btn btn-primary">Главная</a>
            </div>

            <div class="search-box">
                <form action="/search" method="POST" class="search-form">
                    <input type="text" name="search" class="search-input" 
                           placeholder="Введите номер, название, тип, ключ, доступ..." required>
                    <button type="submit" class="btn btn-primary">Найти станции</button>
                </form>
            </div>
        </div>
    </body>
    </html>
    """
    return html

# ВСЕ СТАНЦИИ
@app.route('/all')
def all_stations():
    stations = get_stations()
    
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Все станции - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Все базовые станции</h1>
                <p>Полный список ({len(stations)} станций)</p>
            </div>

            <div class="action-buttons">
                <a href="/" class="btn btn-primary">Главная</a>
                <a href="/add" class="btn btn-success">Добавить станцию</a>
                <a href="/search" class="btn btn-warning">Поиск</a>
            </div>

            <div class="stats-grid">
                <div class="stat-card">
                    <div>Всего станций</div>
                    <div class="stat-number">{len(stations)}</div>
                </div>
                <div class="stat-card">
                    <div>С датой обновления</div>
                    <div class="stat-number">{len([s for s in stations if s.get('Дата обновления')])}</div>
                </div>
                <div class="stat-card">
                    <div>С ключами</div>
                    <div class="stat-number">{len([s for s in stations if s.get('Ключ')])}</div>
                </div>
                <div class="stat-card">
                    <div>С файлами</div>
                    <div class="stat-number">{len([s for s in stations if s.get('Файл источника')])}</div>
                </div>
            </div>
    """
    
    if stations:
        html += f"""
            <div class="alert alert-success">Загружено станций: {len(stations)}</div>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>Номер станции</th>
                            <th>Название</th>
                            <th>Тип</th>
                            <th>Доступ</th>
                            <th>Дата обновления</th>
                            <th>Высота ТШ</th>
                            <th>Действия</th>
                        </tr>
                    </thead>
                    <tbody>
        """
        
        for station in stations:
            html += f"""
                        <tr>
                            <td><strong>{station.get('Номер станции', '')}</strong></td>
                            <td>{station.get('Название', '')}</td>
                            <td>{station.get('Тип', '')}</td>
                            <td>{station.get('Доступ', '')}</td>
                            <td>{station.get('Дата обновления', '')}</td>
                            <td>{station.get('Высота ТШ', '')}</td>
                            <td>
                                <a href="/view/{station.get('Номер станции', '')}" class="btn btn-primary" style="padding: 6px 10px; margin: 2px;">Просмотр</a>
                                <a href="/edit/{station.get('Номер станции', '')}" class="btn btn-warning" style="padding: 6px 10px; margin: 2px;">Изменить</a>
                            </td>
                        </tr>
            """
        
        html += """
                    </tbody>
                </table>
            </div>
        """
    else:
        html += """
            <div class="alert alert-error" style="text-align: center; padding: 60px;">
                <h2>База данных пуста</h2>
                <p>Нет ни одной базовой станции в системе</p>
                <div style="margin-top: 20px;">
                    <a href="/add" class="btn btn-success" style="padding: 15px 30px; font-size: 18px;">
                        Добавить первую станцию
                    </a>
                </div>
            </div>
        """
    
    html += """
        </div>
    </body>
    </html>
    """
    return html

# ПРОСМОТР СТАНЦИИ
@app.route('/view/<station_number>')
def view_station(station_number):
    station = find_station_by_number(station_number)
    
    if not station:
        return f"""
        <!DOCTYPE html>
        <html>
        <head><title>Ошибка - {APP_TITLE}</title>{CSS_STYLES}</head>
        <body>
            <div class="container">
                <div class="alert alert-error">
                    <h2>Станция не найдена</h2>
                    <p>Станция с номером <strong>{station_number}</strong> не существует</p>
                    <a href="/all" class="btn btn-primary">К списку станций</a>
                </div>
            </div>
        </body>
        </html>
        """
    
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>{station.get('Номер станции', '')} - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>{station.get('Номер станции', '')} - {station.get('Название', '')}</h1>
                <p>Детальная информация о базовой станции</p>
            </div>

            <div class="action-buttons">
                <a href="/all" class="btn btn-primary">Все станции</a>
                <a href="/edit/{station.get('Номер станции', '')}" class="btn btn-warning">Редактировать</a>
                <a href="/search" class="btn btn-success">Поиск</a>
            </div>

            <div class="station-detail">
                <div class="detail-grid">
                    <div class="detail-section">
                        <h3>Основная информация</h3>
                        <div class="detail-row">
                            <span class="detail-label">Номер станции:</span>
                            <span class="detail-value"><strong>{station.get('Номер станции', '—')}</strong></span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Название:</span>
                            <span class="detail-value">{station.get('Название', '—')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Тип:</span>
                            <span class="detail-value">{station.get('Тип', '—')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Доступ:</span>
                            <span class="detail-value">{station.get('Доступ', '—')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Получение доступа:</span>
                            <span class="detail-value">{station.get('Получение доступа', '—')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Дата обновления:</span>
                            <span class="detail-value">{station.get('Дата обновления', '—')}</span>
                        </div>
                    </div>

                    <div class="detail-section">
                        <h3>Технические характеристики</h3>
                        <div class="detail-row">
                            <span class="detail-label">Высота ТШ:</span>
                            <span class="detail-value">{station.get('Высота ТШ', '—')} м</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Высота RRU:</span>
                            <span class="detail-value">{station.get('Высота RRU', '—')} м</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Высота антенны:</span>
                            <span class="detail-value">{station.get('Высота антенны', '—')} м</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Общая высота конструкции:</span>
                            <span class="detail-value">{station.get('Высота общей конструкции', '—')} м</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Ключ:</span>
                            <span class="detail-value">{station.get('Ключ', '—')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Файл источника:</span>
                            <span class="detail-value">{station.get('Файл источника', '—')}</span>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </body>
    </html>
    """
    return html

# ДОБАВЛЕНИЕ СТАНЦИИ
@app.route('/add', methods=['GET', 'POST'])
def add_station():
    if request.method == 'POST':
        new_station = {
            'Номер станции': request.form.get('station_number'),
            'Название': request.form.get('name'),
            'Тип': request.form.get('type'),
            'Доступ': request.form.get('access'),
            'Получение доступа': request.form.get('access_receipt'),
            'Дата обновления': request.form.get('update_date'),
            'Высота ТШ': request.form.get('height_tsh'),
            'Высота RRU': request.form.get('height_rru'),
            'Высота антенны': request.form.get('height_antenna'),
            'Высота общей конструкции': request.form.get('height_total'),
            'Ключ': request.form.get('key'),
            'Файл источника': request.form.get('source_file')
        }
        
        stations = get_stations()
        stations.append(new_station)
        
        if save_stations(stations):
            success_html = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <title>Успех - {APP_TITLE}</title>
                <meta charset="UTF-8">
                <meta name="viewport" content="width=device-width, initial-scale=1.0">
                {CSS_STYLES}
            </head>
            <body>
                <div class="container">
                    <div class="header">
                        <h1>Станция добавлена!</h1>
                        <p>Данные успешно сохранены в Excel файл</p>
                    </div>

                    <div class="alert alert-success" style="text-align: center; padding: 30px;">
                        <h2>Базовая станция "{new_station['Номер станции']}" успешно создана!</h2>
                        <p>Все данные сохранены в файл: <strong>{EXCEL_FILE}</strong></p>
                    </div>

                    <div class="action-buttons" style="justify-content: center;">
                        <a href="/add" class="btn btn-success">Добавить еще</a>
                        <a href="/view/{new_station['Номер станции']}" class="btn btn-primary">Просмотреть</a>
                        <a href="/all" class="btn btn-warning">Все станции</a>
                        <a href="/" class="btn btn-primary">Главная</a>
                    </div>
                </div>
            </body>
            </html>
            """
            return success_html
        else:
            return "Ошибка сохранения"

    # GET запрос - форма добавления
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Добавить станцию - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Добавить новую базовую станцию</h1>
                <p>Заполните информацию о новой базовой станции</p>
            </div>

            <div class="action-buttons">
                <a href="/all" class="btn btn-primary">Все станции</a>
                <a href="/" class="btn btn-warning">Главная</a>
            </div>

            <form method="POST">
                <div class="form-grid">
                    <div class="form-section">
                        <h3>Основная информация</h3>
                        
                        <div class="form-group">
                            <label for="station_number">Номер станции *</label>
                            <input type="text" id="station_number" name="station_number" required 
                                   placeholder="Например: BS-001">
                        </div>
                        
                        <div class="form-group">
                            <label for="name">Название станции *</label>
                            <input type="text" id="name" name="name" required 
                                   placeholder="Например: Базовая станция Ленинский пр-т">
                        </div>
                        
                        <div class="form-group">
                            <label for="type">Тип</label>
                            <input type="text" id="type" name="type" 
                                   placeholder="Например: Уличная">
                        </div>
                        
                        <div class="form-group">
                            <label for="access">Доступ</label>
                            <input type="text" id="access" name="access" 
                                   placeholder="Например: Свободный">
                        </div>
                        
                        <div class="form-group">
                            <label for="access_receipt">Получение доступа</label>
                            <input type="text" id="access_receipt" name="access_receipt" 
                                   placeholder="Например: Код 1234">
                        </div>
                        
                        <div class="form-group">
                            <label for="update_date">Дата обновления</label>
                            <input type="date" id="update_date" name="update_date">
                        </div>
                    </div>
                    
                    <div class="form-section">
                        <h3>Технические параметры</h3>
                        
                        <div class="form-group">
                            <label for="height_tsh">Высота ТШ (м)</label>
                            <input type="number" step="0.1" id="height_tsh" name="height_tsh" 
                                   placeholder="Например: 30.5">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_rru">Высота RRU (м)</label>
                            <input type="number" step="0.1" id="height_rru" name="height_rru" 
                                   placeholder="Например: 25.0">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_antenna">Высота антенны (м)</label>
                            <input type="number" step="0.1" id="height_antenna" name="height_antenna" 
                                   placeholder="Например: 28.0">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_total">Общая высота конструкции (м)</label>
                            <input type="number" step="0.1" id="height_total" name="height_total" 
                                   placeholder="Например: 35.0">
                        </div>
                        
                        <div class="form-group">
                            <label for="key">Ключ</label>
                            <input type="text" id="key" name="key" 
                                   placeholder="Например: KEY-001">
                        </div>
                        
                        <div class="form-group">
                            <label for="source_file">Файл источника</label>
                            <input type="text" id="source_file" name="source_file" 
                                   placeholder="Например: source1.pdf">
                        </div>
                    </div>
                </div>
                
                <div style="text-align: center; margin-top: 30px;">
                    <button type="submit" class="btn btn-success" style="padding: 15px 40px; font-size: 18px;">
                        Сохранить станцию
                    </button>
                </div>
            </form>
        </div>
    </body>
    </html>
    """
    return html

# РЕДАКТИРОВАНИЕ СТАНЦИИ
@app.route('/edit/<station_number>', methods=['GET', 'POST'])
def edit_station(station_number):
    station = find_station_by_number(station_number)
    
    if not station:
        return f"""
        <!DOCTYPE html>
        <html>
        <head><title>Ошибка - {APP_TITLE}</title>{CSS_STYLES}</head>
        <body>
            <div class="container">
                <div class="alert alert-error">
                    <h2>Станция не найдена</h2>
                    <p>Станция с номером <strong>{station_number}</strong> не существует</p>
                    <a href="/all" class="btn btn-primary">К списку станций</a>
                </div>
            </div>
        </body>
        </html>
        """
    
    if request.method == 'POST':
        updated_station = {
            'Номер станции': request.form.get('station_number'),
            'Название': request.form.get('name'),
            'Тип': request.form.get('type'),
            'Доступ': request.form.get('access'),
            'Получение доступа': request.form.get('access_receipt'),
            'Дата обновления': request.form.get('update_date'),
            'Высота ТШ': request.form.get('height_tsh'),
            'Высота RRU': request.form.get('height_rru'),
            'Высота антенны': request.form.get('height_antenna'),
            'Высота общей конструкции': request.form.get('height_total'),
            'Ключ': request.form.get('key'),
            'Файл источника': request.form.get('source_file')
        }
        
        stations = get_stations()
        # Находим и обновляем станцию
        for i, s in enumerate(stations):
            if str(s.get('Номер станции', '')).strip() == station_number.strip():
                stations[i] = updated_station
                break
        
        if save_stations(stations):
            return f"""
            <!DOCTYPE html>
            <html>
            <head>
                <title>Успех - {APP_TITLE}</title>
                <meta charset="UTF-8">
                <meta name="viewport" content="width=device-width, initial-scale=1.0">
                {CSS_STYLES}
            </head>
            <body>
                <div class="container">
                    <div class="header">
                        <h1>Станция обновлена!</h1>
                        <p>Изменения успешно сохранены</p>
                    </div>

                    <div class="alert alert-success" style="text-align: center; padding: 30px;">
                        <h2>Станция "{updated_station['Номер станции']}" успешно обновлена!</h2>
                        <p>Все изменения сохранены в файл: <strong>{EXCEL_FILE}</strong></p>
                    </div>

                    <div class="action-buttons" style="justify-content: center;">
                        <a href="/view/{updated_station['Номер станции']}" class="btn btn-primary">Просмотреть</a>
                        <a href="/edit/{updated_station['Номер станции']}" class="btn btn-warning">Редактировать</a>
                        <a href="/all" class="btn btn-success">Все станции</a>
                        <a href="/" class="btn btn-primary">Главная</a>
                    </div>
                </div>
            </body>
            </html>
            """
        else:
            return "Ошибка сохранения"
    
    # GET запрос - форма редактирования
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Редактировать {station.get('Номер станции', '')} - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Редактирование станции</h1>
                <p>{station.get('Номер станции', '')} - {station.get('Название', '')}</p>
            </div>

            <div class="action-buttons">
                <a href="/view/{station.get('Номер станции', '')}" class="btn btn-primary">Просмотр</a>
                <a href="/all" class="btn btn-warning">Все станции</a>
                <a href="/" class="btn btn-success">Главная</a>
            </div>

            <form method="POST">
                <div class="form-grid">
                    <div class="form-section">
                        <h3>Основная информация</h3>
                        
                        <div class="form-group">
                            <label for="station_number">Номер станции *</label>
                            <input type="text" id="station_number" name="station_number" 
                                   value="{station.get('Номер станции', '')}" required>
                        </div>
                        
                        <div class="form-group">
                            <label for="name">Название станции *</label>
                            <input type="text" id="name" name="name" 
                                   value="{station.get('Название', '')}" required>
                        </div>
                        
                        <div class="form-group">
                            <label for="type">Тип</label>
                            <input type="text" id="type" name="type" 
                                   value="{station.get('Тип', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="access">Доступ</label>
                            <input type="text" id="access" name="access" 
                                   value="{station.get('Доступ', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="access_receipt">Получение доступа</label>
                            <input type="text" id="access_receipt" name="access_receipt" 
                                   value="{station.get('Получение доступа', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="update_date">Дата обновления</label>
                            <input type="date" id="update_date" name="update_date" 
                                   value="{station.get('Дата обновления', '')}">
                        </div>
                    </div>
                    
                    <div class="form-section">
                        <h3>Технические параметры</h3>
                        
                        <div class="form-group">
                            <label for="height_tsh">Высота ТШ (м)</label>
                            <input type="number" step="0.1" id="height_tsh" name="height_tsh" 
                                   value="{station.get('Высота ТШ', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_rru">Высота RRU (м)</label>
                            <input type="number" step="0.1" id="height_rru" name="height_rru" 
                                   value="{station.get('Высота RRU', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_antenna">Высота антенны (м)</label>
                            <input type="number" step="0.1" id="height_antenna" name="height_antenna" 
                                   value="{station.get('Высота антенны', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="height_total">Общая высота конструкции (м)</label>
                            <input type="number" step="0.1" id="height_total" name="height_total" 
                                   value="{station.get('Высота общей конструкции', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="key">Ключ</label>
                            <input type="text" id="key" name="key" 
                                   value="{station.get('Ключ', '')}">
                        </div>
                        
                        <div class="form-group">
                            <label for="source_file">Файл источника</label>
                            <input type="text" id="source_file" name="source_file" 
                                   value="{station.get('Файл источника', '')}">
                        </div>
                    </div>
                </div>
                
                <div style="text-align: center; margin-top: 30px;">
                    <button type="submit" class="btn btn-success" style="padding: 15px 40px; font-size: 18px;">
                        Сохранить изменения
                    </button>
                </div>
            </form>
        </div>
    </body>
    </html>
    """
    return html

# СТАТИСТИКА
@app.route('/stats')
def stats():
    stations = get_stations()
    
    # Собираем статистику
    total_stations = len(stations)
    stations_with_access = len([s for s in stations if s.get('Доступ')])
    stations_with_keys = len([s for s in stations if s.get('Ключ')])
    stations_with_files = len([s for s in stations if s.get('Файл источника')])
    
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Статистика - {APP_TITLE}</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        {CSS_STYLES}
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Статистика системы</h1>
                <p>Аналитика и отчеты по базовым станциям</p>
            </div>

            <div class="action-buttons">
                <a href="/" class="btn btn-primary">Главная</a>
                <a href="/all" class="btn btn-success">Все станции</a>
            </div>

            <div class="stats-grid">
                <div class="stat-card">
                    <div>Всего станций</div>
                    <div class="stat-number">{total_stations}</div>
                </div>
                <div class="stat-card">
                    <div>С доступом</div>
                    <div class="stat-number">{stations_with_access}</div>
                </div>
                <div class="stat-card">
                    <div>С ключами</div>
                    <div class="stat-number">{stations_with_keys}</div>
                </div>
                <div class="stat-card">
                    <div>С файлами</div>
                    <div class="stat-number">{stations_with_files}</div>
                </div>
            </div>

            <div class="station-detail">
                <h3>Общая информация</h3>
                <div class="detail-grid">
                    <div>
                        <div class="detail-row">
                            <span class="detail-label">Всего станций:</span>
                            <span class="detail-value">{total_stations}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Файл данных:</span>
                            <span class="detail-value">{EXCEL_FILE}</span>
                        </div>
                    </div>
                    <div>
                        <div class="detail-row">
                            <span class="detail-label">Последнее обновление:</span>
                            <span class="detail-value">{datetime.now().strftime('%d.%m.%Y %H:%M')}</span>
                        </div>
                        <div class="detail-row">
                            <span class="detail-label">Система:</span>
                            <span class="detail-value">Flask + Pandas + Excel</span>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </body>
    </html>
    """
    return html

if __name__ == '__main__':
    print("ЗАПУСК СИСТЕМЫ УПРАВЛЕНИЯ БАЗОВЫМИ СТАНЦИЯМИ")
    print("Билайн | Корпоративная система")
    print(f"Файл данных: {EXCEL_FILE}")
    print("Сайт доступен по адресу: http://localhost:5000")
    print("=" * 50)
    app.run(debug=True, host='127.0.0.1', port=5000)