import requests
import pandas as pd
from datetime import datetime
import os
import sys

# ========== НАСТРОЙКИ (берутся из переменных окружения) ==========
ACCESS_TOKEN = os.environ.get('VK_ACCESS_TOKEN')
GROUP_ID = os.environ.get('VK_GROUP_ID')
EXCEL_FILE = "Управление_проектом_Словесная_дуэль.xlsx"

def get_vk_stats(date_from, date_to):
    """Получает статистику сообщества за период через метод stats.get"""
    url = "https://api.vk.com/method/stats.get"
    
    params = {
        'access_token': ACCESS_TOKEN,
        'v': '5.199',
        'group_id': GROUP_ID,
        'date_from': date_from,
        'date_to': date_to
    }
    
    try:
        response = requests.get(url, params=params)
        data = response.json()
        
        if 'error' in data:
            print(f"Ошибка API: {data['error']['error_msg']}")
            return {}
        
        stats = {}
        for period in data.get('response', []):
            day = period.get('day', '')
            views = period.get('views', 0)
            if day:
                stats[day] = views
        
        return stats
        
    except Exception as e:
        print(f"Ошибка при запросе: {e}")
        return {}

def aggregate_by_month(daily_stats):
    """Агрегирует дневную статистику по месяцам"""
    monthly_stats = {}
    
    for date_str, views in daily_stats.items():
        month_key = date_str[:7]
        
        if month_key in monthly_stats:
            monthly_stats[month_key] += views
        else:
            monthly_stats[month_key] = views
    
    return monthly_stats

def update_excel_with_stats():
    print("🚀 Начинаем обновление статистики...")
    
    if not ACCESS_TOKEN or not GROUP_ID:
        print("❌ Ошибка: не найдены переменные окружения VK_ACCESS_TOKEN или VK_GROUP_ID")
        sys.exit(1)
    
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name='Медиаплан')
        print("✅ Файл Excel загружен")
    except Exception as e:
        print(f"❌ Ошибка загрузки файла: {e}")
        return
    
    df['Месяц'] = pd.to_datetime(df['Месяц'])
    start_date = df['Месяц'].min().strftime('%Y-%m-%d')
    end_date = df['Месяц'].max().strftime('%Y-%m-%d')
    
    print(f"📅 Собираем статистику за период: {start_date} - {end_date}")
    
    daily_stats = get_vk_stats(start_date, end_date)
    
    if not daily_stats:
        print("⚠️ Не удалось получить статистику. Проверьте токен и ID группы.")
        return
    
    monthly_views = aggregate_by_month(daily_stats)
    print(f"📊 Получена статистика за {len(monthly_views)} месяцев")
    
    for idx, row in df.iterrows():
        month_str = row['Месяц'].strftime('%Y-%m')
        if month_str in monthly_views:
            df.loc[idx, 'Просмотры (факт)'] = monthly_views[month_str]
            print(f"   {month_str}: {monthly_views[month_str]} просмотров")
    
    try:
        # === ЭТО СТРОКА ИСПРАВЛЕНА: mode='w' вместо mode='a' ===
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as writer:
            df.to_excel(writer, sheet_name='Медиаплан', index=False)
        print(f"✅ Файл сохранен: {EXCEL_FILE}")
    except Exception as e:
        print(f"❌ Ошибка сохранения: {e}")

if __name__ == "__main__":
    update_excel_with_stats()