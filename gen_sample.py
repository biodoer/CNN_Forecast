import openpyxl
import random
import math
import os

random.seed(42)

PROVINCES = ['北京', '上海', '广东', '浙江', '江苏', '四川', '湖北', '湖南', '山东', '河南',
             '福建', '安徽', '河北', '辽宁', '陕西', '江西', '重庆', '广西', '云南', '贵州']

PROV_COORDS = {
    '北京': (116.4, 39.9), '上海': (121.5, 31.2), '广东': (113.3, 23.1),
    '浙江': (120.2, 30.3), '江苏': (118.8, 32.1), '四川': (104.1, 30.6),
    '湖北': (114.3, 30.6), '湖南': (113.0, 28.2), '山东': (117.0, 36.7),
    '河南': (113.7, 34.8), '福建': (119.3, 26.1), '安徽': (117.3, 31.9),
    '河北': (114.5, 38.0), '辽宁': (123.4, 41.8), '陕西': (108.9, 34.3),
    '江西': (115.9, 28.7), '重庆': (106.6, 29.6), '广西': (108.3, 22.8),
    '云南': (102.7, 25.0), '贵州': (106.7, 26.6)
}

def haversine(lat1, lon1, lat2, lon2):
    R = 6371
    dLat = math.radians(lat2 - lat1)
    dLon = math.radians(lon2 - lon1)
    a = math.sin(dLat/2)**2 + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dLon/2)**2
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))

def gen_target():
    native = random.choice(PROVINCES)
    lon, lat = PROV_COORDS[native]
    return {
        'age': random.randint(25, 65),
        'cm': 0,
        'level': 0,
        'native': native,
        'lon': round(lon + random.uniform(-1, 1), 4),
        'lat': round(lat + random.uniform(-1, 1), 4)
    }

def gen_candidate(target, is_close=False):
    if is_close:
        native = target['native'] if random.random() < 0.7 else random.choice(PROVINCES)
        lon, lat = PROV_COORDS[native]
        cand_lon = round(target['lon'] + random.uniform(-3, 3), 4)
        cand_lat = round(target['lat'] + random.uniform(-3, 3), 4)
        dist_km = haversine(target['lat'], target['lon'], cand_lat, cand_lon)
        cm = round(max(50, dist_km * random.uniform(0.5, 2.0) + random.uniform(-100, 100)), 1)
        level = random.randint(3, 5)
    else:
        native = random.choice(PROVINCES)
        lon, lat = PROV_COORDS[native]
        cand_lon = round(lon + random.uniform(-3, 3), 4)
        cand_lat = round(lat + random.uniform(-3, 3), 4)
        dist_km = haversine(target['lat'], target['lon'], cand_lat, cand_lon)
        cm = round(max(100, dist_km * random.uniform(1.0, 4.0) + random.uniform(0, 500)), 1)
        level = random.randint(1, 3)
    return {
        'age': random.randint(20, 70),
        'cm': cm,
        'level': level,
        'native': native,
        'lon': cand_lon,
        'lat': cand_lat
    }

def fill_row(ws, row, person):
    ws.cell(row=row, column=7, value=person['age'])
    ws.cell(row=row, column=9, value=person['cm'])
    ws.cell(row=row, column=10, value=person['level'])
    ws.cell(row=row, column=11, value=person['native'])
    ws.cell(row=row, column=12, value=person['lon'])
    ws.cell(row=row, column=13, value=person['lat'])

def create_training_file(filename, num_candidates=15):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    headers = ['', '', '', '', '', '', '年龄', '', '厘摩距离', '匹配级别', '籍贯', '经度', '纬度']
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    target = gen_target()
    close_count = random.randint(2, 5)
    for i in range(close_count):
        fill_row(ws, 2 + i, gen_candidate(target, is_close=True))
    for i in range(num_candidates - close_count):
        fill_row(ws, 2 + close_count + i, gen_candidate(target, is_close=False))
    fill_row(ws, num_candidates + 2, target)
    wb.save(filename)

def create_test_file(filename, num_candidates=20):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    headers = ['', '', '', '', '', '', '年龄', '', '厘摩距离', '匹配级别', '籍贯', '经度', '纬度']
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    target = gen_target()
    close_count = random.randint(3, 6)
    for i in range(close_count):
        fill_row(ws, 2 + i, gen_candidate(target, is_close=True))
    for i in range(num_candidates - close_count):
        fill_row(ws, 2 + close_count + i, gen_candidate(target, is_close=False))
    fill_row(ws, num_candidates + 2, target)
    wb.save(filename)

os.makedirs('/workspace/sample_data', exist_ok=True)
for i in range(8):
    create_training_file(f'/workspace/sample_data/train_{i+1}.xlsx', num_candidates=random.randint(12, 25))
create_test_file('/workspace/sample_data/test.xlsx', num_candidates=20)
print("Sample data generated in /workspace/sample_data/")
print("Training files: train_1.xlsx ~ train_8.xlsx")
print("Test file: test.xlsx")
