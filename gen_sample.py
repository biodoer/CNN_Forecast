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

def gen_person(age_range=(20, 70), native=None, cm_range=(5, 3600), level_range=(1, 5)):
    native = native or random.choice(PROVINCES)
    lon, lat = PROV_COORDS[native]
    return {
        'age': random.randint(*age_range),
        'cm': round(random.uniform(*cm_range), 1),
        'level': random.randint(*level_range),
        'native': native,
        'lon': round(lon + random.uniform(-2, 2), 4),
        'lat': round(lat + random.uniform(-2, 2), 4)
    }

def gen_truth(target):
    truth_native = target['native'] if random.random() < 0.6 else random.choice(PROVINCES)
    lon, lat = PROV_COORDS[truth_native]
    return {
        'age': target['age'] + random.randint(-10, 10),
        'cm': round(random.uniform(200, 3600), 1),
        'level': random.randint(3, 5),
        'native': truth_native,
        'lon': round(lon + random.uniform(-1, 1), 4),
        'lat': round(lat + random.uniform(-1, 1), 4)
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

    target = gen_person()
    truth = gen_truth(target)

    fill_row(ws, 2, truth)
    fill_row(ws, 3, target)

    for i in range(num_candidates):
        cand = gen_person(cm_range=(5, 800), level_range=(1, 3))
        fill_row(ws, 4 + i, cand)

    wb.save(filename)

def create_test_file(filename, num_candidates=20):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"

    headers = ['', '', '', '', '', '', '年龄', '', '厘摩距离', '匹配级别', '籍贯', '经度', '纬度']
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)

    target = gen_person()
    truth = gen_truth(target)

    fill_row(ws, 2, truth)
    fill_row(ws, 3, target)

    for i in range(num_candidates):
        if i == 0:
            similar = gen_truth(target)
            similar['cm'] = round(random.uniform(150, 600), 1)
            similar['level'] = random.randint(2, 4)
            fill_row(ws, 4 + i, similar)
        else:
            cand = gen_person(cm_range=(5, 500), level_range=(1, 3))
            fill_row(ws, 4 + i, cand)

    wb.save(filename)

os.makedirs('/workspace/sample_data', exist_ok=True)

for i in range(5):
    create_training_file(f'/workspace/sample_data/train_{i+1}.xlsx', num_candidates=random.randint(10, 20))

create_test_file('/workspace/sample_data/test.xlsx', num_candidates=20)

print("Sample data generated in /workspace/sample_data/")
print("Training files: train_1.xlsx ~ train_5.xlsx")
print("Test file: test.xlsx")
