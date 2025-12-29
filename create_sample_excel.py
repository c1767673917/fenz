#!/usr/bin/env python3
"""创建示例人员Excel文件"""

import openpyxl

def create_sample():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "人员名单"

    # 添加表头
    ws['A1'] = '姓名'
    ws['B1'] = '性别'

    # 示例数据
    sample_data = [
        ('张伟', '男'),
        ('李娜', '女'),
        ('王强', '男'),
        ('刘芳', '女'),
        ('陈明', '男'),
        ('杨丽', '女'),
        ('赵军', '男'),
        ('周雪', '女'),
        ('吴刚', '男'),
        ('郑婷', '女'),
        ('孙磊', '男'),
        ('朱红', '女'),
        ('马超', '男'),
        ('胡敏', '女'),
        ('林涛', '男'),
        ('何静', '女'),
        ('高峰', '男'),
        ('罗慧', '女'),
        ('郭鹏', '男'),
        ('梁玲', '女'),
    ]

    for i, (name, gender) in enumerate(sample_data, start=2):
        ws[f'A{i}'] = name
        ws[f'B{i}'] = gender

    wb.save('人员.xlsx')
    print(f"已创建示例文件：人员.xlsx（共 {len(sample_data)} 人）")

if __name__ == '__main__':
    create_sample()
