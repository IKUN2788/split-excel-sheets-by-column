import pandas as pd
import os
from datetime import datetime, timedelta
import random

def create_test_excel():
    """创建测试用的Excel文件，包含多个sheet和不同的数据结构"""
    
    # 创建测试数据
    
    # Sheet1: 员工信息
    employees_data = {
        '员工ID': [f'EMP{str(i).zfill(3)}' for i in range(1, 51)],
        '姓名': [f'员工{i}' for i in range(1, 51)],
        '部门': ['销售部', '技术部', '人事部', '财务部', '市场部'] * 10,
        '职位': ['经理', '主管', '专员', '助理'] * 12 + ['经理', '主管'],
        '入职日期': [datetime(2020, 1, 1) + timedelta(days=random.randint(0, 1000)) for _ in range(50)],
        '薪资': [random.randint(5000, 20000) for _ in range(50)],
        '工作地点': ['北京', '上海', '广州', '深圳', '杭州'] * 10
    }
    
    # Sheet2: 销售记录
    sales_data = {
        '订单号': [f'ORD{str(i).zfill(6)}' for i in range(1, 101)],
        '客户名称': [f'客户{i}' for i in range(1, 101)],
        '产品类别': ['电子产品', '服装', '食品', '图书', '家具'] * 20,
        '销售金额': [random.randint(100, 10000) for _ in range(100)],
        '销售日期': [datetime(2023, 1, 1) + timedelta(days=random.randint(0, 365)) for _ in range(100)],
        '销售员': [f'销售员{random.randint(1, 10)}' for _ in range(100)],
        '地区': ['华北', '华东', '华南', '华中', '西南', '西北', '东北'] * 14 + ['华北', '华东']
    }
    
    # Sheet3: 产品库存
    products_data = {
        '产品编号': [f'PRD{str(i).zfill(4)}' for i in range(1, 81)],
        '产品名称': [f'产品{i}' for i in range(1, 81)],
        '分类': ['A类', 'B类', 'C类'] * 26 + ['A类', 'B类'],
        '库存数量': [random.randint(0, 1000) for _ in range(80)],
        '单价': [random.randint(10, 500) for _ in range(80)],
        '供应商': ['供应商A', '供应商B', '供应商C', '供应商D'] * 20,
        '仓库位置': ['仓库1', '仓库2', '仓库3'] * 26 + ['仓库1', '仓库2']
    }
    
    # Sheet4: 财务数据（表头在第3行）
    finance_data = {
        '科目代码': [f'ACC{str(i).zfill(3)}' for i in range(1, 61)],
        '科目名称': [f'科目{i}' for i in range(1, 61)],
        '借方金额': [random.randint(0, 100000) for _ in range(60)],
        '贷方金额': [random.randint(0, 100000) for _ in range(60)],
        '月份': ['2023-01', '2023-02', '2023-03', '2023-04', '2023-05', '2023-06'] * 10,
        '部门': ['财务部', '销售部', '采购部'] * 20,
        '项目': ['项目A', '项目B', '项目C', '项目D'] * 15
    }
    
    # 创建Excel文件
    output_file = os.path.join(os.path.dirname(__file__), '测试数据.xlsx')
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Sheet1: 员工信息
        df_employees = pd.DataFrame(employees_data)
        df_employees.to_excel(writer, sheet_name='员工信息', index=False)
        
        # Sheet2: 销售记录
        df_sales = pd.DataFrame(sales_data)
        df_sales.to_excel(writer, sheet_name='销售记录', index=False)
        
        # Sheet3: 产品库存
        df_products = pd.DataFrame(products_data)
        df_products.to_excel(writer, sheet_name='产品库存', index=False)
        
        # Sheet4: 财务数据（在第3行开始写入数据，前两行留空）
        df_finance = pd.DataFrame(finance_data)
        df_finance.to_excel(writer, sheet_name='财务数据', index=False, startrow=2)
        
        # 在财务数据sheet的前两行添加一些说明文字
        worksheet = writer.sheets['财务数据']
        worksheet['A1'] = '财务数据报表'
        worksheet['A2'] = '注意：表头从第3行开始'
    
    print(f"测试Excel文件已创建: {output_file}")
    print("\n文件包含以下sheet:")
    print("1. 员工信息 - 可按'部门'、'职位'、'工作地点'拆分")
    print("2. 销售记录 - 可按'产品类别'、'销售员'、'地区'拆分")
    print("3. 产品库存 - 可按'分类'、'供应商'、'仓库位置'拆分")
    print("4. 财务数据 - 表头在第3行，可按'月份'、'部门'、'项目'拆分")
    
    return output_file

if __name__ == "__main__":
    create_test_excel()