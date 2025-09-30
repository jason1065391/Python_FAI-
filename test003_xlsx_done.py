import os
from openpyxl import load_workbook

# 函數，定義 單一Excel文件中替换文字的函数
def replace_in_xlsx(file_path, replacements):
    if not os.path.exists(file_path):
        print(f"文件 {file_path} 不存在。")
        return

    wb = load_workbook(file_path)

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    # 對文字進行替換
                    for old_text, new_text in replacements.items():
                        cell.value = cell.value.replace(old_text, new_text)

    wb.save(file_path)
    print(f"文件 {file_path} 中的文字替換完成。")

#函數，定義 使用迴圈批量更換檔案
def batch_replace_in_xlsx(folder_path, replacements):
    for filename in os.listdir(folder_path):
        if filename.endswith('.xlsx'):
            file_path = os.path.join(folder_path, filename)
            replace_in_xlsx(file_path, replacements)

# 函数，字典
replacements = {
    '电子称': 'Electronic scale',
    '牙规' : 'Thread gauge ',
    '变形' : 'Deformed',
    '翘曲' : 'Warped',
    '表面纹理不均' : 'Uneven surface texture',
    '产品未晒纹' : 'No Texture',
    '产品有轻微毛边' : 'Slight burr',
    '困气' : 'Air traps',
    '缩水' : 'Sink mark',
    '合模线毛边' : 'Parting line burr',
    '表面浮纤' : 'Surface floating fiber',
    '多胶' : 'Extra material',
    '溢胶' : 'Extra material',
    '料件信息' : 'Product information',
    '料号' : 'PN',
    '版本' : 'Drawing version',
    '打样日期' : 'Date of manufacture',
    '检验日期' : 'Inspection date',
    '送样时间' : 'Sample delivery date',
    '设计师' : 'Designer',
    '供应商' : 'Manufacturer',
    '检验人员' : 'Inspector',
    '材料' : 'Material',
    '料件名称/描述' : 'Product name / description',
    '料件状态' : 'Product status',
    'FAI 编号' : 'FAI No.',
    '产品图片' : 'Photo',
    '产品模穴信息' : 'Information for mold / cavity',
    '产品平均单重：' : 'Average weight of the product',
    '产品流道单重：' : 'Weight of the runner',
    '产品开模穴数：' : 'Cavity',
    '产品一射平均单重：' : 'one shot：',
    '产品二射平均单重：' : 'two shot：',
    '产品一射流道单重：' : 'runner weight：',
    '产品二射流道单重：' : 'runner weight：',
    '尺寸检验记录' : 'Size inspection record',
    '尺寸编号' : 'Size #',
    '模穴号' : 'Cavity #',
    '基准值' : 'Base value',
    '下限' : 'Min limit',
    '上限' : 'Max limit',
    '样品1' : 'Sample 1',
    '样品2' : 'Sample 2',
    '样品3' : 'Sample 3',
    '样品4' : 'Sample 4',
    '样品5' : 'Sample 5',
    '结果' : 'Result',
    '处理建议' : 'Suggestion',    
    '回复建议' : 'Reply',
    '试模结果' : 'Result',
    '结果' : 'Result',
    '问题点及建议总结' : 'Issue / Suggestion',
    'Issue问题点' : 'Issue',
    '问题点' : 'Issue',
    '建议' : 'Comment',
    '回馈' : 'Feedback',
    '纹理不均' : 'Uneven texture',
    '合模线错位' : 'parting line mismatch',
    '量产FAI' : 'MP FAI',
    '量产' : 'MP',
    '三次元' : 'CMM',
    '高度表' : 'Altimeter',
    '建议客人接受' : 'please accept it if possible.',
    '如不影响产功能，建议客人接受' : 'If not affect function, please accept it if possible.',
    '如不影响产品装配，建议客人接受' : 'It not affect assembly, please accept it if possible.',
    '如不影响产品装配及功能，建议客人调整公差为' : 'If it does not affect assembly and function, please adjust the tolerance to',
    '尺寸偏小' : 'dimension smaller',
    '尺寸偏大' : 'dimension bigger',
    '如不影响产品装配，建议客人调整公差为' : 'If it does not affect assembly, please adjust the size to',
    '轻微毛边，建议客人接受。' : 'Slight burr. If not affect function, please accept it if possible.',
    '轻微缩水，建议客人接受。' : 'Slight sink mark. If not affect function, please accept it if possible.',
    '模具排气不良，请模房改善模具。' : ' The mold exhaust is not good, will try to improve it.',
    '轻微毛边、错位，建议客人接受。' : 'Slight burr、mismatch.  If not affect function, please accept it if possible.',
    '轻微浮纤，建议客人接受。' : 'Surface floating fiber. If not affect function, please accept it if possible.',
    '轻微错位，建议客人接受。' : 'Slight mismatch.  If not affect function, please accept it if possible.',
    '不影响产品组装及外观，建议客人接受。' : 'It not affect assembly and appearance, please accept it if possible.',
    '刀痕' : 'cut mark',
    '有刀痕' : 'cut mark',
    '请模房改善模具。' : 'Will improve it.',
    '硬度计' : 'Durometer',
    '产品未标示穴号。' : 'The product does not indicate the cavity.',
    '此尺寸建议模房加大??mm。' : 'Plan to adjust the mold, to add ??mm material',
    '此處量測不易，新增檢具確認' : 'It’s difficult to measure this dimension, will create a gauge for checking.',
    '缺膠' : 'Lack material',
    '有台階' : 'Step',
    '頂針印': 'Ejector pin mark',
    '脱模拉伤' : 'Strain during releasing',
    '溢胶，毛边，台阶' : 'Overflow，Burr，steps',
    '上端' : 'Upper',
    '表面不平顺' : 'Surface irregularity',
    '砂眼':'sand hole',
    '流纹' : 'flow mark',
    '压伤' : 'Strain',
    '线条' : 'Line',
    '请客人更新图纸。' : 'Please update the drawing.',
    '内缩变形' : 'Internal contraction deformed'
}


folder_path = 'D:\\python\\xlsx'  # 目標資料夾
batch_replace_in_xlsx(folder_path, replacements)

# pyinstaller --onefile test003_20241113_v1.py