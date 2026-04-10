# -*- coding: utf-8 -*-
"""
CV 数据 Excel 模板生成器
用于生成结构化的简历数据 Excel 文件，方便用户编辑后自动生成 HTML

使用方法：
1. 双击运行此脚本生成 Excel 模板
2. 用 Excel 打开生成的 CV_Data.xlsx
3. 编辑各个 sheet 中的数据
4. 保存后双击 run_generator.py 或在命令行运行 python run_generator.py
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def create_cv_excel():
    """创建 CV 数据模板 Excel 文件"""
    
    wb = openpyxl.Workbook()
    
    # 设置中文字体支持
    font_arial = Font(name='Arial')
    font_chinese = Font(name='微软雅黑', size=11)
    
    # 定义样式
    header_font = Font(name='Arial', size=12, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='5A67D8', end_color='5A67D8', fill_type='solid')
    section_font = Font(name='Arial', size=11, bold=True, color='2D3748')
    data_font = Font(name='Arial', size=11)
    
    # 标题行样式
    title_alignment = Alignment(horizontal='center', vertical='center')
    cell_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ========== Sheet 1: 基本信息 ==========
    ws_basic = wb.active
    ws_basic.title = '基本信息'
    
    # 标题
    ws_basic.merge_cells('A1:B1')
    ws_basic['A1'] = '个人信息'
    ws_basic['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_basic['A1'].alignment = title_alignment
    
    # 列标题
    headers = ['字段名', '内容']
    for col, header in enumerate(headers, 1):
        cell = ws_basic.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    # 基本信息数据
    basic_data = [
        ('姓名 (中文)', '孙子夏'),
        ('姓名 (英文)', 'Zixia SUN'),
        ('学校', 'School of Foreign Languages, Shanghai Jiao Tong University'),
        ('地址', 'No. 800, Dongchuan Road, Minhang District, Shanghai, 200240, China'),
        ('电话', '(86) 13307133586'),
        ('邮箱', '1739240755@qq.com'),
        ('出生日期', 'August 14th, 2005'),
        ('出生地', 'Wuhan, Hubei Province'),
        ('性别', 'Female'),
        ('国籍', 'China'),
        ('健康状况', 'Excellent'),
    ]
    
    for row_idx, (field, value) in enumerate(basic_data, 4):
        ws_basic.cell(row=row_idx, column=1, value=field).font = section_font
        ws_basic.cell(row=row_idx, column=1).border = border
        ws_basic.cell(row=row_idx, column=1).alignment = cell_alignment
        
        ws_basic.cell(row=row_idx, column=2, value=value).font = data_font
        ws_basic.cell(row=row_idx, column=2).border = border
        ws_basic.cell(row=row_idx, column=2).alignment = cell_alignment
    
    # 设置列宽
    ws_basic.column_dimensions['A'].width = 20
    ws_basic.column_dimensions['B'].width = 60
    
    # ========== Sheet 2: 教育经历 ==========
    ws_edu = wb.create_sheet('教育经历')
    
    ws_edu.merge_cells('A1:C1')
    ws_edu['A1'] = '教育经历（按时间倒序填写）'
    ws_edu['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_edu['A1'].alignment = title_alignment
    
    headers_edu = ['开始年份', '结束年份', '描述']
    for col, header in enumerate(headers_edu, 1):
        cell = ws_edu.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    edu_data = [
        ('2023', 'Present', 'Major in German and Minor in Law, School of Foreign Languages, Shanghai Jiao Tong University, Shanghai'),
        ('2020', '2023', 'Wuhan Foreign Languages High School, Wuhan'),
    ]
    
    for row_idx, data in enumerate(edu_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_edu.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_edu.cell(row=row_idx, column=col_idx).border = border
            ws_edu.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_edu.column_dimensions['A'].width = 12
    ws_edu.column_dimensions['B'].width = 12
    ws_edu.column_dimensions['C'].width = 70
    
    # ========== Sheet 3: 校园经历 ==========
    ws_campus = wb.create_sheet('校园经历')
    
    ws_campus.merge_cells('A1:C1')
    ws_campus['A1'] = '校园经历（按时间倒序填写）'
    ws_campus['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_campus['A1'].alignment = title_alignment
    
    headers_campus = ['年份', '职位/身份', '描述']
    for col, header in enumerate(headers_campus, 1):
        cell = ws_campus.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    campus_data = [
        ('2023-2024', 'Secretary of the Youth League Branch', ''),
        ('2023', 'Military Training Squad Leader', ''),
    ]
    
    for row_idx, data in enumerate(campus_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_campus.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_campus.cell(row=row_idx, column=col_idx).border = border
            ws_campus.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_campus.column_dimensions['A'].width = 15
    ws_campus.column_dimensions['B'].width = 40
    ws_campus.column_dimensions['C'].width = 40
    
    # ========== Sheet 4: 荣誉奖项 ==========
    ws_award = wb.create_sheet('荣誉奖项')
    
    ws_award.merge_cells('A1:B1')
    ws_award['A1'] = '荣誉奖项（按时间倒序填写）'
    ws_award['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_award['A1'].alignment = title_alignment
    
    headers_award = ['年份', '奖项名称']
    for col, header in enumerate(headers_award, 1):
        cell = ws_award.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    award_data = [
        ('2025', 'Outstanding College Student Scholarship'),
        ('2024', 'Merit Student'),
        ('2024', 'Outstanding College Student Scholarship'),
        ('2024', 'Outstanding League Member'),
    ]
    
    for row_idx, data in enumerate(award_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_award.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_award.cell(row=row_idx, column=col_idx).border = border
            ws_award.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_award.column_dimensions['A'].width = 12
    ws_award.column_dimensions['B'].width = 50
    
    # ========== Sheet 5: 项目经历 ==========
    ws_project = wb.create_sheet('项目经历')
    
    ws_project.merge_cells('A1:E1')
    ws_project['A1'] = '项目经历（按时间倒序填写）'
    ws_project['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_project['A1'].alignment = title_alignment
    
    headers_project = ['开始年份', '结束年份', '项目名称', '项目描述', '标签（用逗号分隔）']
    for col, header in enumerate(headers_project, 1):
        cell = ws_project.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    project_data = [
        ('2023', '2026', 'Municipal College Students\' Innovation and Entrepreneurship Project',
         'Research on the Learning-Promoting Mechanism of Foreign Language Teachers\' Classroom Discourse Based on Natural Language Processing Technical Indicators\nRated "Excellent" and shortlisted for the "Top Ten Innovation and Entrepreneurship Projects"',
         'Innovation Leader,NLP,Education Research'),
        ('2024', '2024', 'Global Challenge Program Project',
         'Innovative Practice of Multilingual Communication of China\'s Image in the New Era among Malaysian Groups',
         'Global Challenge,Cross-cultural Communication'),
        ('2025', '2025', 'Summer Program in Business Law',
         'Solvay Business School of Economics and Management',
         'Business Law,International Program'),
    ]
    
    for row_idx, data in enumerate(project_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_project.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_project.cell(row=row_idx, column=col_idx).border = border
            ws_project.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_project.column_dimensions['A'].width = 12
    ws_project.column_dimensions['B'].width = 12
    ws_project.column_dimensions['C'].width = 40
    ws_project.column_dimensions['D'].width = 60
    ws_project.column_dimensions['E'].width = 40
    
    # ========== Sheet 6: 实习经历 ==========
    ws_intern = wb.create_sheet('实习经历')
    
    ws_intern.merge_cells('A1:C1')
    ws_intern['A1'] = '实习经历（按时间倒序填写）'
    ws_intern['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_intern['A1'].alignment = title_alignment
    
    headers_intern = ['年份', '职位', '机构/地点']
    for col, header in enumerate(headers_intern, 1):
        cell = ws_intern.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    intern_data = [
        ('2026', 'Legal Intern', 'Intern at the European Union'),
        ('2025', 'Legal Intern', 'Wuhan People\'s Procuratorate'),
    ]
    
    for row_idx, data in enumerate(intern_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_intern.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_intern.cell(row=row_idx, column=col_idx).border = border
            ws_intern.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_intern.column_dimensions['A'].width = 12
    ws_intern.column_dimensions['B'].width = 20
    ws_intern.column_dimensions['C'].width = 40
    
    # ========== Sheet 7: 志愿服务 ==========
    ws_volunteer = wb.create_sheet('志愿服务')
    
    ws_volunteer.merge_cells('A1:B1')
    ws_volunteer['A1'] = '志愿服务经历（按时间倒序填写）'
    ws_volunteer['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_volunteer['A1'].alignment = title_alignment
    
    headers_volunteer = ['年份', '志愿活动描述']
    for col, header in enumerate(headers_volunteer, 1):
        cell = ws_volunteer.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    volunteer_data = [
        ('2025', 'Volunteer, Shanghai Full Marathon'),
        ('2024', 'Volunteer, The 2nd International Conference on Data Science and Second Language Research'),
        ('2024', 'Volunteer, China International Innovation Competition for College Students'),
        ('2024', 'Volunteer, Shanghai Jiao Tong University Sports Meeting'),
        ('2024', 'Volunteer, Shanghai Half Marathon'),
        ('2024', 'Volunteer for Ice-breaking and Snow-sweeping Activity, Communist Youth League of Hongshan District, Wuhan'),
        ('2023', 'Orientation Volunteer, Shanghai Jiao Tong University'),
    ]
    
    for row_idx, data in enumerate(volunteer_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_volunteer.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_volunteer.cell(row=row_idx, column=col_idx).border = border
            ws_volunteer.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_volunteer.column_dimensions['A'].width = 12
    ws_volunteer.column_dimensions['B'].width = 80
    
    # ========== Sheet 8: 技能证书 ==========
    ws_skill = wb.create_sheet('技能证书')
    
    ws_skill.merge_cells('A1:B1')
    ws_skill['A1'] = '技能与证书'
    ws_skill['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_skill['A1'].alignment = title_alignment
    
    headers_skill = ['序号', '证书/技能名称']
    for col, header in enumerate(headers_skill, 1):
        cell = ws_skill.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    skill_data = [
        (1, 'College English Test (CET-4)'),
        (2, 'College English Test (CET-6)'),
        (3, 'Prüfung für das Germanistik-Grundstudium (PGG-4)'),
    ]
    
    for row_idx, data in enumerate(skill_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_skill.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_skill.cell(row=row_idx, column=col_idx).border = border
            ws_skill.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_skill.column_dimensions['A'].width = 8
    ws_skill.column_dimensions['B'].width = 60
    
    # ========== Sheet 9: 兴趣爱好 ==========
    ws_hobby = wb.create_sheet('兴趣爱好')
    
    ws_hobby.merge_cells('A1:B1')
    ws_hobby['A1'] = '兴趣爱好'
    ws_hobby['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_hobby['A1'].alignment = title_alignment
    
    headers_hobby = ['序号', '爱好名称']
    for col, header in enumerate(headers_hobby, 1):
        cell = ws_hobby.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    hobby_data = [
        (1, 'Dancing'),
        (2, 'Music'),
    ]
    
    for row_idx, data in enumerate(hobby_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_hobby.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_hobby.cell(row=row_idx, column=col_idx).border = border
            ws_hobby.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_hobby.column_dimensions['A'].width = 8
    ws_hobby.column_dimensions['B'].width = 30
    
    # ========== Sheet 10: 学术成果 ==========
    ws_pub = wb.create_sheet('学术成果')
    
    ws_pub.merge_cells('A1:C1')
    ws_pub['A1'] = '发表论文/出版物'
    ws_pub['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_pub['A1'].alignment = title_alignment
    
    headers_pub = ['论文标题', '期刊信息', 'DOI链接']
    for col, header in enumerate(headers_pub, 1):
        cell = ws_pub.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    pub_data = [
        ('Review of Daoist Ethics: Its Traditional Form and Contemporary Interpretation',
         'Dao: A Journal of Comparative Philosophy 23 (4):707-713 (2024)',
         'https://doi.org/10.1007/s11712-024-09966-3'),
    ]
    
    for row_idx, data in enumerate(pub_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_pub.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_pub.cell(row=row_idx, column=col_idx).border = border
            ws_pub.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_pub.column_dimensions['A'].width = 60
    ws_pub.column_dimensions['B'].width = 50
    ws_pub.column_dimensions['C'].width = 50
    
    # ========== Sheet 11: 使用说明 ==========
    ws_help = wb.create_sheet('使用说明')
    
    ws_help.column_dimensions['A'].width = 100
    
    help_content = [
        '',
        '═══════════════════════════════════════════════════════════════════════════════════',
        '                              CV 数据 Excel 使用说明                                      ',
        '═══════════════════════════════════════════════════════════════════════════════════',
        '',
        '【使用步骤】',
        '',
        '1. 编辑数据：打开各个 Sheet，按照表格格式填写或修改你的简历内容',
        '   - 每个 Sheet 代表一个简历模块',
        '   - 请按照示例格式填写',
        '',
        '2. 保存文件：保存 Excel 文件（Ctrl+S）',
        '',
        '3. 生成 HTML：',
        '   - Windows: 双击运行 "生成HTML.py" 文件',
        '   - 或在命令行运行: python 生成HTML.py',
        '',
        '4. 打开查看：用浏览器打开生成的 index.html 文件查看效果',
        '',
        '═══════════════════════════════════════════════════════════════════════════════════',
        '【注意事项】',
        '',
        '- 每个 Sheet 的第1-3行是表头格式，请勿修改',
        '- 年份格式：如 "2023" 或 "2023-Present" 或 "2023-2024"',
        '- 如需添加新行，请复制现有行的格式',
        '- 项目标签用英文逗号分隔，如: Innovation,NLP,Research',
        '- 保存后重新运行生成器即可更新 HTML',
        '',
        '═══════════════════════════════════════════════════════════════════════════════════',
        '【Sheet 说明】',
        '',
        '- 基本信息: 个人基本信息',
        '- 教育经历: 按时间倒序填写',
        '- 校园经历: 学生组织/活动经历',
        '- 荣誉奖项: 奖学金、荣誉称号等',
        '- 项目经历: 科研/创业项目',
        '- 实习经历: 实习工作经验',
        '- 志愿服务: 志愿活动',
        '- 技能证书: 语言证书、技能证书',
        '- 兴趣爱好: 个人爱好',
        '- 学术成果: 论文发表',
        '',
        '═══════════════════════════════════════════════════════════════════════════════════',
    ]
    
    for row_idx, content in enumerate(help_content, 1):
        ws_help.cell(row=row_idx, column=1, value=content)
        if '═' in content or '【' in content:
            ws_help.cell(row=row_idx, column=1).font = Font(name='Arial', size=11, color='5A67D8')
        else:
            ws_help.cell(row=row_idx, column=1).font = Font(name='微软雅黑', size=11)
    
    # 保存文件
    wb.save('CV_Data.xlsx')
    print('✓ Excel 模板文件已生成: CV_Data.xlsx')
    print('  请用 Excel 打开并编辑内容')

if __name__ == '__main__':
    create_cv_excel()
