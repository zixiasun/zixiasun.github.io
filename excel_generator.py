# -*- coding: utf-8 -*-
"""
CV Excel Generator
Generate a structured CV data Excel file for easy editing

Usage:
1. Run this script to generate Excel template: python excel_generator.py
2. Open the generated CV_Data.xlsx with Excel
3. Edit data in each sheet
4. Save and run: python html_generator.py
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def create_cv_excel():
    """Create CV data template Excel file"""
    
    wb = openpyxl.Workbook()
    
    # Define styles
    header_font = Font(name='Arial', size=12, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='5A67D8', end_color='5A67D8', fill_type='solid')
    section_font = Font(name='Arial', size=11, bold=True, color='2D3748')
    data_font = Font(name='Arial', size=11)
    
    # Cell styles
    title_alignment = Alignment(horizontal='center', vertical='center')
    cell_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ========== Sheet 1: Basic Info ==========
    ws_basic = wb.active
    ws_basic.title = 'Basic Info'
    
    ws_basic.merge_cells('A1:B1')
    ws_basic['A1'] = 'Personal Information'
    ws_basic['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_basic['A1'].alignment = title_alignment
    
    headers = ['Field', 'Value']
    for col, header in enumerate(headers, 1):
        cell = ws_basic.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    basic_data = [
        ('Name (Chinese)', '孙子夏'),
        ('Name (English)', 'Zixia SUN'),
        ('School', 'School of Foreign Languages, Shanghai Jiao Tong University'),
        ('Address', 'No. 800, Dongchuan Road, Minhang District, Shanghai, 200240, China'),
        ('Phone', '(86) 13307133586'),
        ('Email', '1739240755@qq.com'),
        ('Date of Birth', 'August 14th, 2005'),
        ('Place of Birth', 'Wuhan, Hubei Province'),
        ('Gender', 'Female'),
        ('Nationality', 'China'),
        ('Health', 'Excellent'),
    ]
    
    for row_idx, (field, value) in enumerate(basic_data, 4):
        ws_basic.cell(row=row_idx, column=1, value=field).font = section_font
        ws_basic.cell(row=row_idx, column=1).border = border
        ws_basic.cell(row=row_idx, column=1).alignment = cell_alignment
        
        ws_basic.cell(row=row_idx, column=2, value=value).font = data_font
        ws_basic.cell(row=row_idx, column=2).border = border
        ws_basic.cell(row=row_idx, column=2).alignment = cell_alignment
    
    ws_basic.column_dimensions['A'].width = 20
    ws_basic.column_dimensions['B'].width = 60
    
    # ========== Sheet 2: Education ==========
    ws_edu = wb.create_sheet('Education')
    
    ws_edu.merge_cells('A1:C1')
    ws_edu['A1'] = 'Education (reverse chronological order)'
    ws_edu['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_edu['A1'].alignment = title_alignment
    
    headers_edu = ['Start Year', 'End Year', 'Description']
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
    
    # ========== Sheet 3: Campus Experience ==========
    ws_campus = wb.create_sheet('Campus Exp')
    
    ws_campus.merge_cells('A1:C1')
    ws_campus['A1'] = 'Campus Experience (reverse chronological order)'
    ws_campus['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_campus['A1'].alignment = title_alignment
    
    headers_campus = ['Year', 'Position', 'Description']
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
    
    # ========== Sheet 4: Awards ==========
    ws_award = wb.create_sheet('Awards')
    
    ws_award.merge_cells('A1:B1')
    ws_award['A1'] = 'Honors and Awards (reverse chronological order)'
    ws_award['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_award['A1'].alignment = title_alignment
    
    headers_award = ['Year', 'Award Name']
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
    
    # ========== Sheet 5: Projects ==========
    ws_project = wb.create_sheet('Projects')
    
    ws_project.merge_cells('A1:E1')
    ws_project['A1'] = 'Projects (reverse chronological order)'
    ws_project['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_project['A1'].alignment = title_alignment
    
    headers_project = ['Start Year', 'End Year', 'Project Title', 'Description', 'Tags (comma separated)']
    for col, header in enumerate(headers_project, 1):
        cell = ws_project.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    project_data = [
        ('2023', '2026', "Municipal College Students' Innovation and Entrepreneurship Project",
         'Research on the Learning-Promoting Mechanism of Foreign Language Teachers Classroom Discourse Based on Natural Language Processing Technical Indicators. Rated "Excellent" and shortlisted for the "Top Ten Innovation and Entrepreneurship Projects"',
         'Innovation Leader,NLP,Education Research'),
        ('2024', '2024', 'Global Challenge Program Project',
         "Innovative Practice of Multilingual Communication of China's Image in the New Era among Malaysian Groups",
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
    
    # ========== Sheet 6: Internships ==========
    ws_intern = wb.create_sheet('Internships')
    
    ws_intern.merge_cells('A1:C1')
    ws_intern['A1'] = 'Internship Experience (reverse chronological order)'
    ws_intern['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_intern['A1'].alignment = title_alignment
    
    headers_intern = ['Year', 'Position', 'Organization']
    for col, header in enumerate(headers_intern, 1):
        cell = ws_intern.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    intern_data = [
        ('2026', 'Legal Intern', 'Intern at the European Union'),
        ('2025', 'Legal Intern', "Wuhan People's Procuratorate"),
    ]
    
    for row_idx, data in enumerate(intern_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_intern.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_intern.cell(row=row_idx, column=col_idx).border = border
            ws_intern.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_intern.column_dimensions['A'].width = 12
    ws_intern.column_dimensions['B'].width = 20
    ws_intern.column_dimensions['C'].width = 40
    
    # ========== Sheet 7: Volunteer ==========
    ws_volunteer = wb.create_sheet('Volunteer')
    
    ws_volunteer.merge_cells('A1:B1')
    ws_volunteer['A1'] = 'Volunteer Experience (reverse chronological order)'
    ws_volunteer['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_volunteer['A1'].alignment = title_alignment
    
    headers_volunteer = ['Year', 'Description']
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
    
    # ========== Sheet 8: Skills ==========
    ws_skill = wb.create_sheet('Skills')
    
    ws_skill.merge_cells('A1:B1')
    ws_skill['A1'] = 'Skills and Certificates'
    ws_skill['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_skill['A1'].alignment = title_alignment
    
    headers_skill = ['No.', 'Certificate/Skill Name']
    for col, header in enumerate(headers_skill, 1):
        cell = ws_skill.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = title_alignment
        cell.border = border
    
    skill_data = [
        (1, 'College English Test (CET-4)'),
        (2, 'College English Test (CET-6)'),
        (3, 'Pruefung fuer das Germanistik-Grundstudium (PGG-4)'),
    ]
    
    for row_idx, data in enumerate(skill_data, 4):
        for col_idx, value in enumerate(data, 1):
            ws_skill.cell(row=row_idx, column=col_idx, value=value).font = data_font
            ws_skill.cell(row=row_idx, column=col_idx).border = border
            ws_skill.cell(row=row_idx, column=col_idx).alignment = cell_alignment
    
    ws_skill.column_dimensions['A'].width = 8
    ws_skill.column_dimensions['B'].width = 60
    
    # ========== Sheet 9: Hobbies ==========
    ws_hobby = wb.create_sheet('Hobbies')
    
    ws_hobby.merge_cells('A1:B1')
    ws_hobby['A1'] = 'Hobbies'
    ws_hobby['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_hobby['A1'].alignment = title_alignment
    
    headers_hobby = ['No.', 'Hobby Name']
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
    
    # ========== Sheet 10: Publications ==========
    ws_pub = wb.create_sheet('Publications')
    
    ws_pub.merge_cells('A1:C1')
    ws_pub['A1'] = 'Publications'
    ws_pub['A1'].font = Font(name='Arial', size=14, bold=True, color='5A67D8')
    ws_pub['A1'].alignment = title_alignment
    
    headers_pub = ['Title', 'Journal Info', 'DOI Link']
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
    
    # ========== Sheet 11: Instructions ==========
    ws_help = wb.create_sheet('Instructions')
    
    ws_help.column_dimensions['A'].width = 100
    
    help_content = [
        '',
        '==============================================================',
        '                    CV Excel - Instructions',
        '==============================================================',
        '',
        '【How to Use】',
        '',
        '1. Edit data: Open each sheet, fill in your CV content',
        '   - Each sheet represents a CV section',
        '   - Follow the format shown in examples',
        '',
        '2. Save file: Save Excel file (Ctrl+S)',
        '',
        '3. Generate HTML:',
        '   - Windows: Double-click "html_generator.py" or run in command line: python html_generator.py',
        '',
        '4. View result: Open index.html in browser',
        '',
        '==============================================================',
        '【Notes】',
        '',
        '- Rows 1-3 in each sheet are headers, do not modify',
        '- Year format: "2023" or "2023-Present" or "2023-2024"',
        '- To add new rows, copy existing row format',
        '- Project tags separated by commas, e.g.: Innovation,NLP,Research',
        '- Save and re-run generator to update HTML',
        '',
        '==============================================================',
        '【Sheet Description】',
        '',
        '- Basic Info: Personal basic information',
        '- Education: Academic history (reverse chronological)',
        '- Campus Exp: Student organizations/activities',
        '- Awards: Scholarships, honors',
        '- Projects: Research/entrepreneurship projects',
        '- Internships: Internship experience',
        '- Volunteer: Volunteer activities',
        '- Skills: Language certificates, skills',
        '- Hobbies: Personal hobbies',
        '- Publications: Papers published',
        '',
        '==============================================================',
    ]
    
    for row_idx, content in enumerate(help_content, 1):
        ws_help.cell(row=row_idx, column=1, value=content)
        if '=' in content or '【' in content or content.startswith('CV '):
            ws_help.cell(row=row_idx, column=1).font = Font(name='Arial', size=11, color='5A67D8')
        else:
            ws_help.cell(row=row_idx, column=1).font = Font(name='Arial', size=11)
    
    wb.save('CV_Data.xlsx')
    print('Excel template created: CV_Data.xlsx')
    print('Open with Excel to edit content')

if __name__ == '__main__':
    create_cv_excel()
