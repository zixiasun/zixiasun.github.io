# -*- coding: utf-8 -*-
"""
CV HTML Generator
Read CV_Data.xlsx and generate index.html

Usage:
- Run: python html_generator.py
"""

import openpyxl
from datetime import datetime

def read_excel_data():
    """Read all data from Excel"""
    try:
        wb = openpyxl.load_workbook('CV_Data.xlsx', data_only=True)
        return wb
    except FileNotFoundError:
        print('Error: CV_Data.xlsx not found')
        print('Please run excel_generator.py first to create the template')
        exit(1)

def get_basic_info(wb):
    """Read basic info"""
    ws = wb['Basic Info']
    data = {}
    for row in range(4, 15):
        field = ws.cell(row=row, column=1).value
        value = ws.cell(row=row, column=2).value
        # 只处理字段名和值都不为空的情况
        if field and value and str(value).strip():
            if 'Name (Chinese)' in field:
                data['name_cn'] = value
            elif 'Name (English)' in field:
                data['name_en'] = value
            elif 'School' in field:
                data['school'] = value
            elif 'Address' in field:
                data['address'] = value
            elif 'Phone' in field:
                data['phone'] = value
            elif 'Email' in field:
                data['email'] = value
            elif 'Date of Birth' in field:
                data['birth_date'] = value
            elif 'Place of Birth' in field:
                data['birth_place'] = value
            elif 'Gender' in field:
                data['gender'] = value
            elif 'Nationality' in field:
                data['nationality'] = value
            elif 'Health' in field:
                data['health'] = value
    return data

def get_education(wb):
    """Read education"""
    ws = wb['Education']
    data = []
    for row in range(4, 20):
        start_year = ws.cell(row=row, column=1).value
        end_year = ws.cell(row=row, column=2).value
        desc = ws.cell(row=row, column=3).value
        if start_year:
            data.append({
                'start': start_year,
                'end': end_year or 'Present',
                'desc': desc or ''
            })
    return data

def get_campus(wb):
    """Read campus experience"""
    ws = wb['Campus Exp']
    data = []
    for row in range(4, 20):
        year = ws.cell(row=row, column=1).value
        title = ws.cell(row=row, column=2).value
        if year:
            data.append({
                'year': year,
                'title': title or ''
            })
    return data

def get_awards(wb):
    """Read awards"""
    ws = wb['Awards']
    data = []
    for row in range(4, 20):
        year = ws.cell(row=row, column=1).value
        name = ws.cell(row=row, column=2).value
        if year:
            data.append({
                'year': year,
                'name': name or ''
            })
    return data

def get_projects(wb):
    """Read projects"""
    ws = wb['Projects']
    data = []
    for row in range(4, 20):
        start = ws.cell(row=row, column=1).value
        if start:
            tags = ws.cell(row=row, column=5).value
            tag_list = [t.strip() for t in tags.split(',')] if tags else []
            data.append({
                'start': start,
                'end': ws.cell(row=row, column=2).value or '',
                'title': ws.cell(row=row, column=3).value or '',
                'desc': ws.cell(row=row, column=4).value or '',
                'tags': tag_list
            })
    return data

def get_internships(wb):
    """Read internships"""
    ws = wb['Internships']
    data = []
    for row in range(4, 20):
        year = ws.cell(row=row, column=1).value
        title = ws.cell(row=row, column=2).value
        org = ws.cell(row=row, column=3).value
        if year:
            data.append({
                'year': year,
                'title': title or '',
                'org': org or ''
            })
    return data

def get_volunteer(wb):
    """Read volunteer"""
    ws = wb['Volunteer']
    data = []
    for row in range(4, 30):
        year = ws.cell(row=row, column=1).value
        desc = ws.cell(row=row, column=2).value
        if year:
            data.append({
                'year': year,
                'desc': desc or ''
            })
    return data

def get_skills(wb):
    """Read skills"""
    ws = wb['Skills']
    data = []
    for row in range(4, 20):
        name = ws.cell(row=row, column=2).value
        if name:
            data.append(name)
    return data

def get_hobbies(wb):
    """Read hobbies"""
    ws = wb['Hobbies']
    data = []
    for row in range(4, 20):
        name = ws.cell(row=row, column=2).value
        if name:
            data.append(name)
    return data

def get_publications(wb):
    """Read publications"""
    ws = wb['Publications']
    data = []
    for row in range(4, 20):
        title = ws.cell(row=row, column=1).value
        if title:
            data.append({
                'title': title,
                'journal': ws.cell(row=row, column=2).value or '',
                'doi': ws.cell(row=row, column=3).value or ''
            })
    return data

def generate_html(data):
    """Generate HTML file"""
    
    award_numbers = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10']
    intern_letters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']
    hobby_icons = ['♪', '♫', '♬', '♦', '♥', '★']
    
    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{data['basic']['name_en']} - CV</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg-primary: #FAF7F0;
            --bg-secondary: #FFFFFF;
            --bg-accent: #F5F0E6;
            --text-primary: #2D3748;
            --text-secondary: #4A5568;
            --text-muted: #718096;
            --accent-color: #5A67D8;
            --accent-light: #E8EAF6;
            --border-color: #E2E8F0;
            --shadow-sm: 0 1px 3px rgba(0,0,0,0.08);
            --shadow-md: 0 4px 12px rgba(0,0,0,0.1);
            --shadow-hover: 0 8px 24px rgba(0,0,0,0.12);
            --radius: 12px;
            --radius-sm: 8px;
        }}

        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}

        html {{
            scroll-behavior: smooth;
        }}

        body {{
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background-color: var(--bg-primary);
            color: var(--text-primary);
            line-height: 1.7;
            font-size: 16px;
        }}

        .container {{
            max-width: 1000px;
            margin: 0 auto;
            padding: 40px 24px;
        }}

        .header {{
            text-align: center;
            margin-bottom: 48px;
            padding-bottom: 40px;
            border-bottom: 1px solid var(--border-color);
        }}

        .header-name {{
            font-size: 2.5rem;
            font-weight: 700;
            color: var(--text-primary);
            margin-bottom: 8px;
            letter-spacing: -0.5px;
        }}

        .header-english-name {{
            font-size: 1.1rem;
            color: var(--accent-color);
            font-weight: 500;
            margin-bottom: 20px;
        }}

        .header-info {{
            display: flex;
            flex-wrap: wrap;
            justify-content: center;
            gap: 12px 24px;
            font-size: 0.9rem;
            color: var(--text-secondary);
        }}

        .header-info-item {{
            display: flex;
            align-items: center;
            gap: 6px;
            color: var(--text-secondary);
        }}

        .header-info-item span:first-child {{
            color: var(--accent-color);
            font-weight: 600;
        }}

        .header-info-item a {{
            color: var(--text-secondary);
            text-decoration: none;
            transition: color 0.2s ease;
        }}

        .header-info-item a:hover {{
            color: var(--accent-color);
        }}

        .resume-card {{
            background: var(--bg-secondary);
            border-radius: var(--radius);
            padding: 32px;
            margin-bottom: 24px;
            box-shadow: var(--shadow-sm);
            transition: box-shadow 0.3s ease, transform 0.3s ease;
        }}

        .resume-card:hover {{
            box-shadow: var(--shadow-hover);
            transform: translateY(-2px);
        }}

        .section-title {{
            font-size: 1.25rem;
            font-weight: 600;
            color: var(--text-primary);
            margin-bottom: 20px;
            padding-bottom: 12px;
            border-bottom: 2px solid var(--accent-color);
            display: inline-block;
        }}

        .personal-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 16px;
        }}

        .personal-item {{
            display: flex;
            padding: 12px 16px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
        }}

        .personal-label {{
            font-weight: 500;
            color: var(--text-muted);
            min-width: 100px;
        }}

        .personal-value {{
            color: var(--text-primary);
        }}

        .timeline-item {{
            position: relative;
            padding-left: 24px;
            padding-bottom: 24px;
            border-left: 2px solid var(--border-color);
        }}

        .timeline-item:last-child {{
            padding-bottom: 0;
            border-left-color: transparent;
        }}

        .timeline-item::before {{
            content: '';
            position: absolute;
            left: -6px;
            top: 4px;
            width: 10px;
            height: 10px;
            background: var(--accent-color);
            border-radius: 50%;
            border: 2px solid var(--bg-secondary);
        }}

        .timeline-date {{
            font-size: 0.85rem;
            font-weight: 600;
            color: var(--accent-color);
            margin-bottom: 4px;
        }}

        .timeline-content {{
            color: var(--text-primary);
        }}

        .timeline-desc {{
            color: var(--text-secondary);
            font-size: 0.95rem;
        }}

        .experience-list {{
            list-style: none;
        }}

        .experience-list li {{
            margin-bottom: 12px;
        }}

        .experience-list li:last-child {{
            margin-bottom: 0;
        }}

        .exp-date {{
            font-size: 0.95rem;
            font-weight: 600;
            color: var(--accent-color);
            margin-right: 6px;
        }}

        .exp-title {{
            font-weight: 500;
            color: var(--text-primary);
        }}

        .awards-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
            gap: 12px;
        }}

        .award-item {{
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 14px 18px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            transition: background-color 0.2s ease;
        }}

        .award-item:hover {{
            background: var(--accent-light);
        }}

        .award-icon {{
            width: 36px;
            height: 36px;
            background: var(--accent-color);
            border-radius: 50%;
            display: flex;
            align-items: center;
            justify-content: center;
            color: white;
            font-size: 1rem;
            flex-shrink: 0;
        }}

        .award-info {{
            flex: 1;
        }}

        .award-year {{
            font-size: 0.8rem;
            font-weight: 600;
            color: var(--accent-color);
        }}

        .award-name {{
            font-weight: 500;
            color: var(--text-primary);
        }}

        .project-item {{
            margin-bottom: 24px;
            padding: 20px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            border-left: 3px solid var(--accent-color);
            transition: background-color 0.2s ease;
        }}

        .project-item:hover {{
            background: var(--accent-light);
        }}

        .project-item:last-child {{
            margin-bottom: 0;
        }}

        .project-header {{
            display: flex;
            flex-wrap: wrap;
            align-items: baseline;
            gap: 8px;
            margin-bottom: 8px;
        }}

        .project-year {{
            font-size: 0.85rem;
            font-weight: 600;
            color: var(--accent-color);
        }}

        .project-title {{
            font-weight: 600;
            color: var(--text-primary);
        }}

        .project-tags {{
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin-top: 10px;
        }}

        .project-tag {{
            font-size: 0.75rem;
            padding: 4px 10px;
            background: var(--bg-secondary);
            color: var(--text-secondary);
            border-radius: 20px;
            border: 1px solid var(--border-color);
        }}

        .intern-item {{
            display: flex;
            gap: 16px;
            padding: 16px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            margin-bottom: 12px;
            transition: background-color 0.2s ease;
        }}

        .intern-item:hover {{
            background: var(--accent-light);
        }}

        .intern-item:last-child {{
            margin-bottom: 0;
        }}

        .intern-icon {{
            width: 48px;
            height: 48px;
            background: linear-gradient(135deg, var(--accent-color), #6B7FD7);
            border-radius: var(--radius-sm);
            display: flex;
            align-items: center;
            justify-content: center;
            color: white;
            font-size: 1.2rem;
            flex-shrink: 0;
        }}

        .intern-content {{
            flex: 1;
        }}

        .intern-header {{
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: baseline;
            gap: 8px;
        }}

        .intern-title {{
            font-weight: 600;
            color: var(--text-primary);
        }}

        .intern-year {{
            font-size: 0.85rem;
            font-weight: 600;
            color: var(--accent-color);
        }}

        .intern-org {{
            color: var(--text-secondary);
            font-size: 0.95rem;
            margin-top: 0;
        }}

        .volunteer-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
            gap: 12px;
        }}

        .volunteer-item {{
            display: flex;
            align-items: flex-start;
            gap: 12px;
            padding: 14px 16px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            transition: background-color 0.2s ease;
        }}

        .volunteer-item:hover {{
            background: var(--accent-light);
        }}

        .volunteer-year {{
            font-size: 0.8rem;
            font-weight: 600;
            color: var(--accent-color);
        }}

        .volunteer-desc {{
            color: var(--text-primary);
            font-size: 0.95rem;
        }}

        .skills-grid {{
            display: flex;
            flex-wrap: wrap;
            gap: 12px;
        }}

        .skill-item {{
            padding: 12px 20px;
            background: var(--bg-accent);
            border-radius: 30px;
            font-weight: 500;
            color: var(--text-primary);
            border: 1px solid var(--border-color);
            transition: all 0.2s ease;
        }}

        .skill-item:hover {{
            background: var(--accent-color);
            color: white;
            border-color: var(--accent-color);
        }}

        .hobbies-flex {{
            display: flex;
            gap: 16px;
        }}

        .hobby-item {{
            display: flex;
            align-items: center;
            gap: 10px;
            padding: 16px 24px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            font-weight: 500;
            transition: all 0.2s ease;
        }}

        .hobby-item:hover {{
            background: var(--accent-light);
            transform: scale(1.02);
        }}

        .hobby-icon {{
            font-size: 1.2rem;
        }}

        .publication-item {{
            padding: 20px;
            background: var(--bg-accent);
            border-radius: var(--radius-sm);
            border-left: 3px solid var(--accent-color);
            transition: all 0.2s ease;
        }}

        .publication-item:hover {{
            background: var(--accent-light);
        }}

        .pub-title {{
            font-weight: 600;
            color: var(--text-primary);
            margin-bottom: 8px;
            font-size: 1.05rem;
            line-height: 1.5;
        }}

        .pub-journal {{
            color: var(--accent-color);
            font-weight: 500;
            margin-bottom: 8px;
        }}

        .pub-doi {{
            font-size: 0.9rem;
            color: var(--text-secondary);
        }}

        .pub-doi a {{
            color: var(--accent-color);
            text-decoration: none;
            transition: opacity 0.2s ease;
        }}

        .pub-doi a:hover {{
            opacity: 0.8;
            text-decoration: underline;
        }}

        .footer {{
            text-align: center;
            padding: 32px;
            color: var(--text-muted);
            font-size: 0.9rem;
        }}

        @media (max-width: 768px) {{
            .container {{
                padding: 24px 16px;
            }}

            .header-name {{
                font-size: 2rem;
            }}

            .header-info {{
                flex-direction: column;
                gap: 8px;
            }}

            .resume-card {{
                padding: 24px 20px;
            }}

            .personal-grid {{
                grid-template-columns: 1fr;
            }}

            .awards-grid,
            .volunteer-grid {{
                grid-template-columns: 1fr;
            }}

            .hobbies-flex {{
                flex-direction: column;
            }}

            .intern-header {{
                flex-direction: column;
                gap: 4px;
            }}

            .project-header {{
                flex-direction: column;
                gap: 4px;
            }}
        }}

        @media (max-width: 480px) {{
            .header-name {{
                font-size: 1.75rem;
            }}

            .section-title {{
                font-size: 1.1rem;
            }}

            .award-item {{
                padding: 12px 14px;
            }}

            .project-item {{
                padding: 16px;
            }}
        }}
    </style>
</head>
<body>
    <!-- Header -->
    <header class="header">
        <h1 class="header-name">{data['basic']['name_cn']}</h1>
        <p class="header-english-name">{data['basic']['name_en']}</p>
        <div class="header-info">
            <div class="header-info-item">
                <span>[Edu]</span>
                <span>{data['basic']['school']}</span>
            </div>
            <div class="header-info-item">
                <span>[Loc]</span>
                <span>{data['basic']['address']}</span>
            </div>
            <div class="header-info-item">
                <span>[Tel]</span>
                <span>{data['basic']['phone']}</span>
            </div>
            <div class="header-info-item">
                <span>[Email]</span>
                <a href="mailto:{data['basic']['email']}">{data['basic']['email']}</a>
            </div>
        </div>
    </header>

    <main class="container">
        <!-- Personal Data -->
        <section class="resume-card">
            <h2 class="section-title">Personal Data</h2>
            <div class="personal-grid">
'''
    
    # 只显示有值的基本信息字段
    basic_fields = [
        ('Date of Birth', 'birth_date'),
        ('Place of Birth', 'birth_place'),
        ('Sex', 'gender'),
        ('Nationality', 'nationality'),
        ('Health', 'health'),
    ]
    
    for label, key in basic_fields:
        if data['basic'].get(key):
            html += f'''                <div class="personal-item">
                    <span class="personal-label">{label}</span>
                    <span class="personal-value">{data['basic'][key]}</span>
                </div>
'''
    
    html += '''            </div>
        </section>

        <!-- Education -->
        <section class="resume-card">
            <h2 class="section-title">Education</h2>
            <div class="timeline">
'''
    
    for edu in data['education']:
        html += f'''                <div class="timeline-item">
                    <div class="timeline-date">{edu['start']} - {edu['end']}</div>
                    <div class="timeline-content">
                        <div class="timeline-desc">{edu['desc']}</div>
                    </div>
                </div>
'''
    
    html += '''            </div>
        </section>

        <!-- Campus Experiences -->
        <section class="resume-card">
            <h2 class="section-title">Campus Experiences</h2>
            <ul class="experience-list">
'''
    
    for campus in data['campus']:
        html += f'''                <li>
                    <span class="exp-date">{campus['year']}:</span>
                    <span class="exp-title">{campus['title']}</span>
                </li>
'''
    
    html += '''            </ul>
        </section>

        <!-- Honors and Awards -->
        <section class="resume-card">
            <h2 class="section-title">Honors and Awards</h2>
            <div class="awards-grid">
'''
    
    for i, award in enumerate(data['awards']):
        num = award_numbers[i] if i < len(award_numbers) else str(i + 1)
        html += f'''                <div class="award-item">
                    <div class="award-icon">{num}</div>
                    <div class="award-info">
                        <div class="award-year">{award['year']}</div>
                        <div class="award-name">{award['name']}</div>
                    </div>
                </div>
'''
    
    html += '''            </div>
        </section>

        <!-- Projects -->
        <section class="resume-card">
            <h2 class="section-title">Practical and Learning Projects</h2>
'''
    
    for proj in data['projects']:
        tags_html = ''.join([f'                    <span class="project-tag">{tag}</span>\n' for tag in proj['tags']])
        html += f'''            <div class="project-item">
                <div class="project-header">
                    <span class="project-year">{proj['start']}-{proj['end']}</span>
                    <span class="project-title">{proj['title']}</span>
                </div>
                <p style="color: var(--text-secondary); font-size: 0.95rem; line-height: 1.6;">
                    {proj['desc']}
                </p>
                <div class="project-tags">
{tags_html}                </div>
            </div>
'''
    
    html += '''        </section>

        <!-- Internship Experience -->
        <section class="resume-card">
            <h2 class="section-title">Internship Experience</h2>
'''
    
    for i, intern in enumerate(data['internships']):
        letter = intern_letters[i] if i < len(intern_letters) else '?'
        html += f'''            <div class="intern-item">
                <div class="intern-icon">{letter}</div>
                <div class="intern-content">
                    <div class="intern-header">
                        <span class="intern-title">{intern['title']}</span>
                        <span class="intern-year">{intern['year']}</span>
                    </div>
                    <p class="intern-org">{intern['org']}</p>
                </div>
            </div>
'''
    
    html += '''        </section>

        <!-- Volunteer Experience -->
        <section class="resume-card">
            <h2 class="section-title">Volunteer Experience</h2>
            <div class="volunteer-grid">
'''
    
    for vol in data['volunteer']:
        html += f'''                <div class="volunteer-item">
                    <span class="volunteer-year">{vol['year']}</span>
                    <span class="volunteer-desc">{vol['desc']}</span>
                </div>
'''
    
    html += '''            </div>
        </section>

        <!-- Skills -->
        <section class="resume-card">
            <h2 class="section-title">Skills</h2>
            <div class="skills-grid">
'''
    
    for skill in data['skills']:
        html += f'''                <div class="skill-item">{skill}</div>
'''
    
    html += '''            </div>
        </section>

        <!-- Hobbies -->
        <section class="resume-card">
            <h2 class="section-title">Hobbies</h2>
            <div class="hobbies-flex">
'''
    
    for i, hobby in enumerate(data['hobbies']):
        icon = hobby_icons[i] if i < len(hobby_icons) else '♦'
        html += f'''                <div class="hobby-item">
                    <span class="hobby-icon">{icon}</span>
                    <span>{hobby}</span>
                </div>
'''
    
    html += '''            </div>
        </section>

        <!-- Publications -->
        <section class="resume-card">
            <h2 class="section-title">Publications</h2>
'''
    
    for pub in data['publications']:
        doi_html = f'<a href="{pub["doi"]}" target="_blank" rel="noopener">{pub["doi"]}</a>' if pub['doi'] else ''
        html += f'''            <div class="publication-item">
                <h3 class="pub-title">{pub['title']}</h3>
                <p class="pub-journal">{pub['journal']}</p>
                <p class="pub-doi">DOI: {doi_html}</p>
            </div>
'''
    
    html += '''        </section>
    </main>

    <!-- Footer -->
    <footer class="footer">
        <p>Last updated: ''' + datetime.now().strftime('%B %Y') + '''</p>
    </footer>

    <script>
        document.querySelectorAll('a[href^="#"]').forEach(anchor => {
            anchor.addEventListener('click', function (e) {
                e.preventDefault();
                const target = document.querySelector(this.getAttribute('href'));
                if (target) {
                    target.scrollIntoView({
                        behavior: 'smooth',
                        block: 'start'
                    });
                }
            });
        });
    </script>
</body>
</html>'''
    
    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html)
    
    print('HTML file generated: index.html')

def main():
    print('='*60)
    print('         CV HTML Generator')
    print('='*60)
    print()
    
    print('Reading Excel data...')
    wb = read_excel_data()
    
    data = {
        'basic': get_basic_info(wb),
        'education': get_education(wb),
        'campus': get_campus(wb),
        'awards': get_awards(wb),
        'projects': get_projects(wb),
        'internships': get_internships(wb),
        'volunteer': get_volunteer(wb),
        'skills': get_skills(wb),
        'hobbies': get_hobbies(wb),
        'publications': get_publications(wb),
    }
    
    print('Generating HTML file...')
    generate_html(data)
    
    print()
    print('='*60)
    print('Done! Open index.html in browser to view')
    print('='*60)

if __name__ == '__main__':
    main()
