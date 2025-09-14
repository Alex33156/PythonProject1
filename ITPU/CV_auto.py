import os
import re
import pandas as pd
import docx
import pdfplumber
import spacy

# Инициализация модели spaCy
nlp = spacy.load("en_core_web_sm")


def extract_text_from_pdf(pdf_path):
    """Извлекает текст из PDF файла"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = ''
            for page in pdf.pages:
                text += page.extract_text() + '\n'
        return text
    except Exception as e:
        print(f"Error reading {pdf_path}: {e}")
        return ''


def extract_text_from_docx(docx_path):
    """Извлекает текст из DOCX файла"""
    try:
        doc = docx.Document(docx_path)
        return '\n'.join([p.text for p in doc.paragraphs])
    except Exception as e:
        print(f"Error reading {docx_path}: {e}")
        return ''


def extract_email(text):
    """Извлекает Email из текста"""
    match = re.search(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', text)
    return match.group(0) if match else None


def extract_name(text):
    """Попытка извлечь имя (используем spaCy)"""
    doc = nlp(text)
    for ent in doc.ents:
        if ent.label_ == "PERSON":
            return ent.text
    return None


def extract_education(text):
    """Ищем строки, связанные с образованием"""
    keywords = ['Bachelor', 'Master', 'PhD', 'University', 'School', 'Degree']
    for line in text.split('\n'):
        if any(keyword in line for keyword in keywords):
            return line
    return None


def extract_last_job(text):
    """Извлечение реального места работы"""
    keywords = ['Company', 'Employer', 'Worked at', 'Work experience', 'Freelance Projects']
    for line in text.split('\n'):
        if any(keyword in line for keyword in keywords):
            return line
    return 'No job found'


def extract_hard_skills(text):
    """Извлечение всех упомянутых хард-скиллов"""
    skills = [
        'Python', 'Excel', 'SQL', 'Java', 'C++', 'JavaScript',
        'Machine Learning', 'Data Analysis', 'Statistics', 'AWS',
        'Docker', 'Linux', 'Tableau', 'Power BI', 'R', 'HTML', 'CSS'
    ]
    found_skills = [skill for skill in skills if skill.lower() in text.lower()]
    return ', '.join(found_skills) if found_skills else 'No skills found'


def extract_languages(text):
    """Извлекает указанные языки и их уровни"""
    # Список языков для поиска
    languages = [
        'English', 'German', 'French', 'Spanish', 'Russian', 'Uzbek',
        'Italian', 'Chinese', 'Japanese', 'Korean', 'Arabic', 'Portuguese'
    ]

    # Распространённые описания уровней владения языком
    levels = [
        'Native', 'Fluent', 'Intermediate', 'Upper-Intermediate',
        'Beginner', 'Proficient', 'Advanced', 'Basic', 'Elementary'
        'A1', 'A2', 'B1', 'B2', 'C1', 'C2'
    ]

    results = []  # Сохраняем найденные языки и уровни

    for line in text.split('\n'):
        # Удаляем лишние пробелы перед обработкой строки
        line = line.strip()

        # Ищем сочетания языка и уровня
        for language in languages:
            for level in levels:
                # Проверяем разные форматы — с двоеточием, тире и пробелом
                if f"{language} {level}" in line or f"{level} {language}" in line:
                    results.append(f"{language} ({level})")
                elif f"{language}: {level}" in line or f"{language} - {level}" in line:
                    results.append(f"{language} ({level})")

        # Проверяем, что язык указан сам по себе
        for language in languages:
            if language in line and not any(level in line for level in levels):
                results.append(f"{language} (No level specified)")

    # Возвращаем найденные результаты или сообщение об отсутствии
    return ', '.join(results) if results else 'No languages found'


def extract_data_from_resume(file_path):
    """Обработка одного резюме"""
    text = ''
    if file_path.endswith('.pdf'):
        text = extract_text_from_pdf(file_path)
    elif file_path.endswith('.docx'):
        text = extract_text_from_docx(file_path)
    else:
        print(f"Unsupported file format: {file_path}")
        return None

    return {
        'Name': extract_name(text),
        'Email': extract_email(text),
        'Education': extract_education(text),
        'Last Job': extract_last_job(text),
        'Hard Skills': extract_hard_skills(text),
        'Languages': extract_languages(text),  # Добавляем языки
    }


def process_resumes(folder_path):
    """Обработка всех резюме в папке"""
    data = []
    for filename in os.listdir(folder_path):
        if filename.endswith('.pdf') or filename.endswith('.docx'):
            file_path = os.path.join(folder_path, filename)
            print(f"Processing {file_path}")
            data.append(extract_data_from_resume(file_path))
    return data


def save_to_excel(data, output_path):
    """Сохранение данных в Excel"""
    df = pd.DataFrame(data)
    df.to_excel(output_path, index=False)
    print(f"Data saved to {output_path}")


if __name__ == "__main__":
    folder_path = 'C:/Users/aleksandr_chivanov/Desktop/CV'  # Путь к папке с резюме
    output_path = 'C:/Users/aleksandr_chivanov/Desktop/CV/output.xlsx'  # Имя файла результата

    # Обработка
    resume_data = process_resumes(folder_path)
    save_to_excel(resume_data, output_path)