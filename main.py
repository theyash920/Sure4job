from flask import Flask, request, render_template, jsonify
import os
import re
import docx2txt
import PyPDF2
from collections import Counter
from difflib import SequenceMatcher
app = Flask(__name__, template_folder='.')
app.config['UPLOAD_FOLDER'] = 'uploads/'
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max

# ──────────────────────────────────────────────
# PREDEFINED SKILL LIST
# ──────────────────────────────────────────────
SKILLS_DB = [
    "Python", "Java", "JavaScript", "TypeScript", "C", "C++", "C#", "Go", "Rust",
    "Ruby", "PHP", "Swift", "Kotlin", "Scala", "R", "MATLAB", "Perl",
    "SQL", "MySQL", "PostgreSQL", "MongoDB", "SQLite", "Oracle", "Redis",
    "HTML", "CSS", "React", "Angular", "Vue", "Next.js", "Node.js", "Express",
    "Django", "Flask", "FastAPI", "Spring", "Spring Boot", ".NET",
    "Machine Learning", "Deep Learning", "NLP", "Natural Language Processing",
    "Computer Vision", "Data Analysis", "Data Science", "Data Engineering",
    "TensorFlow", "PyTorch", "Keras", "Scikit-learn", "Pandas", "NumPy",
    "AWS", "Azure", "GCP", "Google Cloud", "Docker", "Kubernetes",
    "DevOps", "CI/CD", "Jenkins", "Git", "GitHub", "GitLab",
    "Linux", "Windows", "REST API", "REST APIs", "GraphQL", "Microservices",
    "Agile", "Scrum", "JIRA", "Tableau", "Power BI", "Excel",
    "Hadoop", "Spark", "Kafka", "Airflow", "ETL",
    "Selenium", "JUnit", "Pytest", "Unit Testing",
    "Figma", "Photoshop", "Illustrator", "UI/UX", "UX Design",
    "Blockchain", "Solidity", "Web3",
    "Android", "iOS", "React Native", "Flutter",
    "Cybersecurity", "Penetration Testing", "Network Security",
    "SAP", "Salesforce", "ServiceNow",
    "Communication", "Leadership", "Team Management", "Problem Solving",
    "Project Management", "Critical Thinking", "Time Management",
]

# ──────────────────────────────────────────────
# EDUCATION KEYWORDS & SCORES
# ──────────────────────────────────────────────
EDUCATION_LEVELS = {
    "ph.d": 100, "phd": 100, "doctorate": 100, "doctor of philosophy": 100,
    "m.tech": 85, "mtech": 85, "m.s.": 85, "m.sc": 85, "msc": 85,
    "master": 85, "masters": 85, "mba": 85, "m.e.": 85, "mca": 85,
    "m.com": 85, "m.a.": 85, "post graduate": 85, "postgraduate": 85, "pg diploma": 80,
    "b.tech": 70, "btech": 70, "b.e.": 70, "b.sc": 70, "bsc": 70,
    "bachelor": 70, "bachelors": 70, "b.com": 70, "bca": 70,
    "b.a.": 70, "bba": 70, "undergraduate": 70, "b.s.": 70,
    "diploma": 50, "associate": 50, "certification": 40,
    "high school": 30, "12th": 30, "10th": 20,
}

# ──────────────────────────────────────────────
# INDIAN + GLOBAL CITY LIST FOR LOCATION MATCHING
# ──────────────────────────────────────────────
CITIES = [
    "Mumbai", "Delhi", "Bangalore", "Bengaluru", "Hyderabad", "Chennai",
    "Kolkata", "Pune", "Ahmedabad", "Jaipur", "Lucknow", "Kanpur",
    "Nagpur", "Indore", "Thane", "Bhopal", "Visakhapatnam", "Vadodara",
    "Ghaziabad", "Ludhiana", "Agra", "Nashik", "Faridabad", "Meerut",
    "Rajkot", "Varanasi", "Srinagar", "Aurangabad", "Dhanbad", "Amritsar",
    "Noida", "Gurugram", "Gurgaon", "Chandigarh", "Coimbatore", "Kochi",
    "Thiruvananthapuram", "Mysore", "Mangalore", "Patna", "Ranchi",
    "Guwahati", "Bhubaneswar", "Dehradun", "Raipur", "Jodhpur",
    "New York", "San Francisco", "London", "Berlin", "Singapore",
    "Dubai", "Toronto", "Sydney", "Tokyo", "Remote",
]

# ──────────────────────────────────────────────
# TEXT EXTRACTION
# ──────────────────────────────────────────────
def extract_text_from_pdf(file_path):
    text = ""
    try:
        with open(file_path, 'rb') as file:
            reader = PyPDF2.PdfReader(file)
            for page in reader.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception:
        pass
    return text

def extract_text_from_docx(file_path):
    try:
        return docx2txt.process(file_path)
    except Exception:
        return ""

def extract_text_from_txt(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as file:
            return file.read()
    except Exception:
        return ""

def extract_text(file_path):
    ext = file_path.lower()
    if ext.endswith('.pdf'):
        return extract_text_from_pdf(file_path)
    elif ext.endswith('.docx'):
        return extract_text_from_docx(file_path)
    elif ext.endswith('.txt'):
        return extract_text_from_txt(file_path)
    return ""

# ──────────────────────────────────────────────
# RESUME PARSING FUNCTIONS
# ──────────────────────────────────────────────
def extract_email(text):
    match = re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', text)
    return match[0] if match else "N/A"

def extract_phone(text):
    patterns = [
        r'[\+]?[\d]{1,3}[-.\s]?[\(]?[\d]{1,4}[\)]?[-.\s]?[\d]{1,4}[-.\s]?[\d]{1,9}',
        r'\b\d{10}\b',
        r'\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b',
        r'\+\d{1,3}\s?\d{4,14}',
    ]
    for pattern in patterns:
        matches = re.findall(pattern, text)
        for m in matches:
            digits = re.sub(r'\D', '', m)
            if 7 <= len(digits) <= 15:
                return m.strip()
    return "N/A"

def extract_name(text):
    """Extract name from first non-empty meaningful lines of resume."""
    lines = text.strip().split('\n')
    for line in lines[:10]:
        line = line.strip()
        if not line:
            continue
        # Skip lines that look like headers, emails, phones, or URLs
        if re.search(r'@|http|www|\d{5,}|resume|curriculum|vitae|objective|summary', line, re.I):
            continue
        # Skip lines that are too long (likely paragraphs)
        if len(line) > 60:
            continue
        # A name-like line: mostly alphabetic, 2-5 words
        words = line.split()
        if 1 <= len(words) <= 5:
            alpha_chars = sum(1 for c in line if c.isalpha() or c == ' ' or c == '.')
            if alpha_chars / max(len(line), 1) > 0.7:
                return line.title()
    return "Unknown Candidate"

def extract_skills(text):
    """Match skills from predefined database (case-insensitive)."""
    found = []
    text_lower = text.lower()
    for skill in SKILLS_DB:
        pattern = r'\b' + re.escape(skill.lower()) + r'\b'
        if re.search(pattern, text_lower):
            found.append(skill)
    return list(set(found)) if found else ["No skills detected"]

def extract_experience_years(text):
    """Extract years of experience from resume text."""
    patterns = [
        r'(\d+)\+?\s*(?:years?|yrs?)\s*(?:of)?\s*(?:experience|exp)',
        r'(?:experience|exp)\s*(?:of)?\s*(\d+)\+?\s*(?:years?|yrs?)',
        r'(\d+)\+?\s*(?:years?|yrs?)\s*(?:in|of|working)',
        r'total\s*(?:experience|exp)[:\s]*(\d+)\+?\s*(?:years?|yrs?)',
    ]
    years = []
    text_lower = text.lower()
    for p in patterns:
        matches = re.findall(p, text_lower)
        for m in matches:
            try:
                y = int(m)
                if 0 < y < 50:
                    years.append(y)
            except ValueError:
                pass

    # Try to infer from date ranges (2018-2023 = 5 years)
    date_ranges = re.findall(r'(20\d{2})\s*[-–to]+\s*(20\d{2}|present|current|now)', text_lower)
    import datetime
    current_year = datetime.datetime.now().year
    for start, end in date_ranges:
        try:
            start_yr = int(start)
            if end in ('present', 'current', 'now'):
                end_yr = current_year
            else:
                end_yr = int(end)
            diff = end_yr - start_yr
            if 0 < diff < 50:
                years.append(diff)
        except ValueError:
            pass

    if years:
        return max(years)
    return 0

def extract_education(text):
    """Extract highest education level mentioned."""
    text_lower = text.lower()
    best_score = 0
    best_label = "Not Specified"
    for keyword, score in EDUCATION_LEVELS.items():
        if keyword in text_lower and score > best_score:
            best_score = score
            best_label = keyword.upper()
    # Clean up label
    label_map = {
        "PH.D": "Ph.D", "PHD": "Ph.D", "DOCTORATE": "Ph.D",
        "M.TECH": "M.Tech", "MTECH": "M.Tech", "M.S.": "M.S.",
        "M.SC": "M.Sc", "MSC": "M.Sc", "MASTER": "Masters", "MASTERS": "Masters",
        "MBA": "MBA", "M.E.": "M.E.", "MCA": "MCA", "M.COM": "M.Com",
        "B.TECH": "B.Tech", "BTECH": "B.Tech", "B.E.": "B.E.",
        "B.SC": "B.Sc", "BSC": "B.Sc", "BACHELOR": "Bachelors", "BACHELORS": "Bachelors",
        "B.COM": "B.Com", "BCA": "BCA", "BBA": "BBA",
        "DIPLOMA": "Diploma", "ASSOCIATE": "Associate",
        "HIGH SCHOOL": "High School", "CERTIFICATION": "Certification",
    }
    best_label = label_map.get(best_label, best_label)
    return best_label, best_score

def extract_location(text):
    """Extract city/location from resume."""
    text_lower = text.lower()
    for city in CITIES:
        if re.search(r'\b' + re.escape(city.lower()) + r'\b', text_lower):
            return city
    return "Not Specified"

# ──────────────────────────────────────────────
# FULL RESUME PARSER
# ──────────────────────────────────────────────
def parse_resume(text, filename=""):
    """Parse a resume and return structured data."""
    name = extract_name(text)
    email = extract_email(text)
    phone = extract_phone(text)
    skills = extract_skills(text)
    experience = extract_experience_years(text)
    education_label, education_score = extract_education(text)
    location = extract_location(text)

    return {
        "filename": filename,
        "name": name,
        "email": email,
        "phone": phone,
        "skills": skills,
        "experience": experience,
        "education": education_label,
        "education_score": education_score,
        "location": location,
    }

# ──────────────────────────────────────────────
# RANKING ENGINE
# Weights: Skills 50%, Experience 25%, Education 10%, Location 15%
# ──────────────────────────────────────────────

# --- Skill synonym/alias map (extend as needed) ---
SKILL_ALIASES = {
    "js": "javascript", "ts": "typescript", "py": "python",
    "ml": "machine learning", "ai": "artificial intelligence",
    "k8s": "kubernetes", "tf": "tensorflow", "cv": "computer vision",
    "react.js": "react", "reactjs": "react", "node.js": "node",
    "nodejs": "node", "vue.js": "vue", "vuejs": "vue",
    "postgres": "postgresql", "mongo": "mongodb",
}

EDUCATION_WEIGHTS = {
    "phd": 100, "doctorate": 100,
    "master": 85,  "mba": 85,
    "bachelor": 70, "be": 70, "btech": 70, "bs": 70,
    "associate": 50, "diploma": 40,
    "none": 0,
}

def normalize_skill(skill: str) -> str:
    """Lowercase, strip punctuation, resolve aliases."""
    s = skill.lower().strip()
    s = re.sub(r"[.\-_/]", "", s)
    return SKILL_ALIASES.get(s, s)

def fuzzy_match(a: str, b: str, threshold: float = 0.82) -> bool:
    """True if two skill strings are fuzzy-similar above threshold."""
    return SequenceMatcher(None, a, b).ratio() >= threshold

def skill_match_score(
    candidate_skills: list[str],
    jd_required: list[str],
    jd_preferred: list[str] | None = None,
) -> tuple[float, list[str], list[str]]:
    """
    Three-tier skill matching: exact > fuzzy > alias.
    Required skills carry 70% weight, preferred 30%.
    Returns (score_0_to_100, matched_required, matched_preferred).
    """
    jd_preferred = jd_preferred or []
    c_norms = [normalize_skill(s) for s in candidate_skills if s != "No skills detected"]

    def match_list(jd_list: list[str]) -> list[str]:
        matched = []
        for jd_skill in jd_list:
            jd_n = normalize_skill(jd_skill)
            # Tier 1: exact normalized match
            if jd_n in c_norms:
                matched.append(jd_skill)
                continue
            # Tier 2: fuzzy match
            if any(fuzzy_match(jd_n, c) for c in c_norms):
                matched.append(jd_skill)
                continue
            # Tier 3: substring containment  (e.g. "aws lambda" ⊂ "aws")
            if any(jd_n in c or c in jd_n for c in c_norms):
                matched.append(jd_skill)
        return matched

    matched_req  = match_list(jd_required)
    matched_pref = match_list(jd_preferred)

    req_score  = (len(matched_req)  / len(jd_required))  * 100 if jd_required  else 100
    pref_score = (len(matched_pref) / len(jd_preferred)) * 100 if jd_preferred else 100

    # Hard gate: if candidate matches <30% of required skills, cap total at 40
    if jd_required and (len(matched_req) / len(jd_required)) < 0.30:
        combined = min(req_score * 0.70 + pref_score * 0.30, 40.0)
    else:
        combined = req_score * 0.70 + pref_score * 0.30

    # Bonus: extra skills beyond JD (up to +5 points, rewards versatility)
    extra = len(c_norms) - len(matched_req) - len(matched_pref)
    bonus = min(extra * 0.5, 5.0)

    return min(combined + bonus, 100.0), matched_req, matched_pref

def experience_score(years: float, jd_min_years: float = 0.0) -> float:
    """
    Logarithmic curve — diminishing returns after ~5 yrs.
    Penalizes under-qualified; no cliff-edge at 10.
    Score peaks ~95 around 12+ years.
    """
    import math
    if years <= 0:
        return 0.0
    raw = 28.0 * math.log1p(years)          # log1p(x) = ln(x+1)
    raw = min(raw, 95.0)

    # Under-experience penalty: ramp up from 0 → full score over [0, jd_min_years]
    if jd_min_years > 0 and years < jd_min_years:
        penalty_factor = years / jd_min_years   # 0.0 → 1.0
        raw *= penalty_factor

    return round(raw, 1)

def education_score(edu_level: str) -> float:
    """Map education label to 0–100, with partial-string fallback."""
    edu = edu_level.lower().strip()
    for key, val in EDUCATION_WEIGHTS.items():
        if key in edu:
            return float(val)
    return 30.0   # unknown → modest default, not zero

def location_score(candidate_loc: str, preferred_loc: str) -> float:
    """
    Graduated location match:
      exact city   → 100
      same region  → 65   (detected via shared tokens)
      unspecified  → 30   (don't penalise missing data heavily)
      no preference→ 50   (neutral)
      mismatch     → 10   (small non-zero; remote work is common)
    """
    if not preferred_loc:
        return 50.0
    if candidate_loc == "Not Specified":
        return 30.0

    c, p = candidate_loc.lower().strip(), preferred_loc.lower().strip()
    if c == p:
        return 100.0

    # Partial region match — share ≥1 meaningful token (city, state, country)
    c_tokens = set(re.split(r"[\s,/]+", c)) - {""}
    p_tokens = set(re.split(r"[\s,/]+", p)) - {""}
    if c_tokens & p_tokens:
        return 65.0

    return 10.0   # different location, but remote-work buffer

def calculate_score(
    candidate: dict,
    jd_required_skills: list[str],
    jd_preferred_skills: list[str] | None = None,
    preferred_location: str = "",
    jd_min_years: float = 0.0,
) -> dict:
    """
    Weighted candidate scoring.

    Weights
    -------
    Skills      50 %  (required 70 % + preferred 30 % of this bucket)
    Experience  25 %  (logarithmic, penalises under-qualified)
    Education   10 %
    Location    15 %  (graduated, not binary)
    """
    sk_score, matched_req, matched_pref = skill_match_score(
        candidate["skills"], jd_required_skills, jd_preferred_skills
    )
    exp_sc  = experience_score(candidate["experience"], jd_min_years)
    edu_sc  = education_score(candidate.get("education", ""))
    loc_sc  = location_score(candidate.get("location", "Not Specified"), preferred_location)

    total = (
        sk_score * 0.50 +
        exp_sc   * 0.25 +
        edu_sc   * 0.10 +
        loc_sc   * 0.15
    )

    return {
        "total":            round(total,   1),
        "skills_score":     round(sk_score, 1),
        "experience_score": round(exp_sc,   1),
        "education_score":  round(edu_sc,   1),
        "location_score":   round(loc_sc,   1),
        "matched_required":  matched_req,
        "matched_preferred": matched_pref,
    }

def extract_jd_skills(job_description):
    """Extract skills mentioned in the job description."""
    found = []
    jd_lower = job_description.lower()
    for skill in SKILLS_DB:
        pattern = r'\b' + re.escape(skill.lower()) + r'\b'
        if re.search(pattern, jd_lower):
            found.append(skill)
    return list(set(found))

# ──────────────────────────────────────────────
# FLASK ROUTES
# ──────────────────────────────────────────────
@app.route("/")
def matchresume():
    return render_template('matchresume.html')

@app.route('/matcher', methods=['POST'])
def matcher():
    if request.method == 'POST':
        job_description = request.form.get('job_description', '')
        preferred_location = request.form.get('preferred_location', '')
        resume_files = request.files.getlist('resumes')

        if not resume_files or not job_description.strip():
            return render_template('matchresume.html',
                                   message="Please upload resumes and enter a job description.")

        # Extract skills from JD
        jd_skills = extract_jd_skills(job_description)

        candidates = []
        for resume_file in resume_files:
            if not resume_file.filename:
                continue
            filename = os.path.join(app.config['UPLOAD_FOLDER'], resume_file.filename)
            resume_file.save(filename)
            text = extract_text(filename)
            if not text.strip():
                continue

            # Parse resume
            candidate = parse_resume(text, resume_file.filename)
            # Calculate score
            score_data = calculate_score(
                candidate=candidate,
                jd_required_skills=jd_skills,
                preferred_location=preferred_location
            )
            score_data["matched_skills"] = score_data.pop("matched_required", [])
            candidate.update(score_data)
            candidates.append(candidate)

        # Sort by total score descending
        candidates.sort(key=lambda x: x['total'], reverse=True)

        # Assign ranks
        for i, c in enumerate(candidates):
            c['rank'] = i + 1

        return render_template('matchresume.html',
                               candidates=candidates,
                               jd_skills=jd_skills,
                               job_description=job_description,
                               preferred_location=preferred_location,
                               total_parsed=len(candidates),
                               avg_score=round(sum(c['total'] for c in candidates) / max(len(candidates), 1), 1),
                               top_candidate=candidates[0]['name'] if candidates else "N/A",
                               top_score=candidates[0]['total'] if candidates else 0)

    return render_template('matchresume.html')

if __name__ == '__main__':
    if not os.path.exists(app.config['UPLOAD_FOLDER']):
        os.makedirs(app.config['UPLOAD_FOLDER'])
    app.run(debug=True, host='0.0.0.0', port=5001)
