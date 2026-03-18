# AI Resume Ranking & Parsing System

## Sure4Job — Technical Assignment

An AI-powered resume analysis system that parses, scores, and ranks candidates based on how well they match a given job description. No external APIs used.

---

## Features

- **Resume Parsing** — Extracts Name, Email, Phone, Skills, Experience, Education, Location from PDF/DOCX/TXT resumes
- **Skill Extraction** — 80+ predefined technical & soft skills matched via regex
- **Job Description Matching** — Compares extracted skills against JD requirements
- **Weighted Ranking Engine** — Scores candidates using:

  | Factor | Weight |
  |---|---|
  | Skills Match | 50% |
  | Experience | 25% |
  | Education | 10% |
  | Location | 15% |

- **Candidate Dashboard** — Dark-themed responsive UI showing ranked candidates with score bars, skill tags, and summary statistics
- **Batch Processing** — Handles 50–100+ resumes per batch

---

## Tech Stack

- **Backend:** Python, Flask
- **Parsing:** PyPDF2, docx2txt, regex
- **Scoring:** Custom weighted algorithm (no ML APIs)
- **Frontend:** HTML5, CSS3, JavaScript (Jinja2 templates)

---

## Setup Instructions

### Prerequisites
- Python 3.8+
- pip

### Installation

```bash
pip install -r requirements.txt
```

### Running the Application

```bash
python main.py
```

Open your browser and navigate to: **http://127.0.0.1:5000**

---

## How to Use

1. Enter a **Job Description** in the text area (e.g., "Looking for a Python Developer with Django, SQL, AWS experience")
2. Optionally enter a **Preferred Location** (e.g., "Bangalore")
3. Upload **multiple resumes** (PDF, DOCX, or TXT format)
4. Click **Analyze Resumes**
5. View the ranked candidate dashboard with scores and skills

---

## Scoring Algorithm

The ranking engine calculates a 0–100 score for each candidate:

1. **Skills Match (50%)** — `(matched_skills / required_skills) × 100`
2. **Experience (25%)** — `min(years / 10, 1.0) × 100` (capped at 10 years)
3. **Education (10%)** — Ph.D=100, Masters=85, Bachelors=70, Diploma=50
4. **Location (15%)** — Exact city match=100, No match=0, No preference=50

Final Score = Σ (component × weight)

---

## Project Structure

```
Sure4job/
├── main.py              # Flask backend with parsing & ranking engine
├── matchresume.html     # Frontend dashboard template
├── requirements.txt     # Python dependencies
├── README.md            # This file
└── uploads/             # Uploaded resume storage
```

---

## Screenshots

After running the application:
- Upload 5+ resumes and enter a job description
- The dashboard displays candidates ranked by score
- Each row shows: Rank, Name, Skills (matched in green), Experience, Education, Location, Score

---

*Built for Sure4Job Technical Assignment — No external APIs used*
