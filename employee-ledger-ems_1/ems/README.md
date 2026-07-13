# Employee Ledger — Employee Management System

A Flask web app for a college/placement project. It demonstrates two things
together: **user authentication** and **Excel (.xlsx) as a working database**.


VISIT MY PROJECT GUYS

https://employee-ledger-1.onrender.com


## Features

- Sign up / log in (passwords are hashed with Werkzeug, never stored as plain text)
- Employee records are stored in `data/employees.xlsx` — open it directly in
  Excel any time, outside the app
- Full CRUD: add, edit, delete employee records from the dashboard
- "Export .xlsx" button downloads the current Excel file
- User accounts themselves are stored in `data/users.xlsx`

## Tech stack

| Layer       | Choice                                   |
|-------------|-------------------------------------------|
| Backend     | Python, Flask                             |
| Data store  | Excel files via `openpyxl` (no SQL database) |
| Auth        | Flask session + Werkzeug password hashing |
| Email       | (feature removed)                         |
| Frontend    | Server-rendered HTML/CSS (Jinja2 templates) |

## Project structure

```
ems/
├── app.py                 # routes, Excel read/write helpers, auth
├── (no mailer module)      # email notification feature removed
├── requirements.txt
├── .env.example             # copy to .env and fill in your values
├── data/
│   ├── users.xlsx           # created automatically on first run
│   └── employees.xlsx       # created automatically, seeded with sample rows
├── templates/               # login, signup, dashboard, employee form
└── static/style.css
```

## Setup

1. **Create a virtual environment and install dependencies**
   ```bash
   cd ems
   python3 -m venv venv
   source venv/bin/activate      # Windows: venv\Scripts\activate
   pip install -r requirements.txt
   ```

2. **Create your `.env` file**
  ```bash
  cp .env.example .env
  ```
  Open `.env` and set:
  - `SECRET_KEY` — any random string

3. **Run the app**
   ```bash
   python app.py
   ```
   Open `http://127.0.0.1:5000` in your browser.

4. **Try it**: Sign up and log in to verify the application behavior.

If you skip step 2, the app still works fully.

## How the pieces fit together (useful for your viva/interview)

- **Why Excel instead of a database?** It keeps the data store transparent
  and human-readable — anyone can open `employees.xlsx` directly — and
  demonstrates file I/O (`openpyxl`) instead of hiding it behind an ORM.
  Each "table" (users, employees) is just a sheet with a header row.
- **Why hash passwords?** So that even someone who opens `users.xlsx`
  directly can't read the actual passwords — `generate_password_hash` /
  `check_password_hash` from Werkzeug.

## Notes

- This uses the Flask **development server** — fine for a project demo, not
  for production deployment.
- `data/*.xlsx` and `.env` are gitignored; don't commit real credentials.
