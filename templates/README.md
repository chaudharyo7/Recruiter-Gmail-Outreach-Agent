# Email Templates Directory

Place your local HTML outreach template in this directory.

---

## Instructions

1. **Create your local email template**:
   Copy `template.example.html` to `template.html` and customize it with your own introduction and signature:
   ```text
   templates/template.html
   ```

2. **Configure `.env`**:
   Set the template path and subject line in `.env` (email subjects are configured exclusively via `EMAIL_SUBJECT` in `.env`, not inside the HTML file):
   ```bash
   EMAIL_SUBJECT=Your Subject Line Here
   EMAIL_TEMPLATE_FILE=templates/template.html
   ```

> **Security Note:** Local templates inside `templates/` (such as `template.html`) are excluded by `.gitignore` so personal contact details and signatures are never committed to version control. Only `README.md` and `template.example.html` are tracked.
