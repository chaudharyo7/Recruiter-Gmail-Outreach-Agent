# Recruiter Contact Data Directory

Place your recruiter contact CSV queue in this directory before running the agent.

---

## Instructions

1. **Create your contact CSV**:
   Copy `recruiter_contacts.example.csv` to `recruiter_contacts.csv`:
   ```text
   data/recruiter_contacts.csv
   ```
   Include an `email` column header followed by one recipient email address per row.

2. **Custom Filename or Path**:
   To use a different CSV file, update `RECRUITER_CSV_FILE` in your `.env` file:
   ```bash
   RECRUITER_CSV_FILE=data/your_contacts.csv
   ```

3. **Generated Backup Directory**:
   When `EXCEL_DIRECTORY_ENABLED=true`, the agent stores deduplicated successfully sent recruiter addresses in `data/recruiter_email_backup.xlsx` (or your configured `EXCEL_DIRECTORY_FILE`).

> **Security Note:** All local data files (`*.csv`, `*.xlsx`) inside `data/` are ignored by `.gitignore` so personal recipient lists are never committed to version control. Only `README.md` and `recruiter_contacts.example.csv` are tracked.
