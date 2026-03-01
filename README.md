# 📧 Excel Reader & SMTP Email Sender

Reads insurer data from an Excel file and sends personalised login-credential emails via **Outlook / Office 365 SMTP**.

---

## 📂 Project Structure

```
Excel_Reader_SMTP/
├── send_emails.py        # Main automation script
├── insurers.xlsx         # Input data  (you provide this)
├── insurers_updated.xlsx # Output with status column (auto-generated)
├── requirements.txt
├── .env.example          # Template for environment variables
├── .env                  # Your actual credentials (git-ignored)
└── .gitignore
```

---

## 🚀 Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Create your `.env` file

Copy the example and fill in your Outlook credentials:

```bash
cp .env.example .env
```

```env
SENDER_EMAIL=you@yourcompany.com
SENDER_PASSWORD=your-app-password
```

> **Tip:** If your account uses MFA, generate an [App Password](https://support.microsoft.com/en-us/account-billing/manage-app-passwords-for-two-step-verification-d6dc8c6d-4bf7-4851-ad95-6d07799da503) in your Microsoft account settings.

### 3. Prepare `insurers.xlsx`

The Excel file must have these columns:

| insurer_name   | email            | username  | password |
| -------------- | ---------------- | --------- | -------- |
| Acme Insurance | acme@example.com | acme_user | P@ss1234 |
| Beta Corp      | beta@example.com | beta_user | S3cur3!  |

### 4. Run the script

```bash
python send_emails.py
```

After execution you will find **`insurers_updated.xlsx`** with a new `status` column (`Sent` / `Failed`).

---

## ⚙️ Configuration

| Setting     | Value                |
| ----------- | -------------------- |
| SMTP Server | `smtp.office365.com` |
| Port        | `587`                |
| Encryption  | STARTTLS             |

---

## 📦 Dependencies

| Package                     | Purpose              |
| --------------------------- | -------------------- |
| `pandas`                    | Excel I/O            |
| `openpyxl`                  | `.xlsx` engine       |
| `python-dotenv`             | Load `.env` vars     |
| `smtplib` / `ssl` / `email` | Built-in email stack |

---

## 📝 License

MIT
