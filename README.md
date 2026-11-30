# Sentiment Analysis Web App

A Flask application for sentiment analysis of YouTube comments, uploaded files, and product reviews. It also includes account registration/login, password reset by email, and Excel export.

## Requirements

- Python 3
- pip

## Run on Windows

Open PowerShell in this project folder and run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python app.py
```

Open <http://127.0.0.1:5000/> in your browser. The root page is the login screen; create an account at <http://127.0.0.1:5000/register>.

If PowerShell prevents virtual-environment activation, run `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` in that PowerShell window, then activate the environment again.

## Main pages

- `/register` - create an account
- `/` - log in
- `/dashboard` - dashboard
- `/index` - YouTube sentiment analysis
- `/all_file` - analyze CSV, Excel, or text files
- `/Product_sentiment` - product sentiment and Excel upload/export
- `/emotional_sentiment` - analyze a text comment

The app creates `users.xlsx`, `sentiments.xlsx`, and the `uploads/` folder as needed when run with `python app.py`.

## External service setup

The app runs without external credentials; only YouTube analysis requires a YouTube Data API key, and password-reset emails require Gmail SMTP credentials. Configure the relevant values as environment variables in the PowerShell window before starting the app:

```powershell
$env:FLASK_SECRET_KEY = "your-long-random-secret"
$env:YOUTUBE_API_KEY = "your-youtube-data-api-key"
$env:MAIL_USERNAME = "your-gmail-address"
$env:MAIL_PASSWORD = "your-gmail-app-password"
```

These values are read by `app.py` and are not stored in the repository. `.env.example` lists the variable names; the app does not load a `.env` file automatically. If credentials previously embedded in the code were shared, revoke or rotate them.

The Flask development server runs with debug mode enabled. Do not expose it directly to the internet or use it as a production server.