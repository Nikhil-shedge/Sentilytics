from flask import Flask, render_template, request, redirect, url_for, flash, session
from googleapiclient.errors import HttpError
from flask_mail import Mail, Message
from flask_login import login_user, logout_user, LoginManager, UserMixin
from datetime import timedelta
from itsdangerous import URLSafeTimedSerializer, SignatureExpired
from werkzeug.security import generate_password_hash, check_password_hash
from googleapiclient.discovery import build
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
from werkzeug.utils import secure_filename
from io import BytesIO
from flask import send_file  
import openpyxl
import pandas as pd
import os

app = Flask(__name__, static_folder='static')

# Configuration
app.secret_key = os.environ.get('FLASK_SECRET_KEY') or os.urandom(32)
app.config['MAIL_SERVER'] = 'smtp.gmail.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USERNAME'] = os.environ.get('MAIL_USERNAME', '')
app.config['MAIL_PASSWORD'] = os.environ.get('MAIL_PASSWORD', '')
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USE_SSL'] = False

mail = Mail(app)

# Serializer for token generation
s = URLSafeTimedSerializer(app.secret_key)

EXCEL_FILE = 'users.xlsx'
def initialize_excel():
    try:
        pd.read_excel(EXCEL_FILE)
    except FileNotFoundError:
        df = pd.DataFrame(columns=['Username', 'Email', 'Password'])
        df.to_excel(EXCEL_FILE, index=False)

UPLOAD_FOLDER = 'uploads'
DATABASE_FILE = 'sentiments.xlsx'

# Ensure folders and database file exist
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)
if not os.path.exists(DATABASE_FILE):
    # Create an empty Excel file with headers
    pd.DataFrame(columns=['Username', 'Product', 'Comment']).to_excel(DATABASE_FILE, index=False)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

# Home route for Product Sentiment page
@app.route('/Product_sentiment')
def product_sentiment():
    return render_template('product.html')

# Handle Excel file upload for sentiment analysis
@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        flash('No file part')
        return redirect(request.url)

    file = request.files['file']
    if file.filename == '':
        flash('No selected file')
        return redirect(request.url)

    filename = secure_filename(file.filename)
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(file_path)

    # Load and analyze Excel data
    df = pd.read_excel(file_path)
    sentiments = analyze_sentiment(df)
    os.remove(file_path)  # Remove file after processing
    return render_template('results.html', sentiments=sentiments)

# Function to analyze sentiment
def analyze_sentiment(dataframe):
    analyzer = SentimentIntensityAnalyzer()
    sentiments = []

    for _, row in dataframe.iterrows():
        combined_text = ' '.join(row.astype(str).values)
        sentiment_score = analyzer.polarity_scores(combined_text)
        if sentiment_score['compound'] >= 0.05:
            sentiment = 'Positive'
        elif -0.05 < sentiment_score['compound'] < 0.05:
            sentiment = 'Neutral'
        else:
            sentiment = 'Negative'
        sentiments.append({'text': combined_text, 'sentiment': sentiment})

    return sentiments

# Save data to the Excel database
@app.route('/save', methods=['POST'])
def save_data():
    username = request.form['username']
    product = request.form['product']
    comment = request.form['comment']

    if not username or not product or not comment:
        flash('All fields are required!')
        return redirect('Product_sentiment')

    # Load the existing data
    df = pd.read_excel(DATABASE_FILE)

    # Append the new data
    new_entry = pd.DataFrame({'Username': [username], 'Product': [product], 'Comment': [comment]})
    df = pd.concat([df, new_entry], ignore_index=True)

    # Save back to Excel
    df.to_excel(DATABASE_FILE, index=False)
    flash('Data saved successfully!')
    return redirect('Product_sentiment')

# Export data to Excel
@app.route('/export', methods=['GET'])
def export_data():
    if not os.path.exists(DATABASE_FILE):
        flash('No data to export!')
        return redirect('Product_sentiment')

    # Read the data
    df = pd.read_excel(DATABASE_FILE)

    # Create an in-memory Excel file
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    output.seek(0)

    # Send the file to the client
    return send_file(output, as_attachment=True, download_name='SentimentData.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# Routes
@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        email = request.form['email']
        hashed_password = generate_password_hash(password)

        df = pd.read_excel(EXCEL_FILE)
        if username in df['Username'].values or email in df['Email'].values:
            flash("Username or Email already exists!", "error")
            return redirect(url_for('register'))

        new_user_df = pd.DataFrame([{'Username': username, 'Email': email, 'Password': hashed_password}])
        df = pd.concat([df, new_user_df], ignore_index=True)
        df.to_excel(EXCEL_FILE, index=False)
        flash("Registration successful!", "success")
        return redirect(url_for('login'))
    return render_template('register.html')

def authenticate_user(email, password):
    df = pd.read_excel(EXCEL_FILE)
    user = df[df['Email'] == email]
    if not user.empty and check_password_hash(user.iloc[0]['Password'], password):
        return user.iloc[0]
    return None


@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form['email']
        password = request.form['password']
        user = authenticate_user(email, password)
        if user is not None:
            flash("Login successful!", "success")
            return redirect(url_for('dashboard'))
        else:
            flash("Invalid email or password", "danger")
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    flash("You have been logged out.", "info")
    return redirect(url_for('login'))

@app.route('/dashboard')
def dashboard():
    return render_template('dashboard.html')

# Initialize YouTube API client
youtube_api_key = os.environ.get('YOUTUBE_API_KEY')
youtube = build('youtube', 'v3', developerKey=youtube_api_key) if youtube_api_key else None
analyzer = SentimentIntensityAnalyzer()

@app.route('/forgot_password', methods=['GET', 'POST'])
def forgot_password():
    if request.method == 'POST':
        if not app.config['MAIL_USERNAME'] or not app.config['MAIL_PASSWORD']:
            flash("Password reset email is not configured. Set MAIL_USERNAME and MAIL_PASSWORD.", "error")
            return redirect(url_for('forgot_password'))

        email = request.form['email']
        df = pd.read_excel(EXCEL_FILE)
        user = df[df['Email'] == email]
        if user.empty:
            flash("Email not found!", "error")
            return redirect(url_for('forgot_password'))

        token = s.dumps(email, salt='email-reset')
        msg = Message('Password Reset Request', sender=app.config['MAIL_USERNAME'], recipients=[email])
        reset_link = url_for('reset_password', token=token, _external=True)
        msg.body = f'Click the link to reset your password: {reset_link}'
        mail.send(msg)
        flash('Password reset link has been sent to your email.', 'success')
        return redirect(url_for('login'))
    return render_template('forgot_password.html')

@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    try:
        email = s.loads(token, salt='email-reset', max_age=1800)
    except SignatureExpired:
        flash('The password reset link has expired.', 'error')
        return redirect(url_for('forgot_password'))

    if request.method == 'POST':
        new_password = request.form['password']
        hashed_password = generate_password_hash(new_password)
        df = pd.read_excel(EXCEL_FILE)
        df.loc[df['Email'] == email, 'Password'] = hashed_password
        df.to_excel(EXCEL_FILE, index=False)
        flash('Password has been reset successfully!', 'success')
        return redirect(url_for('login'))
    return render_template('reset_password.html')

@app.route('/index', methods=['GET', 'POST'])
def index():
    return render_template('index.html')

@app.route('/youtube_sentiment', methods=['POST'])
def youtube_sentiment():
    video_id = request.form['videoId']
    error_message = None

    if youtube is None:
        error_message = "YouTube analysis is unavailable. Set the YOUTUBE_API_KEY environment variable to enable it."
        return render_template('index.html', error_message=error_message)

    try:
        comments = get_youtube_comments(video_id)
        if not comments:
            error_message = "Wrong video ID is provided or the video has no comments."
            return render_template('index.html', error_message=error_message)

        analysis = perform_sentiment_analysis(comments)
        return render_template('result.html', analysis=analysis)

    except HttpError:
        error_message = "Invalid video ID or video not found."
        return render_template('index.html', error_message=error_message)

@app.route('/amazon_sentiment', methods=['POST'])
def amazon_sentiment():
    file = request.files['file']
    if file:
        data = pd.read_excel(file)
        comments = data.apply(lambda row: ' '.join(row.values.astype(str)), axis=1).tolist()
        analysis = perform_sentiment_analysis(comments)
        return render_template('result.html', analysis=analysis)
    else:
        return "Please upload a valid Excel file."

@app.route('/whatsapp_sentiment', methods=['POST'])
def whatsapp_sentiment():
    file = request.files['file']
    if file:
        chat_lines = file.read().decode('utf-8').splitlines()
        analysis = perform_sentiment_analysis(chat_lines)
        return render_template('result.html', analysis=analysis)
    else:
        return "Please upload a valid text file."

def get_youtube_comments(video_id):
    comments = []
    try:
        request = youtube.commentThreads().list(part="snippet", videoId=video_id)
        response = request.execute()

        if 'items' not in response or len(response['items']) == 0:
            return []  # No comments found or invalid video ID

        for item in response['items']:
            comment = item['snippet']['topLevelComment']['snippet']['textOriginal']
            comments.append(comment)

    except HttpError:
        return []  # Return empty list if video ID is invalid

    return comments

def perform_sentiment_analysis(comments):
    results = []
    for comment in comments:
        sentiment = analyzer.polarity_scores(comment)
        sentiment_result = {
            'comment': comment,
            'result': 'Positive' if sentiment['compound'] >= 0.05 else 'Neutral' if -0.05 < sentiment['compound'] < 0.05 else 'Negative',
            'score': sentiment['compound']
        }
        results.append(sentiment_result)
    return results

class EmotionalSentimentAnalysis:
    def perform_emotional_sentiment_analysis(self, comment):
        try:
            # Instantiate the sentiment analyzer
            analyzer = SentimentIntensityAnalyzer()
            sentiment_results = analyzer.polarity_scores(comment)

            # Determine sentiment category
            if sentiment_results['compound'] >= 0.05:
                return "Positive"
            elif -0.05 <= sentiment_results['compound'] < 0.05:
                return "Neutral"
            else:
                return "Negative"
        except Exception as ex:
            return f"Error: {str(ex)}"

@app.route('/analyze', methods=['POST'])
def analyze():
    comment = request.form['comment']
    sentiment_analyzer = EmotionalSentimentAnalysis()
    sentiment = sentiment_analyzer.perform_emotional_sentiment_analysis(comment)
    return render_template('emotion.html', sentiment=sentiment)

@app.route('/live_sentiment')
def live_sentiment():
    return render_template('index.html')

@app.route('/emotional_sentiment')
def emotional_sentiment():
    return render_template('emotion.html')


# Function to load Excel data into a DataFrame
def load_excel_data(file_path):
    try:
        df = pd.read_excel(file_path)
        return df
    except Exception as e:
        print(f"Error loading Excel file: {e}")
        return None

# Function to load CSV data into a DataFrame
def load_csv_data(file_path):
    try:
        df = pd.read_csv(file_path)
        return df
    except Exception as e:
        print(f"Error loading CSV file: {e}")
        return None

# Function to load TXT data into a DataFrame
def load_txt_data(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()
        return pd.DataFrame({'Text': lines})
    except Exception as e:
        print(f"Error loading TXT file: {e}")
        return None

# Function to perform sentiment analysis on a DataFrame
def perform_sentiment_analysis_from_df(df):
    results = []
    for all_file, row in df.iterrows():
        text = " ".join(map(str, row.values))  # Combine all column values into a single text
        sentiment = analyzer.polarity_scores(text)
        compound_score = sentiment["compound"]
        if compound_score >= 0.05:
            sentiment_label = "Positive"
        elif compound_score > -0.05:
            sentiment_label = "Neutral"
        else:
            sentiment_label = "Negative"
        results.append({
            "message": text,
            "sentiment": sentiment_label,
            "score": compound_score
        })
    return results

@app.route('/all_file')
def all_file():
    return render_template('all_file.html')

@app.route('/upload/csv', methods=['GET', 'POST'])
def upload_csv():
    if request.method == 'POST':
        file = request.files['file']
        if file:
            file_path = os.path.join('uploads', file.filename)
            file.save(file_path)

            # Load CSV data
            data = load_csv_data(file_path)
            if data is not None:
                # Perform sentiment analysis
                analysis_results = perform_sentiment_analysis_from_df(data)
                return render_template('all_file_results.html', results=analysis_results)
            else:
                flash("Failed to process the uploaded CSV file.")
                return redirect(url_for('all_file'))
        else:
            flash("No file selected.")
            return redirect(url_for('all_file'))
    return redirect(url_for('all_file'))

@app.route('/upload/excel', methods=['GET', 'POST'])
def upload_excel():
    if request.method == 'POST':
        file = request.files['file']
        if file:
            file_path = os.path.join('uploads', file.filename)
            file.save(file_path)

            # Load Excel data
            data = load_excel_data(file_path)
            if data is not None:
                # Perform sentiment analysis
                analysis_results = perform_sentiment_analysis_from_df(data)
                return render_template('all_file_results.html', results=analysis_results)
            else:
                flash("Failed to process the uploaded Excel file.")
                return redirect(url_for('all_file'))
        else:
            flash("No file selected.")
            return redirect(url_for('all_file'))
    return redirect(url_for('all_file'))

@app.route('/upload/txt', methods=['GET', 'POST'])
def upload_txt():
    if request.method == 'POST':
        file = request.files['file']
        if file:
            file_path = os.path.join('uploads', file.filename)
            file.save(file_path)

            # Load TXT data
            data = load_txt_data(file_path)
            if data is not None:
                # Perform sentiment analysis
                analysis_results = perform_sentiment_analysis_from_df(data)
                return render_template('all_file_results.html', results=analysis_results)
            else:
                flash("Failed to process the uploaded TXT file.")
                return redirect(url_for('all_file'))
        else:
            flash("No file selected.")
            return redirect(url_for('all_file'))
    return redirect(url_for('all_file'))


if __name__ == '__main__':
    initialize_excel()
    app.run(debug=True)
