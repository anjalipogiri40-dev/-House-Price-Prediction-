from flask import Flask, request, render_template_string, redirect, url_for
import csv
from datetime import datetime
import smtplib
from email.mime.text import MIMEText
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os

app = Flask(__name__)

users = []
current_user = None  # holds the dict of the currently logged‑in user (or None)
last_prediction = None  # to store the last prediction for saving
last_area = None
last_bedrooms = None
user_predictions = {}  # store predictions per user

# Initialize Excel file
EXCEL_FILE = "House_Price_Data.xlsx"

def init_excel_file():
    """Initialize the Excel file with headers if it doesn't exist"""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Login & Predictions"
        
        # Set headers
        headers = ["Email", "Name", "Login Date", "Login Time", "Area (sqft)", "Bedrooms", "Predicted Price", "Prediction Time"]
        ws.append(headers)
        
        # Style headers
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Set column widths
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 15
        ws.column_dimensions['F'].width = 12
        ws.column_dimensions['G'].width = 20
        ws.column_dimensions['H'].width = 18
        
        wb.save(EXCEL_FILE)
        print(f"Excel file '{EXCEL_FILE}' created successfully!")
    else:
        print(f"Excel file '{EXCEL_FILE}' already exists.")

def save_login_to_excel(email, name):
    """Save login information to Excel"""
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        login_date = datetime.now().strftime("%Y-%m-%d")
        login_time = datetime.now().strftime("%H:%M:%S")
        
        # Add login row (with empty prediction fields initially)
        ws.append([email, name, login_date, login_time, "", "", "", ""])
        wb.save(EXCEL_FILE)
    except Exception as e:
        print(f"Error saving login to Excel: {e}")

def save_prediction_to_excel(email, area, bedrooms, price):
    """Save prediction data to Excel for the last login entry of this user"""
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        prediction_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Find the last row with this email and update it
        for row in reversed(ws.iter_rows(min_row=2, values_only=False)):
            if row[0].value == email:
                row[4].value = area  # Area
                row[5].value = bedrooms  # Bedrooms
                row[6].value = price  # Price
                row[7].value = prediction_time  # Prediction time
                break
        
        wb.save(EXCEL_FILE)
    except Exception as e:
        print(f"Error saving prediction to Excel: {e}")

# Initialize Excel file on startup
init_excel_file()

home_page = """
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>House Price Predictor</title>
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600&display=swap" rel="stylesheet">
<style>

body{
margin:0;
font-family:'Poppins',sans-serif;
background: linear-gradient(135deg,#1a1a2e,#16213e);
background-size: 400% 400%;
animation: gradient 15s ease infinite;
color:#e0e0e0;
text-align:center;
}

body.light{
background: linear-gradient(135deg,#f5f7fa,#c3cfe2);
color:#333;
}

body.light nav{
background:rgba(255,255,255,0.8);
}

body.light nav a{
color:#333;
}

body.light .footer{
background:rgba(255,255,255,0.8);
color:#333;
}

@keyframes gradient{
0%{background-position:0% 50%;}
50%{background-position:100% 50%;}
100%{background-position:0% 50%;}
}

nav{
background:rgba(0,0,0,0.7);
padding:10px 0;
position:fixed;
width:100%;
top:0;
}

nav a{
color:#e0e0e0;
margin:0 15px;
text-decoration:none;
font-weight:600;
}

nav a:hover{
text-decoration:underline;
color:#ffffff;
}

.container{
margin-top:120px;
}

button{
padding:15px 30px;
font-size:18px;
border:none;
border-radius:30px;
margin:10px;
background:#ffcc00;
cursor:pointer;
transition:0.3s;
}

button:hover{
transform:scale(1.1);
background:#ff8800;
}

.card{
display:inline-block;
padding:40px;
background:rgba(255,255,255,0.1);
border-radius:20px;
backdrop-filter:blur(10px);
transition:0.5s;
}

.card:hover{
transform:scale(1.1);
}

.footer{
position:fixed;
bottom:0;
width:100%;
padding:10px 0;
background:rgba(0,0,0,0.7);
font-size:14px;
}

</style>

</head>

<body>

<nav>
<a href="/">Home</a>
{% if not current_user %}
  <a href="/signup">Signup</a>
  <a href="/login">Login</a>
{% else %}
  <a href="/predict">Predict</a>
  <a href="/logout">Logout</a>
{% endif %}
</nav>

<div class="container">

<h1>🏡 House Price Predictor</h1>

<div class="card">
    <a href="/login"><button>Login 🔐</button></a>
</div>

<button onclick="toggleTheme()" style="padding:10px 20px; background:#9c27b0; color:white; border:none; border-radius:10px; cursor:pointer; margin-top:20px;">Toggle Theme 🎨</button>

</div>

<div class="footer">© 2026 House Price Predictor</div>

<script>
document.addEventListener('DOMContentLoaded', function() {
    // Load theme preference from localStorage
    const theme = localStorage.getItem('theme');
    if (theme === 'light') {
        document.body.classList.add('light');
    }
});

function toggleTheme() {
    document.body.classList.toggle('light');
    // Save theme preference to localStorage
    const isLight = document.body.classList.contains('light');
    localStorage.setItem('theme', isLight ? 'light' : 'dark');
}
</script>

</body>
</html>
"""

signup_page = """
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600&display=swap" rel="stylesheet">
<title>Signup - House Predictor</title>
<style>

body{
background: linear-gradient(135deg,#0f0f23,#1a1a2e);
background-size: 400% 400%;
animation: gradient 15s ease infinite;
font-family:'Poppins',sans-serif;
text-align:center;
padding-top:150px;
color:#e0e0e0;
}

@keyframes gradient{
0%{background-position:0% 50%;}
50%{background-position:100% 50%;}
100%{background-position:0% 50%;}
}

nav{
background:rgba(0,0,0,0.7);
padding:10px 0;
position:fixed;
width:100%;
top:0;
}

nav a{
color:#e0e0e0;
margin:0 15px;
text-decoration:none;
font-weight:600;
}

nav a:hover{
text-decoration:underline;
color:#ffffff;
}

input{
padding:12px;
margin:10px;
border-radius:10px;
border:none;
width:250px;
}

button{
padding:12px 25px;
border:none;
border-radius:25px;
background:#fff;
color:#333;
cursor:pointer;
transition:0.3s;
}

button:hover{
transform:scale(1.05);
}

.footer{
position:fixed;
bottom:0;
width:100%;
padding:10px 0;
background:rgba(0,0,0,0.7);
font-size:14px;
}

</style>

</head>

<body>

<nav>
<a href="/">Home</a>
{% if not current_user %}
  <a href="/signup">Signup</a>
  <a href="/login">Login</a>
{% else %}
  <a href="/predict">Predict</a>
  <a href="/logout">Logout</a>
{% endif %}
</nav>

<h2>Create Account ✨</h2>

<form method="POST">

<input name="name" placeholder="Name" required><br>
<input name="email" placeholder="Email" required><br>
<input name="password" placeholder="Password" required><br>

<button type="submit">Register 🎉</button>

</form>

<div class="footer">© 2026 House Price Predictor</div>

<script>
document.addEventListener('DOMContentLoaded', function() {
    const theme = localStorage.getItem('theme');
    if (theme === 'light') {
        document.body.classList.add('light');
    }
});

function toggleTheme() {
    document.body.classList.toggle('light');
    const isLight = document.body.classList.contains('light');
    localStorage.setItem('theme', isLight ? 'light' : 'dark');
}
</script>

</body>
</html>
"""


login_page = """
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600&display=swap" rel="stylesheet">
<title>Login - House Predictor</title>
<style>

body{
background: linear-gradient(135deg,#0f0f23,#16213e);
background-size: 400% 400%;
animation: gradient 15s ease infinite;
font-family:'Poppins',sans-serif;
text-align:center;
padding-top:150px;
color:#e0e0e0;
}

@keyframes gradient{
0%{background-position:0% 50%;}
50%{background-position:100% 50%;}
100%{background-position:0% 50%;}
}

nav{
background:rgba(0,0,0,0.7);
padding:10px 0;
position:fixed;
width:100%;
top:0;
}

nav a{
color:#e0e0e0;
margin:0 15px;
text-decoration:none;
font-weight:600;
}

nav a:hover{
text-decoration:underline;
color:#ffffff;
}

input{
padding:12px;
margin:10px;
border-radius:10px;
border:none;
width:250px;
}

button{
padding:12px 25px;
border:none;
border-radius:25px;
background:#fff;
color:#333;
cursor:pointer;
transition:0.3s;
}

button:hover{
transform:scale(1.05);
}

.footer{
position:fixed;
bottom:0;
width:100%;
padding:10px 0;
background:rgba(0,0,0,0.7);
font-size:14px;
}

</style>
</head>

<body>

<nav>
<a href="/">Home</a>
{% if not current_user %}
  <a href="/signup">Signup</a>
  <a href="/login">Login</a>
{% else %}
  <a href="/predict">Predict</a>
  <a href="/logout">Logout</a>
{% endif %}
</nav>

<h2>Login to your account</h2>

{% if error %}
<p style="color:#ffdddd; background:#640000; padding:10px; border-radius:8px; width:300px; margin:20px auto;">{{error}}</p>
{% endif %}

<form method="POST">

<input name="email" placeholder="Email" required><br>
<input name="password" placeholder="Password" required><br>

<button type="submit">Login 🔐</button>

</form>

<p style="margin-top:20px; color:#e0e0e0;">Don't have an account? <a href="/signup" style="color:#ffcc00; text-decoration:none;">Sign Up here</a></p>

<div class="footer">© 2026 House Price Predictor</div>

<script>
document.addEventListener('DOMContentLoaded', function() {
    const theme = localStorage.getItem('theme');
    if (theme === 'light') {
        document.body.classList.add('light');
    }
});

function toggleTheme() {
    document.body.classList.toggle('light');
    const isLight = document.body.classList.contains('light');
    localStorage.setItem('theme', isLight ? 'light' : 'dark');
}
</script>

</body>
</html>
"""

predict_page = """
<!DOCTYPE html>
<html>

<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600&display=swap" rel="stylesheet">
<title>Predict Price</title>
<style>

body{
background: linear-gradient(135deg,#0f0f23,#1a1a2e);
background-size: 400% 400%;
animation: gradient 15s ease infinite;
font-family:'Poppins',sans-serif;
text-align:center;
padding-top:140px;
color:#e0e0e0;
}

body.light{
background: linear-gradient(135deg,#f5f7fa,#c3cfe2);
color:#333;
}

body.light nav{
background:rgba(255,255,255,0.8);
}

body.light nav a{
color:#333;
}

body.light .footer{
background:rgba(255,255,255,0.8);
color:#333;
}

body.light .result{
background:rgba(0,0,0,0.1);
color:#333;
}

body.light .note{
background:rgba(0,0,0,0.1);
color:#333;
}

.note {
    font-size:18px;
    margin: 20px auto;
    background: rgba(255,255,255,0.15);
    padding: 15px 25px;
    border-radius: 12px;
    display: inline-block;
    color: #fff;
}

@keyframes gradient{
0%{background-position:0% 50%;}
50%{background-position:100% 50%;}
100%{background-position:0% 50%;}
}

nav{
background:rgba(0,0,0,0.7);
padding:10px 0;
position:fixed;
width:100%;
top:0;
}

nav a{
color:#e0e0e0;
margin:0 15px;
text-decoration:none;
font-weight:600;
}

nav a:hover{
text-decoration:underline;
color:#ffffff;
}

input{
padding:12px;
margin:10px;
border-radius:10px;
border:none;
width:220px;
}

button{
padding:12px 25px;
border:none;
border-radius:25px;
background:#ffcc00;
cursor:pointer;
transition:0.3s;
}

button:hover{
transform:scale(1.05);
}

.result{
font-size:28px;
margin-top:30px;
background:rgba(255,255,255,0.2);
padding:20px;
border-radius:15px;
display:inline-block;
}

.footer{
position:fixed;
bottom:0;
width:100%;
padding:10px 0;
background:rgba(0,0,0,0.7);
font-size:14px;
}

</style>

<script src="https://cdn.jsdelivr.net/npm/canvas-confetti@1.6.0/dist/confetti.browser.min.js"></script>

</head>

<body>

<nav>
<a href="/">Home</a>
{% if not current_user %}
  <a href="/signup">Signup</a>
  <a href="/login">Login</a>
{% else %}
  <a href="/predict">Predict</a>
  <a href="/logout">Logout</a>
{% endif %}
</nav>

<h2>🏠 Predict House Price</h2>

{% if message %}
<p class="note">{{message}}</p>
{% endif %}

{% if current_user %}
<p style="font-size:20px;">Welcome, {{current_user.name}}! 👋</p>

{% if previous_predictions %}
<div style="margin-top:20px; background:rgba(255,255,255,0.1); padding:15px; border-radius:10px; max-width:600px; margin-left:auto; margin-right:auto;">
  <h3 style="margin-top:0;">Your Previous Predictions:</h3>
  {% for pred in previous_predictions %}
    <p style="margin:8px 0; font-size:14px;">
      📅 {{pred.timestamp}} | 🏠 {{pred.bedrooms}} BHK | 📐 {{pred.area}} sqft | 💰 {{pred.price}}
    </p>
  {% endfor %}
</div>
{% endif %}

{% endif %}

<form method="POST">

<input type="number" name="area" placeholder="Area sqft" required><br>
<input type="number" name="bedrooms" placeholder="Bedrooms" required><br>

<button type="submit">Predict 💰</button>

</form>

{% if prediction %}
<div class="result">
{{prediction}}
</div>

<div style="margin-top:20px;">
<button onclick="window.print()" style="padding:10px 20px; background:#ffcc00; border:none; border-radius:10px; cursor:pointer;">Print Prediction 🖨️</button>
<button onclick="saveData()" style="padding:10px 20px; background:#4CAF50; color:white; border:none; border-radius:10px; cursor:pointer; margin-left:10px;">Save to Data 💾</button><button onclick="toggleTheme()" style="padding:10px 20px; background:#9c27b0; color:white; border:none; border-radius:10px; cursor:pointer; margin-left:10px;">Toggle Theme 🎨</button><a href="/logout"><button style="padding:10px 20px; background:#f44336; color:white; border:none; border-radius:10px; cursor:pointer; margin-left:10px;">Logout 🚪</button></a>
</div>

<script>
document.addEventListener('DOMContentLoaded', function() {
    const theme = localStorage.getItem('theme');
    if (theme === 'light') {
        document.body.classList.add('light');
    }
});

function saveData() {
    fetch('/save_data', { method: 'POST' })
        .then(response => response.text())
        .then(data => alert(data));
}

function toggleTheme() {
    document.body.classList.toggle('light');
    const isLight = document.body.classList.contains('light');
    localStorage.setItem('theme', isLight ? 'light' : 'dark');
}
</script>
{% endif %}

<div class="footer">© 2026 House Price Predictor</div>

</body>

</html>
"""

logout_page = """
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600&display=swap" rel="stylesheet">
<title>Logged Out</title>
<style>

body{
background: linear-gradient(135deg,#0f0f23,#1a1a2e);
background-size: 400% 400%;
animation: gradient 15s ease infinite;
font-family:'Poppins',sans-serif;
text-align:center;
padding-top:150px;
color:#e0e0e0;
}

@keyframes gradient{
0%{background-position:0% 50%;}
50%{background-position:100% 50%;}
100%{background-position:0% 50%;}
}

nav{
background:rgba(0,0,0,0.7);
padding:10px 0;
position:fixed;
width:100%;
top:0;
}

nav a{
color:#e0e0e0;
margin:0 15px;
text-decoration:none;
font-weight:600;
}

nav a:hover{
text-decoration:underline;
color:#ffffff;
}

.message{
font-size:24px;
margin:20px auto;
background:rgba(255,255,255,0.1);
padding:20px;
border-radius:15px;
display:inline-block;
}

.footer{
position:fixed;
bottom:0;
width:100%;
padding:10px 0;
background:rgba(0,0,0,0.7);
font-size:14px;
}

</style>
</head>

<body>

<nav>
<a href="/">Home</a>
<a href="/signup">Signup</a>
<a href="/login">Login</a>
</nav>

<h2>You have been logged out</h2>

<div class="message">
Thank you for using the House Price Predictor! <br>
You can log back in anytime.
</div>

<div class="footer">© 2026 House Price Predictor</div>

</body>
</html>
"""

@app.route("/")
def home():
    # if someone already signed up, take them straight to prediction page
    if current_user:
        return redirect(url_for("predict"))
    return render_template_string(home_page)


@app.route("/signup", methods=["GET","POST"])
def signup():

    if request.method == "POST":

        name = request.form["name"]
        email = request.form["email"]
        password = request.form["password"]

        # save user data in memory list
        users.append({
            "name":name,
            "email":email,
            "password":password
        })

        # After registration, send user to login page
        return redirect(url_for("login"))

    return render_template_string(signup_page)


@app.route("/predict", methods=["GET","POST"])
def predict():

    # require login
    if not current_user:
        return redirect(url_for("login"))

    prediction = ""
    message = ""
    
    # Get user's previous predictions
    user_email = current_user["email"]
    previous_predictions = user_predictions.get(user_email, [])

    if request.method=="POST":
        area=float(request.form["area"])
        bedrooms=float(request.form["bedrooms"])

        price=(area*5000)+(bedrooms*700000)
        prediction=f"🎉 Predicted Price: ₹ {price}"
        global last_prediction, last_area, last_bedrooms
        last_prediction = f"₹ {price}"
        last_area = area
        last_bedrooms = bedrooms

    return render_template_string(
        predict_page,
        prediction=prediction,
        current_user=current_user,
        message=message,
        previous_predictions=previous_predictions
    )




@app.route("/login", methods=["GET","POST"])
def login():
    error = ""
    message = ""
    if request.method == "POST":
        email = request.form.get("email")
        password = request.form.get("password")
        # simple credential check
        user = next((u for u in users if u["email"] == email and u["password"] == password), None)
        if user:
            global current_user
            current_user = user
            
            # Save login to Excel
            save_login_to_excel(user["email"], user["name"])
            
            # Try to send login notification email
            try:
                send_login_email(user["email"], user["name"])
            except:
                pass  # Email sending failed, but login proceeds
            
            return redirect(url_for("predict"))
        else:
            error = "Invalid email or password"
    return render_template_string(login_page, error=error, current_user=current_user, message=message)


def send_login_email(email, name):
    """Send a login notification email"""
    try:
        sender_email = "your_email@gmail.com"  # Replace with actual email
        sender_password = "your_app_password"  # Replace with app-specific password
        
        subject = "Login Notification - House Price Predictor"
        body = f"Hello {name},\n\nYou have successfully logged in to the House Price Predictor.\n\nTimestamp: {datetime.now()}\n\nBest regards,\nHouse Price Predictor Team"
        
        message = MIMEText(body)
        message["Subject"] = subject
        message["From"] = sender_email
        message["To"] = email
        
        # Uncomment below to actually send emails (requires Gmail credentials)
        # server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        # server.login(sender_email, sender_password)
        # server.sendmail(sender_email, email, message.as_string())
        # server.quit()
    except Exception as e:
        print(f"Email error: {e}")


@app.route("/logout")
def logout():
    global current_user
    current_user = None
    return redirect(url_for("login"))


@app.route("/save_data", methods=["POST"])
def save_data():
    if not current_user:
        return "Not logged in", 403
    if not last_prediction:
        return "No prediction to save", 400
    
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    # Save to CSV
    with open("Hyderabad_House_Data.csv", "a", newline="", encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow([current_user["name"], f"{last_bedrooms} BHK", "", "", "", f"{last_area} sqft", last_prediction, timestamp])
    
    # Save to Excel
    price_value = last_prediction.replace("🎉 Predicted Price: ", "").strip()
    save_prediction_to_excel(current_user["email"], last_area, last_bedrooms, price_value)
    
    # Store in memory
    user_email = current_user["email"]
    if user_email not in user_predictions:
        user_predictions[user_email] = []
    user_predictions[user_email].append({
        "area": last_area,
        "bedrooms": last_bedrooms,
        "price": last_prediction,
        "timestamp": timestamp
    })
    
    return "Data saved successfully!"


app.run(debug=True)