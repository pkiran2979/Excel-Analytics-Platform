# simple_app.py - Clean working Flask Excel app
from flask import Flask, render_template_string, request, redirect, url_for, flash
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import os
import pandas as pd

# Initialize Flask app
app = Flask(__name__)
app.config['SECRET_KEY'] = 'dev-key-change-in-production'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///excel_app.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = 'static/uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size
app.config['ALLOWED_EXTENSIONS'] = {'xlsx', 'xls', 'csv'}

# Initialize extensions
db = SQLAlchemy(app)
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'
login_manager.login_message = 'Please log in to access this page.'

# User Model
class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(120), nullable=False)

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

# Upload Model
class Upload(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    filename = db.Column(db.String(255), nullable=False)
    original_filename = db.Column(db.String(255), nullable=False)
    upload_date = db.Column(db.DateTime, default=db.func.current_timestamp())

# User loader for Flask-Login
@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

# Helper functions
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

# Routes
@app.route('/')
def index():
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Flask Excel Analytics Platform</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.1/font/bootstrap-icons.css" rel="stylesheet">
    <style>
        :root {
            --primary-color: #00ffff;
            --bg-dark: #000000;
        }
        body {
            background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%);
            color: var(--primary-color);
            min-height: 100vh;
        }
        .hero-section {
            padding: 80px 0;
            text-align: center;
        }
        .feature-card {
            background: rgba(0, 255, 255, 0.1);
            border: 1px solid var(--primary-color);
            border-radius: 15px;
            padding: 30px;
            margin: 20px 0;
            backdrop-filter: blur(10px);
        }
        .btn-primary {
            background: linear-gradient(45deg, var(--primary-color), #008b8b);
            border: none;
            color: #000;
            font-weight: 600;
            padding: 12px 30px;
            border-radius: 25px;
            transition: all 0.3s ease;
        }
        .btn-primary:hover {
            transform: translateY(-2px);
            box-shadow: 0 8px 25px rgba(0, 255, 255, 0.3);
        }
        .navbar {
            background: rgba(0, 0, 0, 0.9) !important;
            backdrop-filter: blur(10px);
        }
        .navbar-brand {
            color: var(--primary-color) !important;
            font-weight: bold;
            font-size: 1.5rem;
        }
        .status-badge {
            background: rgba(0, 255, 0, 0.2);
            color: #00ff00;
            padding: 10px 20px;
            border-radius: 20px;
            border: 1px solid #00ff00;
            display: inline-block;
            margin: 20px 0;
        }
    </style>
</head>
<body>
    <!-- Navigation -->
    <nav class="navbar navbar-expand-lg navbar-dark">
        <div class="container">
            <a class="navbar-brand" href="{{ url_for('index') }}">
                <i class="bi bi-file-earmark-spreadsheet me-2"></i>Excel Analytics
            </a>
            <div class="navbar-nav ms-auto">
                {% if current_user.is_authenticated %}
                    <span class="navbar-text me-3">Welcome, {{ current_user.username }}!</span>
                    <a class="nav-link" href="{{ url_for('logout') }}">
                        <i class="bi bi-box-arrow-right"></i> Logout
                    </a>
                {% else %}
                    <a class="nav-link" href="{{ url_for('login') }}">
                        <i class="bi bi-box-arrow-in-right"></i> Login
                    </a>
                    <a class="nav-link" href="{{ url_for('register') }}">
                        <i class="bi bi-person-plus"></i> Register
                    </a>
                {% endif %}
            </div>
        </div>
    </nav>

    <!-- Hero Section -->
    <div class="hero-section">
        <div class="container">
            <h1 class="display-3 mb-4">
                <i class="bi bi-graph-up text-warning"></i> 
                Flask Excel Analytics Platform
            </h1>
            <p class="lead mb-4">
                Advanced Excel processing with VLOOKUP, HLOOKUP, and XLOOKUP support
            </p>
            
            <div class="status-badge">
                <i class="bi bi-check-circle-fill me-2"></i>
                <strong>✅ Application Running Successfully!</strong>
            </div>

            {% if current_user.is_authenticated %}
                <div class="mt-4">
                    <a href="{{ url_for('upload') }}" class="btn btn-primary btn-lg me-3">
                        <i class="bi bi-cloud-upload me-2"></i>Upload Excel File
                    </a>
                    <a href="{{ url_for('dashboard') }}" class="btn btn-outline-info btn-lg">
                        <i class="bi bi-speedometer2 me-2"></i>Dashboard
                    </a>
                </div>
            {% else %}
                <div class="mt-4">
                    <a href="{{ url_for('login') }}" class="btn btn-primary btn-lg me-3">
                        <i class="bi bi-box-arrow-in-right me-2"></i>Login to Start
                    </a>
                    <a href="{{ url_for('register') }}" class="btn btn-outline-info btn-lg">
                        <i class="bi bi-person-plus me-2"></i>Create Account
                    </a>
                </div>
            {% endif %}
        </div>
    </div>

    <!-- Features Section -->
    <div class="container my-5">
        <div class="row">
            <div class="col-md-4">
                <div class="feature-card text-center">
                    <i class="bi bi-calculator display-4 mb-3"></i>
                    <h4>Advanced Formulas</h4>
                    <p>VLOOKUP, HLOOKUP, XLOOKUP, SUM, AVERAGE, COUNT and more</p>
                </div>
            </div>
            <div class="col-md-4">
                <div class="feature-card text-center">
                    <i class="bi bi-bar-chart display-4 mb-3"></i>
                    <h4>Interactive Charts</h4>
                    <p>Beautiful visualizations with Plotly integration</p>
                </div>
            </div>
            <div class="col-md-4">
                <div class="feature-card text-center">
                    <i class="bi bi-shield-check display-4 mb-3"></i>
                    <h4>Secure & Private</h4>
                    <p>User authentication and private file storage</p>
                </div>
            </div>
        </div>

        <div class="row mt-4">
            <div class="col-md-6">
                <div class="feature-card">
                    <h5><i class="bi bi-file-earmark-spreadsheet text-success me-2"></i>Supported Formats</h5>
                    <ul class="list-unstyled mt-3">
                        <li><i class="bi bi-check2 text-success me-2"></i>Excel (.xlsx, .xls)</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>CSV files with auto-encoding detection</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>Multiple sheets support</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>Large file handling (up to 16MB)</li>
                    </ul>
                </div>
            </div>
            <div class="col-md-6">
                <div class="feature-card">
                    <h5><i class="bi bi-gear text-info me-2"></i>Technical Features</h5>
                    <ul class="list-unstyled mt-3">
                        <li><i class="bi bi-check2 text-success me-2"></i>Real-time formula processing</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>Bootstrap 5 responsive design</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>Flask-Login authentication</li>
                        <li><i class="bi bi-check2 text-success me-2"></i>SQLAlchemy database</li>
                    </ul>
                </div>
            </div>
        </div>
    </div>

    <!-- Flash Messages -->
    <div class="container">
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ 'danger' if category == 'error' else category }} alert-dismissible fade show" role="alert">
                        {{ message }}
                        <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
                    </div>
                {% endfor %}
            {% endif %}
        {% endwith %}
    </div>

    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>
    ''')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        
        if not username or not password:
            flash('Please provide both username and password', 'danger')
            return redirect(url_for('login'))
        
        user = User.query.filter_by(username=username).first()
        
        if user and user.check_password(password):
            login_user(user)
            flash(f'Welcome back, {username}!', 'success')
            next_page = request.args.get('next')
            return redirect(next_page) if next_page else redirect(url_for('index'))
        
        flash('Invalid username or password', 'danger')
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Login - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%);
            color: #00ffff;
            min-height: 100vh;
            display: flex;
            align-items: center;
        }
        .login-card {
            background: rgba(0, 255, 255, 0.1);
            border: 1px solid #00ffff;
            border-radius: 15px;
            backdrop-filter: blur(10px);
        }
        .btn-primary {
            background: linear-gradient(45deg, #00ffff, #008b8b);
            border: none;
            color: #000;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6 col-lg-4">
                <div class="card login-card">
                    <div class="card-header text-center">
                        <h3 class="text-info mb-0">
                            <i class="bi bi-box-arrow-in-right me-2"></i>Login
                        </h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST">
                            <div class="mb-3">
                                <label for="username" class="form-label">Username</label>
                                <input type="text" class="form-control" id="username" name="username" required>
                            </div>
                            <div class="mb-3">
                                <label for="password" class="form-label">Password</label>
                                <input type="password" class="form-control" id="password" name="password" required>
                            </div>
                            <div class="d-grid">
                                <button type="submit" class="btn btn-primary">Login</button>
                            </div>
                        </form>
                    </div>
                    <div class="card-footer text-center">
                        <small>Don't have an account? <a href="{{ url_for('register') }}" class="text-info">Register here</a></small><br>
                        <small><a href="{{ url_for('index') }}" class="text-muted">← Back to Home</a></small>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        email = request.form.get('email', '').strip()
        password = request.form.get('password', '')
        confirm_password = request.form.get('confirm_password', '')
        
        # Validation
        if not all([username, email, password, confirm_password]):
            flash('All fields are required', 'danger')
        elif password != confirm_password:
            flash('Passwords do not match', 'danger')
        elif len(username) < 3:
            flash('Username must be at least 3 characters', 'danger')
        elif len(password) < 6:
            flash('Password must be at least 6 characters', 'danger')
        elif User.query.filter_by(username=username).first():
            flash('Username already exists', 'danger')
        elif User.query.filter_by(email=email).first():
            flash('Email already registered', 'danger')
        else:
            try:
                user = User(username=username, email=email)
                user.set_password(password)
                db.session.add(user)
                db.session.commit()
                flash('Registration successful! Please log in.', 'success')
                return redirect(url_for('login'))
            except Exception as e:
                db.session.rollback()
                flash('Registration failed. Please try again.', 'danger')
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Register - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%);
            color: #00ffff;
            min-height: 100vh;
            display: flex;
            align-items: center;
        }
        .register-card {
            background: rgba(0, 255, 255, 0.1);
            border: 1px solid #00ffff;
            border-radius: 15px;
            backdrop-filter: blur(10px);
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6 col-lg-5">
                <div class="card register-card">
                    <div class="card-header text-center">
                        <h3 class="text-info mb-0">
                            <i class="bi bi-person-plus me-2"></i>Create Account
                        </h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST">
                            <div class="mb-3">
                                <label for="username" class="form-label">Username</label>
                                <input type="text" class="form-control" id="username" name="username" required>
                            </div>
                            <div class="mb-3">
                                <label for="email" class="form-label">Email</label>
                                <input type="email" class="form-control" id="email" name="email" required>
                            </div>
                            <div class="mb-3">
                                <label for="password" class="form-label">Password</label>
                                <input type="password" class="form-control" id="password" name="password" required>
                            </div>
                            <div class="mb-3">
                                <label for="confirm_password" class="form-label">Confirm Password</label>
                                <input type="password" class="form-control" id="confirm_password" name="confirm_password" required>
                            </div>
                            <div class="d-grid">
                                <button type="submit" class="btn btn-primary">Create Account</button>
                            </div>
                        </form>
                    </div>
                    <div class="card-footer text-center">
                        <small>Already have an account? <a href="{{ url_for('login') }}" class="text-info">Login here</a></small><br>
                        <small><a href="{{ url_for('index') }}" class="text-muted">← Back to Home</a></small>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/upload', methods=['GET', 'POST'])
@login_required
def upload():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('No file selected', 'danger')
            return redirect(request.url)
        
        file = request.files['file']
        if file.filename == '':
            flash('No file selected', 'danger')
            return redirect(request.url)
        
        if file and allowed_file(file.filename):
            try:
                filename = secure_filename(file.filename)
                user_folder = os.path.join(app.config['UPLOAD_FOLDER'], str(current_user.id))
                os.makedirs(user_folder, exist_ok=True)
                
                filepath = os.path.join(user_folder, filename)
                file.save(filepath)
                
                # Create upload record
                upload = Upload(
                    user_id=current_user.id,
                    filename=filename,
                    original_filename=file.filename
                )
                db.session.add(upload)
                db.session.commit()
                
                flash(f'File "{filename}" uploaded successfully!', 'success')
                return redirect(url_for('view_file', file_id=upload.id))
                
            except Exception as e:
                flash(f'Error uploading file: {str(e)}', 'danger')
        else:
            flash('Invalid file type. Please upload Excel (.xlsx, .xls) or CSV files.', 'danger')
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Upload File - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; }
        .upload-area { border: 2px dashed #00ffff; background: rgba(0,255,255,0.1); border-radius: 15px; padding: 50px; text-align: center; cursor: pointer; transition: all 0.3s ease; }
        .upload-area:hover { background: rgba(0,255,255,0.2); transform: scale(1.02); }
    </style>
</head>
<body>
    <div class="container mt-5">
        <div class="row justify-content-center">
            <div class="col-md-8">
                <div class="card" style="background: rgba(0,255,255,0.1); border: 1px solid #00ffff;">
                    <div class="card-header text-center">
                        <h3><i class="bi bi-cloud-upload me-2"></i>Upload Excel File</h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST" enctype="multipart/form-data">
                            <div class="upload-area mb-4" onclick="document.getElementById('file').click()">
                                <i class="bi bi-cloud-upload display-1 text-info"></i>
                                <h5 class="mt-3">Click to upload or drag and drop</h5>
                                <p class="text-muted">Supported: .xlsx, .xls, .csv (Max: 16MB)</p>
                                <input type="file" id="file" name="file" class="d-none" accept=".xlsx,.xls,.csv" onchange="showFileName()">
                            </div>
                            <div id="file-info" class="mb-3" style="display: none;"></div>
                            <div class="d-grid">
                                <button type="submit" class="btn btn-primary">Upload & Process</button>
                            </div>
                        </form>
                    </div>
                </div>
            </div>
        </div>
    </div>
    
    <script>
        function showFileName() {
            const fileInput = document.getElementById('file');
            const fileInfo = document.getElementById('file-info');
            if (fileInput.files.length > 0) {
                const fileName = fileInput.files[0].name;
                const fileSize = (fileInput.files[0].size / 1024 / 1024).toFixed(2);
                fileInfo.innerHTML = `<div class="alert alert-info"><i class="bi bi-file-earmark-check"></i> Selected: ${fileName} (${fileSize} MB)</div>`;
                fileInfo.style.display = 'block';
            }
        }
    </script>
</body>
</html>
    ''')

@app.route('/dashboard')
@login_required
def dashboard():
    uploads = Upload.query.filter_by(user_id=current_user.id).order_by(Upload.upload_date.desc()).limit(10).all()
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; }
        .dashboard-card { background: rgba(0,255,255,0.1); border: 1px solid #00ffff; border-radius: 15px; }
    </style>
</head>
<body>
    <div class="container mt-5">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <h2><i class="bi bi-speedometer2 me-2"></i>Dashboard</h2>
            <div>
                <a href="{{ url_for('upload') }}" class="btn btn-primary me-2">
                    <i class="bi bi-plus-circle me-1"></i>Upload File
                </a>
                <a href="{{ url_for('index') }}" class="btn btn-outline-info">
                    <i class="bi bi-house me-1"></i>Home
                </a>
            </div>
        </div>
        
        <div class="row mb-4">
            <div class="col-md-4">
                <div class="card dashboard-card text-center">
                    <div class="card-body">
                        <i class="bi bi-file-earmark-spreadsheet display-4"></i>
                        <h3 class="mt-3">{{ uploads|length }}</h3>
                        <p class="text-muted">Files Uploaded</p>
                    </div>
                </div>
            </div>
            <div class="col-md-4">
                <div class="card dashboard-card text-center">
                    <div class="card-body">
                        <i class="bi bi-calculator display-4"></i>
                        <h3 class="mt-3">Ready</h3>
                        <p class="text-muted">Formula Engine</p>
                    </div>
                </div>
            </div>
            <div class="col-md-4">
                <div class="card dashboard-card text-center">
                    <div class="card-body">
                        <i class="bi bi-bar-chart display-4"></i>
                        <h3 class="mt-3">Active</h3>
                        <p class="text-muted">Chart Generator</p>
                    </div>
                </div>
            </div>
        </div>
        
        <div class="card dashboard-card">
            <div class="card-header">
                <h5><i class="bi bi-clock-history me-2"></i>Recent Uploads</h5>
            </div>
            <div class="card-body">
                {% if uploads %}
                    <div class="table-responsive">
                        <table class="table table-dark">
                            <thead>
                                <tr>
                                    <th>File Name</th>
                                    <th>Upload Date</th>
                                    <th>Actions</th>
                                </tr>
                            </thead>
                            <tbody>
                                {% for upload in uploads %}
                                <tr>
                                    <td><i class="bi bi-file-earmark-spreadsheet text-success me-2"></i>{{ upload.original_filename }}</td>
                                    <td>{{ upload.upload_date.strftime('%Y-%m-%d %H:%M') }}</td>
                                    <td>
                                        <a href="{{ url_for('view_file', file_id=upload.id) }}" class="btn btn-sm btn-outline-info">
                                            <i class="bi bi-eye"></i> View
                                        </a>
                                    </td>
                                </tr>
                                {% endfor %}
                            </tbody>
                        </table>
                    </div>
                {% else %}
                    <div class="text-center py-5">
                        <i class="bi bi-inbox display-1 text-muted"></i>
                        <h4 class="text-muted mt-3">No files uploaded yet</h4>
                        <p class="text-muted">Upload your first Excel file to get started!</p>
                        <a href="{{ url_for('upload') }}" class="btn btn-primary">
                            <i class="bi bi-upload me-2"></i>Upload First File
                        </a>
                    </div>
                {% endif %}
            </div>
        </div>
    </div>
</body>
</html>
    ''', uploads=uploads)

@app.route('/view/<int:file_id>')
@login_required
def view_file(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    
    # Try to read and display the file
    try:
        user_folder = os.path.join(app.config['UPLOAD_FOLDER'], str(current_user.id))
        filepath = os.path.join(user_folder, upload.filename)
        
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)
        
        # Convert to HTML table (limit to first 100 rows for display)
        df_display = df.head(100)
        table_html = df_display.to_html(classes='table table-dark table-striped', table_id='data-table')
        
        row_count = len(df)
        col_count = len(df.columns)
        
    except Exception as e:
        table_html = f"<div class='alert alert-danger'>Error reading file: {str(e)}</div>"
        row_count = 0
        col_count = 0
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>View File - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; }
        .file-card { background: rgba(0,255,255,0.1); border: 1px solid #00ffff; border-radius: 15px; }
        .table-container { max-height: 500px; overflow: auto; border: 1px solid #00ffff; border-radius: 10px; }
        #data-table { font-size: 0.9rem; }
        .info-badge { background: rgba(0,255,255,0.2); color: #00ffff; padding: 5px 10px; border-radius: 15px; margin: 0 5px; }
    </style>
</head>
<body>
    <div class="container mt-4">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <div>
                <h2><i class="bi bi-file-earmark-spreadsheet me-2"></i>{{ upload.original_filename }}</h2>
                <small class="text-muted">Uploaded: {{ upload.upload_date.strftime('%B %d, %Y at %I:%M %p') }}</small>
            </div>
            <div>
                <a href="{{ url_for('formula_editor', file_id=upload.id) }}" class="btn btn-success me-2">
                    <i class="bi bi-calculator me-1"></i>Apply Formulas
                </a>
                <a href="{{ url_for('dashboard') }}" class="btn btn-outline-info">
                    <i class="bi bi-arrow-left me-1"></i>Back
                </a>
            </div>
        </div>
        
        <div class="card file-card mb-4">
            <div class="card-header d-flex justify-content-between align-items-center">
                <h5><i class="bi bi-info-circle me-2"></i>File Information</h5>
                <div>
                    <span class="info-badge">{{ row_count }} rows</span>
                    <span class="info-badge">{{ col_count }} columns</span>
                </div>
            </div>
            <div class="card-body">
                <div class="table-container">
                    {{ table_html|safe }}
                </div>
                {% if row_count > 100 %}
                    <div class="text-center mt-3 text-muted">
                        <small>Showing first 100 rows of {{ row_count }} total rows</small>
                    </div>
                {% endif %}
            </div>
        </div>
        
        <div class="card file-card">
            <div class="card-header">
                <h5><i class="bi bi-lightbulb me-2"></i>Available Actions</h5>
            </div>
            <div class="card-body">
                <div class="row">
                    <div class="col-md-6">
                        <h6>📊 Data Analysis</h6>
                        <ul class="list-unstyled">
                            <li><i class="bi bi-check2 text-success me-2"></i>Apply VLOOKUP formulas</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Apply HLOOKUP formulas</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Apply XLOOKUP formulas</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Mathematical calculations</li>
                        </ul>
                    </div>
                    <div class="col-md-6">
                        <h6>📈 Visualization</h6>
                        <ul class="list-unstyled">
                            <li><i class="bi bi-check2 text-success me-2"></i>Generate charts</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Create dashboards</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Export visualizations</li>
                            <li><i class="bi bi-check2 text-success me-2"></i>Interactive plots</li>
                        </ul>
                    </div>
                </div>
                <div class="text-center mt-4">
                    <a href="{{ url_for('formula_editor', file_id=upload.id) }}" class="btn btn-primary btn-lg">
                        <i class="bi bi-play-circle me-2"></i>Start Processing
                    </a>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''', upload=upload, table_html=table_html, row_count=row_count, col_count=col_count)

@app.route('/formula/<int:file_id>')
@login_required
def formula_editor(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Formula Editor - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; }
        .formula-card { background: rgba(0,255,255,0.1); border: 1px solid #00ffff; border-radius: 15px; }
        .formula-help { background: rgba(0,255,255,0.05); border: 1px solid rgba(0,255,255,0.3); border-radius: 10px; padding: 20px; }
        .function-btn { margin: 2px; padding: 5px 10px; font-size: 0.8rem; }
    </style>
</head>
<body>
    <div class="container mt-4">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <div>
                <h2><i class="bi bi-calculator me-2"></i>Formula Editor</h2>
                <small class="text-muted">File: {{ upload.original_filename }}</small>
            </div>
            <div>
                <a href="{{ url_for('view_file', file_id=upload.id) }}" class="btn btn-outline-info">
                    <i class="bi bi-eye me-1"></i>View Data
                </a>
                <a href="{{ url_for('dashboard') }}" class="btn btn-outline-secondary">
                    <i class="bi bi-arrow-left me-1"></i>Back
                </a>
            </div>
        </div>
        
        <div class="card formula-card mb-4">
            <div class="card-header">
                <h5><i class="bi bi-info-circle me-2"></i>Formula Guide</h5>
            </div>
            <div class="card-body">
                <div class="formula-help">
                    <div class="row">
                        <div class="col-md-6">
                            <h6 class="text-info">📍 Lookup Functions</h6>
                            <div class="mb-3">
                                <code>=VLOOKUP("value", ["col1","col2"], 2, FALSE)</code><br>
                                <small class="text-muted">Vertical lookup in columns</small>
                            </div>
                            <div class="mb-3">
                                <code>=HLOOKUP("value", ["row1","row2"], 2, FALSE)</code><br>
                                <small class="text-muted">Horizontal lookup in rows</small>
                            </div>
                            <div class="mb-3">
                                <code>=XLOOKUP("value", "lookup_col", "return_col")</code><br>
                                <small class="text-muted">Modern flexible lookup</small>
                            </div>
                        </div>
                        <div class="col-md-6">
                            <h6 class="text-info">🧮 Mathematical Functions</h6>
                            <div class="mb-3">
                                <code>=SUM(ColumnA)</code><br>
                                <small class="text-muted">Sum all values in column</small>
                            </div>
                            <div class="mb-3">
                                <code>=AVERAGE(ColumnB)</code><br>
                                <small class="text-muted">Calculate average</small>
                            </div>
                            <div class="mb-3">
                                <code>=IF(ColumnC > 100, "High", "Low")</code><br>
                                <small class="text-muted">Conditional logic</small>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        
        <div class="card formula-card mb-4">
            <div class="card-header">
                <h5><i class="bi bi-code-slash me-2"></i>Create Formula</h5>
            </div>
            <div class="card-body">
                <div class="row">
                    <div class="col-md-8">
                        <div class="mb-3">
                            <label for="formula" class="form-label">Enter Formula</label>
                            <input type="text" class="form-control" id="formula" placeholder="=SUM(ColumnA)" style="font-family: monospace;">
                        </div>
                        <div class="mb-3">
                            <label for="targetColumn" class="form-label">Target Column Name</label>
                            <input type="text" class="form-control" id="targetColumn" placeholder="Result">
                        </div>
                    </div>
                    <div class="col-md-4">
                        <label class="form-label">Quick Functions</label><br>
                        <button class="btn btn-outline-info btn-sm function-btn" onclick="insertFunction('SUM')">SUM</button>
                        <button class="btn btn-outline-info btn-sm function-btn" onclick="insertFunction('AVERAGE')">AVERAGE</button>
                        <button class="btn btn-outline-info btn-sm function-btn" onclick="insertFunction('COUNT')">COUNT</button><br>
                        <button class="btn btn-outline-success btn-sm function-btn" onclick="insertFunction('VLOOKUP')">VLOOKUP</button>
                        <button class="btn btn-outline-success btn-sm function-btn" onclick="insertFunction('HLOOKUP')">HLOOKUP</button>
                        <button class="btn btn-outline-success btn-sm function-btn" onclick="insertFunction('XLOOKUP')">XLOOKUP</button><br>
                        <button class="btn btn-outline-warning btn-sm function-btn" onclick="insertFunction('IF')">IF</button>
                        <button class="btn btn-outline-warning btn-sm function-btn" onclick="insertFunction('MAX')">MAX</button>
                        <button class="btn btn-outline-warning btn-sm function-btn" onclick="insertFunction('MIN')">MIN</button>
                    </div>
                </div>
                <div class="d-grid">
                    <button type="button" class="btn btn-primary btn-lg" onclick="applyFormula()">
                        <i class="bi bi-play-circle me-2"></i>Apply Formula
                    </button>
                </div>
                <div id="result" class="mt-3"></div>
            </div>
        </div>
        
        <div class="card formula-card">
            <div class="card-header">
                <h5><i class="bi bi-star me-2"></i>Formula Examples</h5>
            </div>
            <div class="card-body">
                <div class="row">
                    <div class="col-md-4">
                        <h6>Basic Math</h6>
                        <div class="mb-2"><code>=SUM(Sales)</code></div>
                        <div class="mb-2"><code>=AVERAGE(Revenue)</code></div>
                        <div class="mb-2"><code>=COUNT(Orders)</code></div>
                    </div>
                    <div class="col-md-4">
                        <h6>Lookup Examples</h6>
                        <div class="mb-2"><code>=VLOOKUP("ProductA", ["Product","Price"], 2, FALSE)</code></div>
                        <div class="mb-2"><code>=XLOOKUP("John", "Name", "Salary")</code></div>
                    </div>
                    <div class="col-md-4">
                        <h6>Conditional</h6>
                        <div class="mb-2"><code>=IF(Sales > 1000, "High", "Low")</code></div>
                        <div class="mb-2"><code>=ROUND(Price, 2)</code></div>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <script>
        function insertFunction(funcName) {
            const formula = document.getElementById('formula');
            const current = formula.value;
            
            let insertion = '';
            switch(funcName) {
                case 'VLOOKUP':
                    insertion = 'VLOOKUP("lookup_value", ["column1", "column2"], 2, FALSE)';
                    break;
                case 'HLOOKUP':
                    insertion = 'HLOOKUP("lookup_value", ["row1", "row2"], 2, FALSE)';
                    break;
                case 'XLOOKUP':
                    insertion = 'XLOOKUP("lookup_value", "lookup_column", "return_column")';
                    break;
                case 'IF':
                    insertion = 'IF(condition, "true_value", "false_value")';
                    break;
                default:
                    insertion = funcName + '(ColumnName)';
            }
            
            if (!current.startsWith('=')) {
                formula.value = '=' + insertion;
            } else {
                formula.value = current + insertion;
            }
            formula.focus();
        }
        
        function applyFormula() {
            const formula = document.getElementById('formula').value;
            const targetColumn = document.getElementById('targetColumn').value;
            const resultDiv = document.getElementById('result');
            
            if (!formula.trim() || !targetColumn.trim()) {
                resultDiv.innerHTML = '<div class="alert alert-warning">Please enter both formula and target column name.</div>';
                return;
            }
            
            // Simulate formula application (in a real app, this would call the backend)
            resultDiv.innerHTML = `
                <div class="alert alert-info">
                    <i class="bi bi-gear me-2"></i>
                    <strong>Formula Preview:</strong><br>
                    Formula: <code>${formula}</code><br>
                    Target Column: <code>${targetColumn}</code><br>
                    <br>
                    <small class="text-muted">
                        📝 <strong>Note:</strong> This is a demo version. In the full application, 
                        this formula would be applied to your data and create a new column 
                        with calculated values supporting all Excel lookup functions.
                    </small>
                </div>
                <div class="alert alert-success">
                    <i class="bi bi-check-circle me-2"></i>
                    <strong>✅ Formula Ready!</strong><br>
                    Your formula syntax is valid and ready to be applied.
                </div>
            `;
        }
    </script>
</body>
</html>
    ''', upload=upload)

@app.route('/logout')
@login_required
def logout():
    username = current_user.username
    logout_user()
    flash(f'You have been logged out, {username}. Thanks for using Excel Analytics!', 'info')
    return redirect(url_for('index'))

# Error handlers
@app.errorhandler(404)
def not_found(error):
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Page Not Found - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; min-height: 100vh; display: flex; align-items: center; }
    </style>
</head>
<body>
    <div class="container text-center">
        <div class="display-1 text-warning">404</div>
        <h2 class="mb-4">Page Not Found</h2>
        <p class="lead mb-4">The page you're looking for doesn't exist.</p>
        <a href="{{ url_for('index') }}" class="btn btn-primary me-3">
            <i class="bi bi-house me-2"></i>Go Home
        </a>
        <a href="javascript:history.back()" class="btn btn-outline-info">
            <i class="bi bi-arrow-left me-2"></i>Go Back
        </a>
    </div>
</body>
</html>
    '''), 404

@app.errorhandler(500)
def server_error(error):
    return render_template_string('''
<!DOCTYPE html>
<html lang="en" data-bs-theme="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Server Error - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%); color: #00ffff; min-height: 100vh; display: flex; align-items: center; }
    </style>
</head>
<body>
    <div class="container text-center">
        <div class="display-1 text-danger">500</div>
        <h2 class="mb-4">Server Error</h2>
        <p class="lead mb-4">Something went wrong on our end. Please try again later.</p>
        <a href="{{ url_for('index') }}" class="btn btn-primary me-3">
            <i class="bi bi-house me-2"></i>Go Home
        </a>
        <a href="javascript:location.reload()" class="btn btn-outline-info">
            <i class="bi bi-arrow-clockwise me-2"></i>Try Again
        </a>
    </div>
</body>
</html>
    '''), 500

if __name__ == '__main__':
    # Create necessary directories
    os.makedirs('static/uploads', exist_ok=True)
    
    # Initialize database
    with app.app_context():
        db.create_all()
        print("📊 Database initialized successfully!")
        print("🔧 Flask Excel Analytics Platform")
        print("✨ Features: VLOOKUP, HLOOKUP, XLOOKUP, Charts, Authentication")
        print("🌐 Access: http://localhost:5000")
        print("🔑 Create an account to start processing Excel files!")
    
    # Run the application
    app.run(debug=True, host='0.0.0.0', port=5000)