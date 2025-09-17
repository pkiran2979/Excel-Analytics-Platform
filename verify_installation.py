import sys

def check_module(module_name):
    try:
        __import__(module_name)
        print(f"✓ {module_name} is installed")
        return True
    except ImportError:
        print(f"✗ {module_name} is NOT installed")
        return False

modules = [
    'flask',
    'flask_sqlalchemy', 
    'flask_login',
    'flask_wtf',
    'flask_migrate',
    'pandas',
    'openpyxl',
    'xlrd',
    'chardet',
    'plotly',
    'bcrypt',
    'decouple'
]

print("Checking required modules:")
print("-" * 30)

all_installed = True
for module in modules:
    if not check_module(module):
        all_installed = False

print("-" * 30)
if all_installed:
    print("✓ All modules are installed correctly!")
    print("You can now run: python run.py")
else:
    print("✗ Some modules are missing. Please install them using:")
    print("pip install -r requirements.txt")