from flask import Flask

app = Flask(__name__)

@app.route('/')
def home():
    return "Python is running successfully on Vercel!"

@app.route('/run-script')
def run_script():
    result = 10 + 5
    return f"Your script executed. Result: {result}"
