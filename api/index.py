from flask import Flask, jsonify

app = Flask(__name__)

@app.route('/api')
def api_home():
    return jsonify({"status": "ok", "message": "Python API is running on Vercel!"})

@app.route('/api/scrape')
def run_script():
    result = 10 + 5
    return jsonify({"status": "success", "result": result})
