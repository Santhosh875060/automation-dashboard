from flask import Flask, render_template, request
import automation

app = Flask(__name__)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/run", methods=["POST"])
def run_task():
    task = request.form.get("task")
    if task == "full":
        msg = automation.run_full_automation()
    elif task == "paste":
        msg = automation.paste_to_bov()
    elif task == "formulas":
        msg = automation.apply_excel_formulas()
    else:
        msg = "❌ Unknown task."
    return render_template("index.html", message=msg)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
