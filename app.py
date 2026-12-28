import os
from flask import Flask, render_template
from routes.document_tools import bp as document_tools_bp
from routes.media_tools import bp as media_tools_bp
from routes.pdf_tools import bp as pdf_tools_bp
from routes.spreadsheet_tools import bp as spreadsheet_tools_bp


def create_app():
    app = Flask(__name__)

    @app.route("/")
    def home():
        return render_template("index.html")

    app.register_blueprint(pdf_tools_bp)
    app.register_blueprint(document_tools_bp)
    app.register_blueprint(spreadsheet_tools_bp)
    app.register_blueprint(media_tools_bp)
    return app


app = create_app()


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=True,
    )
