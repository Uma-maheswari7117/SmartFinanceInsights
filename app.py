from flask import Flask

from database import db

from io import BytesIO
from flask import send_file
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


app = Flask(__name__)

app.config["SECRET_KEY"] = "smartfinance-secret"

app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///finance.db"

app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False


# Initialize database with Flask app
db.init_app(app)


# Import routes after app and db are initialized
from routes import *


if __name__ == "__main__":

    with app.app_context():

        db.create_all()

    app.run(debug=True)