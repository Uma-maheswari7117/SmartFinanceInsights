# Smart Finance Insights

Smart Finance Insights is a web-based personal finance management application developed using Flask and Python. It helps users manage their income and expenses, monitor budgets, analyze spending patterns, track investments, and understand their overall financial health.

## Features

* User registration and login
* Dashboard with financial summaries
* Add, edit, and delete income and expense transactions
* Budget management
* Spending analysis
* Expense prediction
* Savings planner
* Financial health score
* Investment tracking
* Charts and visual financial insights
* Dashboard PDF export
* Responsive and user-friendly interface

## Technologies Used

* Python
* Flask
* HTML5
* CSS3
* JavaScript
* Chart.js
* SQLAlchemy
* SQLite
* Jinja2

## Project Structure

```text
SmartFinanceInsights/
│
├── app.py
├── config.py
├── database.py
├── models.py
├── routes.py
├── requirements.txt
│
├── templates/
│   └── HTML templates
│
└── static/
    ├── css/
    ├── js/
    └── images/
```

## Installation

Clone the repository:

```bash
git clone https://github.com/Uma-maheswari7117/SmartFinanceInsights.git
```

Move into the project directory:

```bash
cd SmartFinanceInsights
```

Create a virtual environment:

```bash
python3 -m venv venv
```

Activate the virtual environment:

### macOS/Linux

```bash
source venv/bin/activate
```

### Windows

```bash
venv\Scripts\activate
```

Install the required packages:

```bash
pip install -r requirements.txt
```

## Running the Application

Run the Flask application:

```bash
python app.py
```

Then open:

```text
http://127.0.0.1:5000
```

## Database

The application uses SQLite with SQLAlchemy for storing financial and user-related data.

The local database file is not required to be uploaded to GitHub. A fresh database can be created when setting up the application.

## Security

Sensitive information such as passwords, secret keys, API keys, and environment variables should not be committed to the repository.

## Future Enhancements

* AI-based financial recommendations
* Improved expense prediction
* More investment insights
* Automated financial reports
* Cloud database integration
* Mobile application support

## Developer

**Tanguturi Uma Maheswari**

## License

This project is developed for educational and project purposes.
