from collections import defaultdict
from io import BytesIO
from flask import render_template, request, redirect, url_for, session,send_file,flash
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from app import app
from database import db
from models import Feedback
from decimal import Decimal
import os
from datetime import datetime
import uuid
from reportlab.lib.units import mm
from flask_weasyprint import HTML, render_pdf
from werkzeug.utils import secure_filename
from models import User, Transaction, Budget,Investment,FinancialGoal,Notification,Bill,Subscription

from financee_ai import generate_insights
from pdf_report import generate_pdf
from flask import flash
from math import ceil
import json
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import (
    getSampleStyleSheet,
    ParagraphStyle
)
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)



@app.route("/")
def home():
    return redirect(url_for("login"))



@app.route("/register", methods=["GET","POST"])
def register():

    if request.method == "POST":

        name = request.form["name"]

        email = request.form["email"]

        password = generate_password_hash(
            request.form["password"]
        )


        user = User(
            name=name,
            email=email,
            password=password
        )


        db.session.add(user)

        db.session.commit()


        return redirect(url_for("login"))


    return render_template("register.html")





@app.route("/login", methods=["GET","POST"])
def login():

    if request.method == "POST":

        email = request.form["email"]

        password = request.form["password"]


        user = User.query.filter_by(
            email=email
        ).first()


        if user and check_password_hash(
            user.password,
            password
        ):

            session["user_id"] = user.id

            session["name"] = user.name


            return redirect(url_for("dashboard"))


    return render_template("login.html")





@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # ============================================================
    # 1. TRANSACTION DATA
    # ============================================================

    recent_transactions = Transaction.query.filter_by(
    user_id=user_id
    ).order_by(
        Transaction.id.desc()
    ).limit(10).all()

    # Income
    income = db.session.query(
        db.func.coalesce(
            db.func.sum(Transaction.amount), 0
        )
    ).filter(
        Transaction.user_id == user_id,
        Transaction.type == "Income"
    ).scalar() or 0

    # Expense
    expense = db.session.query(
        db.func.coalesce(
            db.func.sum(Transaction.amount), 0
        )
    ).filter(
        Transaction.user_id == user_id,
        Transaction.type == "Expense"
    ).scalar() or 0

    balance = income - expense

    # ============================================================
    # 2. EXPENSE CATEGORY ANALYSIS
    # ============================================================

    category_rows = db.session.query(
        Transaction.category,
        db.func.sum(Transaction.amount)
    ).filter(
        Transaction.user_id == user_id,
        Transaction.type == "Expense"
    ).group_by(
        Transaction.category
    ).order_by(
        db.func.sum(Transaction.amount).desc()
    ).all()

    categories = {}

    for category, amount in category_rows:

        category = category or "Other"

        categories[category] = float(amount or 0)

    category_labels = list(categories.keys())
    category_values = list(categories.values())

    # ============================================================
    # 3. INVESTMENTS
    # ============================================================

    investments = Investment.query.filter_by(
        user_id=user_id
    ).all()

    portfolio_value = db.session.query(
        db.func.coalesce(
            db.func.sum(Investment.current_value), 0
        )
    ).filter(
        Investment.user_id == user_id
    ).scalar() or 0

    invested_amount = db.session.query(
        db.func.coalesce(
            db.func.sum(Investment.invested_amount), 0
        )
    ).filter(
        Investment.user_id == user_id
    ).scalar() or 0

    total_investment = float(portfolio_value or 0)

    # ============================================================
    # 4. ROI
    # ============================================================

    if invested_amount > 0:

        roi = (
            (portfolio_value - invested_amount)
            / invested_amount
        ) * 100

    else:

        roi = 0

    # ============================================================
    # 5. ASSET ALLOCATION
    # ============================================================

    asset_rows = db.session.query(
        Investment.category,
        db.func.sum(Investment.current_value)
    ).filter(
        Investment.user_id == user_id
    ).group_by(
        Investment.category
    ).all()

    asset_data = {}

    for category, amount in asset_rows:

        category = category or "Other"

        asset_data[category] = float(amount or 0)

    asset_labels = list(asset_data.keys())
    asset_values = list(asset_data.values())

    total_value = sum(asset_values)

    # ============================================================
    # 6. RISK ALLOCATION
    # ============================================================

    low_risk = 0
    medium_risk = 0
    high_risk = 0

    for category, amount in asset_data.items():

        category_lower = category.lower()

        if category_lower in [
            "fd",
            "fixed deposit",
            "ppf"
        ]:

            low_risk += amount

        elif category_lower in [
            "mutual fund",
            "mutual funds",
            "gold"
        ]:

            medium_risk += amount

        else:

            high_risk += amount

    # ============================================================
    # 7. FINANCIAL GOALS
    # ============================================================

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()

    total_goals = len(goals)

    completed_goals = sum(
        1
        for goal in goals
        if goal.saved_amount >= goal.target_amount
    )

    ongoing_goals = total_goals - completed_goals

    # ============================================================
    # 8. FINANCIAL HEALTH SCORE
    # ============================================================

    savings = income - expense

    health_score = 0

    if income > 0:

        saving_ratio = (
            savings / income
        ) * 100

        health_score += min(
            saving_ratio,
            40
        )

    if expense < income:

        health_score += 30

    if total_investment > 0:

        health_score += 20

    health_score = min(
        int(health_score),
        100
    )

    # ============================================================
    # 9. BUDGET RECOMMENDATIONS
    # ============================================================

    recommended_saving = income * 0.20

    recommended_expense = income * 0.50

    # ============================================================
    # 10. NOTIFICATIONS
    # ============================================================

    notifications = [

        {
            "icon": "💰",
            "title": "Savings Reminder",
            "message":
                "Try to save 20% of your income every month "
                "to improve your financial health."
        },

        {
            "icon": "📊",
            "title": "Spending Analysis",
            "message":
                "Analyze your spending categories and "
                "reduce unnecessary expenses."
        },

        {
            "icon": "🎯",
            "title": "Goal Progress",
            "message":
                "Keep tracking your financial goals and "
                "maintain regular savings."
        },

        {
            "icon": "📈",
            "title": "Investment Update",
            "message":
                "Review your investment portfolio regularly "
                "for better returns."
        }

    ]

    if expense > income:

        notifications.append({

            "icon": "⚠️",
            "title": "High Expense",
            "message":
                "Your expenses are higher than income."

        })

    if savings > 5000:

        notifications.append({

            "icon": "💰",
            "title": "Good Saving",
            "message":
                "You are maintaining a healthy saving habit."

        })

    if balance < 0:

        notifications.append({

            "icon": "🔴",
            "title": "Negative Balance",
            "message":
                "Reduce unnecessary spending."

        })

    # ============================================================
    # 11. AI INSIGHTS
    # ============================================================

    insights = generate_insights(
        recent_transactions
    )

    # ============================================================
    # 12. DASHBOARD
    # ============================================================

    return render_template(
        "dashboard.html",

        name=session["name"],

        # Financial summary
        income=income,
        expense=expense,
        balance=balance,

        # Transactions
        transactions=recent_transactions,

        # Expense chart
        category_labels=category_labels,
        category_values=category_values,

        # Investments
        investments=investments,
        total_investment=total_investment,
        portfolio_value=portfolio_value,
        roi=round(roi, 2),

        # Goals
        goals=goals,
        total_goals=total_goals,
        completed_goals=completed_goals,
        ongoing_goals=ongoing_goals,

        # Financial health
        health_score=health_score,

        # Recommendations
        recommended_saving=recommended_saving,
        recommended_expense=recommended_expense,

        # Notifications
        notifications=notifications,

        # Risk allocation
        low_risk=low_risk,
        medium_risk=medium_risk,
        high_risk=high_risk,

        # Asset allocation
        total_value=total_value,
        asset_labels=asset_labels,
        asset_values=asset_values,

        # AI
        insights=insights
    )

@app.route("/add_transaction", methods=["GET", "POST"])
def add_transaction():

    if "user_id" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":

        title = request.form["title"]
        amount = request.form["amount"]
        category = request.form["category"]
        type = request.form["type"]

        transaction = Transaction(
            title=title,
            amount=float(amount),
            category=category,
            type=type,
            user_id=session["user_id"]
        )

        db.session.add(transaction)
        db.session.commit()

        # Stay on Transactions page
        return redirect(url_for("add_transaction"))

    transactions = Transaction.query.filter_by(
        user_id=session["user_id"]
    ).order_by(Transaction.id.desc()).all()

    return render_template(
        "transaction.html",
        transactions=transactions
    )


# ============================================================
# EDIT TRANSACTION
# ============================================================

@app.route("/edit_transaction/<int:id>", methods=["GET", "POST"])
def edit_transaction(id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    transaction = Transaction.query.filter_by(
        id=id,
        user_id=session["user_id"]
    ).first_or_404()

    if request.method == "POST":

        transaction.title = request.form["title"]
        transaction.amount = float(request.form["amount"])
        transaction.category = request.form["category"]
        transaction.type = request.form["type"]

        db.session.commit()

        return redirect(url_for("add_transaction"))

    return render_template(
        "edit_transaction.html",
        transaction=transaction
    )


# ============================================================
# DELETE TRANSACTION
# ============================================================

@app.route("/delete_transaction/<int:id>", methods=["POST"])
def delete_transaction(id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    transaction = Transaction.query.filter_by(
        id=id,
        user_id=session["user_id"]
    ).first_or_404()

    db.session.delete(transaction)
    db.session.commit()

    return redirect(url_for("add_transaction"))

@app.route("/logout")
def logout():

    session.clear()

    return redirect(url_for("login"))

@app.route("/budget", methods=["GET", "POST"])
def budget():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # =========================================================
    # CREATE / UPDATE BUDGET
    # =========================================================

    if request.method == "POST":

        try:

            amount = float(request.form.get("amount", 0))

            if amount <= 0:
                return redirect(url_for("budget"))

            existing_budget = Budget.query.filter_by(
                user_id=user_id
            ).first()

            if existing_budget:

                existing_budget.amount = amount
                existing_budget.month = "Current"

            else:

                new_budget = Budget(
                    amount=amount,
                    month="Current",
                    user_id=user_id
                )

                db.session.add(new_budget)

            db.session.commit()

        except (ValueError, TypeError):

            db.session.rollback()

        return redirect(url_for("budget"))

    # =========================================================
    # GET LATEST BUDGET
    # =========================================================

    budget = Budget.query.filter_by(
        user_id=user_id
    ).order_by(
        Budget.id.desc()
    ).first()

    # =========================================================
    # GET TRANSACTIONS
    # =========================================================

    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()

    # =========================================================
    # TOTAL INCOME
    # =========================================================

    total_income = sum(
        float(t.amount)
        for t in transactions
        if t.type == "Income"
    )

    # =========================================================
    # TOTAL EXPENSE
    # =========================================================

    total_expense = sum(
        float(t.amount)
        for t in transactions
        if t.type == "Expense"
    )

    # =========================================================
    # CURRENT BALANCE
    # =========================================================

    balance = total_income - total_expense

    # =========================================================
    # CATEGORY EXPENSES
    # =========================================================

    categories = {

        "Food": 0,
        "Travel": 0,
        "Shopping": 0,
        "Bills": 0,
        "Health": 0,
        "Entertainment": 0,
        "Others": 0

    }

    for transaction in transactions:

        if transaction.type != "Expense":
            continue

        category = transaction.category or "Others"

        if category in categories:

            categories[category] += float(
                transaction.amount
            )

        else:

            categories["Others"] += float(
                transaction.amount
            )

    # =========================================================
    # BUDGET AMOUNT
    # =========================================================

    budget_amount = 0

    if budget:

        budget_amount = float(
            budget.amount
        )

    # =========================================================
    # BUDGET USED
    # =========================================================

    budget_used = total_expense

    # =========================================================
    # REMAINING BUDGET
    # =========================================================

    if budget_amount > 0:

        budget_remaining = max(
            budget_amount - total_expense,
            0
        )

    else:

        budget_remaining = 0

    # =========================================================
    # BUDGET USAGE %
    # =========================================================

    percentage = 0

    if budget_amount > 0:

        percentage = (
            total_expense /
            budget_amount
        ) * 100

    progress_percentage = min(
        max(percentage, 0),
        100
    )

    # =========================================================
    # SAVINGS RATE
    # =========================================================

    savings_rate = 0

    if total_income > 0:

        savings_rate = (
            balance /
            total_income
        ) * 100

    # Prevent strange negative/over-100 display
    savings_rate = max(
        min(savings_rate, 100),
        0
    )

    # =========================================================
    # FINANCIAL STATUS
    # =========================================================

    if budget_amount == 0:

        financial_status = "No Budget Set"

        financial_status_class = "neutral"

    elif percentage >= 100:

        financial_status = "Budget Exceeded"

        financial_status_class = "danger"

    elif percentage >= 80:

        financial_status = "Budget Alert"

        financial_status_class = "warning"

    else:

        financial_status = "Budget Healthy"

        financial_status_class = "success"

    # =========================================================
    # TOP SPENDING CATEGORY
    # =========================================================

    top_category = "None"

    top_category_amount = 0

    expense_categories = {
        key: value
        for key, value in categories.items()
        if value > 0
    }

    if expense_categories:

        top_category = max(
            expense_categories,
            key=expense_categories.get
        )

        top_category_amount = (
            expense_categories[top_category]
        )

    # =========================================================
    # CATEGORY BUDGET LIMITS
    # =========================================================

    category_budgets = {

        "Food": 5000,
        "Travel": 3000,
        "Shopping": 4000,
        "Bills": 6000,
        "Health": 2000,
        "Entertainment": 2500,
        "Others": 2000

    }

    # =========================================================
    # CATEGORY PERCENTAGES
    # =========================================================

    category_percentages = {}

    for category, amount in categories.items():

        limit = category_budgets.get(
            category,
            2000
        )

        if limit > 0:

            category_percentages[category] = (
                amount / limit
            ) * 100

        else:

            category_percentages[category] = 0

    # =========================================================
    # CHART DATA
    # =========================================================

    category_labels = list(
        categories.keys()
    )

    category_values = list(
        categories.values()
    )

    # =========================================================
    # SAVINGS GOALS
    # =========================================================

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()

    goal_data = []

    for goal in goals:

        target = float(
            goal.target_amount or 0
        )

        saved = float(
            goal.saved_amount or 0
        )

        progress = 0

        if target > 0:

            progress = (
                saved / target
            ) * 100

        goal_data.append({

            "name": goal.name,

            "target": target,

            "saved": saved,

            "remaining": max(
                target - saved,
                0
            ),

            "progress": min(
                round(progress, 1),
                100
            )

        })

    # =========================================================
    # RECENT TRANSACTIONS
    # =========================================================

    recent_transactions = transactions[-5:]

    # =========================================================
    # AI RECOMMENDATION
    # =========================================================

    if budget_amount == 0:

        recommendation_title = (
            "Set Your Monthly Budget"
        )

        recommendation_text = (
            "Set a monthly budget to start "
            "tracking your financial performance."
        )

        recommendation_type = "info"

    elif percentage >= 100:

        recommendation_title = (
            "Budget Exceeded"
        )

        recommendation_text = (
            "Your expenses have crossed your "
            "monthly budget. Try reducing "
            "non-essential spending."
        )

        recommendation_type = "danger"

    elif percentage >= 80:

        recommendation_title = (
            "Budget Alert"
        )

        recommendation_text = (
            "You have used most of your monthly "
            "budget. Monitor your spending carefully."
        )

        recommendation_type = "warning"

    else:

        recommendation_title = (
            "Excellent Budget Management"
        )

        recommendation_text = (
            "Your spending is currently within "
            "your planned budget. Continue saving "
            "and investing wisely."
        )

        recommendation_type = "success"

    # =========================================================
    # RENDER
    # =========================================================

    return render_template(

        "budget.html",

        budget=budget,

        total_income=total_income,

        total_expense=total_expense,

        balance=balance,

        budget_amount=budget_amount,

        budget_used=budget_used,

        budget_remaining=budget_remaining,

        percentage=percentage,

        progress_percentage=progress_percentage,

        savings_rate=savings_rate,

        financial_status=financial_status,

        financial_status_class=financial_status_class,

        top_category=top_category,

        top_category_amount=top_category_amount,

        categories=categories,

        category_budgets=category_budgets,

        category_percentages=category_percentages,

        category_labels=json.dumps(
            category_labels
        ),

        category_values=json.dumps(
            category_values
        ),

        goals=goal_data,

        recent_transactions=recent_transactions,

        recommendation_title=recommendation_title,

        recommendation_text=recommendation_text,

        recommendation_type=recommendation_type,

        transactions=transactions

    )
# =========================================================
# INVESTMENT
# =========================================================

# =========================================================
# INVESTMENT
# =========================================================

# =========================================================
# INVESTMENT
# =========================================================

@app.route("/investment", methods=["GET", "POST"])
def investment():

    # -----------------------------------------------------
    # LOGIN CHECK
    # -----------------------------------------------------

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # =====================================================
    # ADD INVESTMENT
    # =====================================================

    if request.method == "POST":

        try:

            name = request.form.get("name", "").strip()
            category = request.form.get("category", "").strip()

            invested_amount = float(
                request.form.get("invested_amount", 0)
            )

            current_value = float(
                request.form.get("current_value", 0)
            )

            # -------------------------------------------------
            # VALIDATION
            # -------------------------------------------------

            if not name:
                return redirect(url_for("investment"))

            if not category:
                return redirect(url_for("investment"))

            if invested_amount <= 0:
                return redirect(url_for("investment"))

            if current_value < 0:
                return redirect(url_for("investment"))

            # -------------------------------------------------
            # CREATE INVESTMENT
            # -------------------------------------------------

            new_investment = Investment(
                name=name,
                category=category,
                invested_amount=invested_amount,
                current_value=current_value,
                user_id=user_id
            )

            db.session.add(new_investment)
            db.session.commit()

        except (ValueError, TypeError):

            db.session.rollback()

        return redirect(url_for("investment"))

    # =====================================================
    # GET INVESTMENTS
    # =====================================================

    investments = Investment.query.filter_by(
        user_id=user_id
    ).order_by(
        Investment.id.desc()
    ).all()

    # =====================================================
    # CONVERT DATABASE VALUES TO FLOAT
    # =====================================================
    #
    # This fixes the:
    #
    # ValueError:
    # Unknown format code 'f' for object of type 'str'
    #
    # =====================================================

    for investment_item in investments:

        try:
            investment_item.invested_amount = float(
                investment_item.invested_amount or 0
            )
        except (ValueError, TypeError):
            investment_item.invested_amount = 0.0

        try:
            investment_item.current_value = float(
                investment_item.current_value or 0
            )
        except (ValueError, TypeError):
            investment_item.current_value = 0.0

    # =====================================================
    # ASSET ALLOCATION
    # =====================================================

    asset_data = {}

    for investment_item in investments:

        category = investment_item.category or "Other"

        amount = float(
            investment_item.current_value
        )

        if category in asset_data:

            asset_data[category] += amount

        else:

            asset_data[category] = amount

    # -----------------------------------------------------
    # FORCE FLOAT VALUES
    # -----------------------------------------------------

    asset_labels = list(asset_data.keys())

    asset_values = [
        float(value)
        for value in asset_data.values()
    ]

    # =====================================================
    # TOTAL INVESTED
    # =====================================================

    total_invested = sum(
        float(item.invested_amount)
        for item in investments
    )

    # =====================================================
    # CURRENT PORTFOLIO VALUE
    # =====================================================

    total_value = sum(
        float(item.current_value)
        for item in investments
    )

    # =====================================================
    # PROFIT / LOSS
    # =====================================================

    profit = total_value - total_invested

    # =====================================================
    # ROI
    # =====================================================

    if total_invested > 0:

        roi = (
            profit /
            total_invested
        ) * 100

    else:

        roi = 0.0

    roi = round(float(roi), 2)

    # =====================================================
    # PROFIT STATUS
    # =====================================================

    if profit > 0:

        portfolio_status = "Profit"
        portfolio_status_class = "profit"

    elif profit < 0:

        portfolio_status = "Loss"
        portfolio_status_class = "loss"

    else:

        portfolio_status = "No Gain / Loss"
        portfolio_status_class = "neutral"

    # =====================================================
    # BEST INVESTMENT
    # =====================================================

    best_investment = None
    best_roi = None

    for item in investments:

        invested = float(
            item.invested_amount
        )

        current = float(
            item.current_value
        )

        if invested > 0:

            item_profit = current - invested

            item_roi = (
                item_profit /
                invested
            ) * 100

            if (
                best_investment is None
                or item_roi > best_roi
            ):

                best_investment = item
                best_roi = item_roi

    if best_roi is None:
        best_roi = 0.0

    best_roi = round(
        float(best_roi),
        2
    )

    # =====================================================
    # WORST INVESTMENT
    # =====================================================

    worst_investment = None
    worst_roi = None

    for item in investments:

        invested = float(
            item.invested_amount
        )

        current = float(
            item.current_value
        )

        if invested > 0:

            item_profit = current - invested

            item_roi = (
                item_profit /
                invested
            ) * 100

            if (
                worst_investment is None
                or item_roi < worst_roi
            ):

                worst_investment = item
                worst_roi = item_roi

    if worst_roi is None:
        worst_roi = 0.0

    worst_roi = round(
        float(worst_roi),
        2
    )

    # =====================================================
    # DIVERSIFICATION
    # =====================================================

    number_of_assets = len(
        asset_labels
    )

    if number_of_assets >= 5:

        diversification_status = "Well Diversified"

    elif number_of_assets >= 3:

        diversification_status = "Moderately Diversified"

    elif number_of_assets > 0:

        diversification_status = "Low Diversification"

    else:

        diversification_status = "No Investments"

    # =====================================================
    # RENDER TEMPLATE
    # =====================================================

    return render_template(

        "investment.html",

        investments=investments,

        total_invested=float(
            total_invested
        ),

        total_value=float(
            total_value
        ),

        profit=float(
            profit
        ),

        roi=float(
            roi
        ),

        asset_labels=asset_labels,

        asset_values=asset_values,

        portfolio_status=portfolio_status,

        portfolio_status_class=portfolio_status_class,

        best_investment=best_investment,

        best_roi=float(
            best_roi
        ),

        worst_investment=worst_investment,

        worst_roi=float(
            worst_roi
        ),

        number_of_assets=number_of_assets,

        diversification_status=diversification_status
    )


# =========================================================
# EDIT INVESTMENT
# =========================================================

@app.route(
    "/edit_investment/<int:id>",
    methods=["GET", "POST"]
)
def edit_investment(id):

    # -----------------------------------------------------
    # LOGIN CHECK
    # -----------------------------------------------------

    if "user_id" not in session:
        return redirect(url_for("login"))

    # -----------------------------------------------------
    # GET USER INVESTMENT
    # -----------------------------------------------------

    investment = Investment.query.filter_by(
        id=id,
        user_id=session["user_id"]
    ).first_or_404()

    # =====================================================
    # UPDATE INVESTMENT
    # =====================================================

    if request.method == "POST":

        try:

            name = request.form.get(
                "name",
                ""
            ).strip()

            category = request.form.get(
                "category",
                ""
            ).strip()

            invested_amount = float(
                request.form.get(
                    "invested_amount",
                    0
                )
            )

            current_value = float(
                request.form.get(
                    "current_value",
                    0
                )
            )

            # -------------------------------------------------
            # VALIDATION
            # -------------------------------------------------

            if not name:

                return redirect(
                    url_for(
                        "edit_investment",
                        id=id
                    )
                )

            if not category:

                return redirect(
                    url_for(
                        "edit_investment",
                        id=id
                    )
                )

            if invested_amount <= 0:

                return redirect(
                    url_for(
                        "edit_investment",
                        id=id
                    )
                )

            if current_value < 0:

                return redirect(
                    url_for(
                        "edit_investment",
                        id=id
                    )
                )

            # -------------------------------------------------
            # UPDATE
            # -------------------------------------------------

            investment.name = name

            investment.category = category

            investment.invested_amount = invested_amount

            investment.current_value = current_value

            db.session.commit()

            return redirect(
                url_for("investment")
            )

        except (ValueError, TypeError):

            db.session.rollback()

    # =====================================================
    # EDIT PAGE
    # =====================================================

    return render_template(
        "edit_investment.html",
        investment=investment
    )


# =========================================================
# DELETE INVESTMENT
# =========================================================

@app.route("/delete_investment/<int:id>", methods=["POST"])
def delete_investment(id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    investment = Investment.query.get_or_404(id)

    if investment.user_id != session["user_id"]:
        return redirect(url_for("investment"))

    db.session.delete(investment)
    db.session.commit()

    flash("Investment deleted successfully.", "success")

    return redirect(url_for("investment"))

# ============================================================
# FINANCIAL GOALS
# ============================================================

@app.route("/goals", methods=["GET", "POST"])
def goals():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # -----------------------------
    # ADD NEW GOAL
    # -----------------------------
    if request.method == "POST":

        name = request.form.get("name", "").strip()

        target_amount = request.form.get("target_amount", 0)
        saved_amount = request.form.get("saved_amount", 0)

        try:
            target_amount = float(target_amount)
            saved_amount = float(saved_amount)
        except ValueError:
            flash("Please enter valid amounts.", "error")
            return redirect(url_for("goals"))

        if not name:
            flash("Please enter a goal name.", "error")
            return redirect(url_for("goals"))

        if target_amount <= 0:
            flash("Target amount must be greater than 0.", "error")
            return redirect(url_for("goals"))

        if saved_amount < 0:
            flash("Saved amount cannot be negative.", "error")
            return redirect(url_for("goals"))

        goal = FinancialGoal(
            user_id=user_id,
            name=name,
            target_amount=target_amount,
            saved_amount=saved_amount
        )

        db.session.add(goal)
        db.session.commit()

        flash("Financial goal created successfully!", "success")

        return redirect(url_for("goals"))

    # -----------------------------
    # GET ALL USER GOALS
    # -----------------------------
    goals_list = FinancialGoal.query.filter_by(
        user_id=user_id
    ).order_by(
        FinancialGoal.id.desc()
    ).all()

    # -----------------------------
    # CALCULATE SUMMARY
    # -----------------------------

    total_goals = len(goals_list)

    total_saved = sum(
        float(g.saved_amount or 0)
        for g in goals_list
    )

    total_target = sum(
        float(g.target_amount or 0)
        for g in goals_list
    )

    # Completed = saved >= target
    completed_goals = sum(
        1
        for g in goals_list
        if float(g.saved_amount or 0) >= float(g.target_amount or 0)
    )

    # Remaining goals
    active_goals = total_goals - completed_goals

    # Overall progress
    overall_progress = (
        (total_saved / total_target) * 100
        if total_target > 0
        else 0
    )

    # Never allow progress above 100
    overall_progress = min(overall_progress, 100)

    return render_template(
        "goals.html",
        goals=goals_list,
        total_goals=total_goals,
        total_saved=total_saved,
        total_target=total_target,
        completed_goals=completed_goals,
        active_goals=active_goals,
        overall_progress=overall_progress
    )


# ============================================================
# EDIT GOAL
# ============================================================

@app.route("/edit_goal/<int:id>", methods=["GET", "POST"])
def edit_goal(id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    goal = FinancialGoal.query.get_or_404(id)

    # Security: only owner can edit
    if goal.user_id != session["user_id"]:
        flash("You are not authorized to edit this goal.", "error")
        return redirect(url_for("goals"))

    # -----------------------------
    # UPDATE GOAL
    # -----------------------------
    if request.method == "POST":

        name = request.form.get("name", "").strip()

        try:
            target_amount = float(
                request.form.get("target_amount", 0)
            )

            saved_amount = float(
                request.form.get("saved_amount", 0)
            )

        except ValueError:

            flash("Please enter valid amounts.", "error")

            return redirect(
                url_for("edit_goal", id=id)
            )

        if not name:
            flash("Goal name cannot be empty.", "error")

            return redirect(
                url_for("edit_goal", id=id)
            )

        if target_amount <= 0:

            flash(
                "Target amount must be greater than 0.",
                "error"
            )

            return redirect(
                url_for("edit_goal", id=id)
            )

        if saved_amount < 0:

            flash(
                "Saved amount cannot be negative.",
                "error"
            )

            return redirect(
                url_for("edit_goal", id=id)
            )

        goal.name = name
        goal.target_amount = target_amount
        goal.saved_amount = saved_amount

        db.session.commit()

        flash(
            "Financial goal updated successfully!",
            "success"
        )

        return redirect(url_for("goals"))

    # -----------------------------
    # SHOW EDIT PAGE
    # -----------------------------

    return render_template(
        "edit_goal.html",
        goal=goal
    )


# ============================================================
# DELETE GOAL
# ============================================================

@app.route("/delete_goal/<int:id>", methods=["POST"])
def delete_goal(id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    goal = FinancialGoal.query.get_or_404(id)

    # Security: only owner can delete
    if goal.user_id != session["user_id"]:

        flash(
            "You are not authorized to delete this goal.",
            "error"
        )

        return redirect(url_for("goals"))

    db.session.delete(goal)

    db.session.commit()

    flash(
        "Financial goal deleted successfully!",
        "success"
    )

    return redirect(url_for("goals"))
@app.route("/profile", methods=["GET", "POST"])
def profile():

    # =========================================================
    # LOGIN CHECK
    # =========================================================

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # =========================================================
    # GET USER
    # =========================================================

    user = User.query.get(user_id)

    if not user:
        session.clear()
        return redirect(url_for("login"))

    # =========================================================
    # UPDATE PROFILE
    # =========================================================

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip()

        # =====================================================
        # VALIDATE NAME
        # =====================================================

        if not name:

            flash(
                "Name cannot be empty.",
                "error"
            )

            return redirect(
                url_for("profile")
            )

        # =====================================================
        # VALIDATE EMAIL
        # =====================================================

        if not email:

            flash(
                "Email cannot be empty.",
                "error"
            )

            return redirect(
                url_for("profile")
            )

        # =====================================================
        # CHECK DUPLICATE EMAIL
        # =====================================================

        existing_user = User.query.filter(
            User.email == email,
            User.id != user_id
        ).first()

        if existing_user:

            flash(
                "This email is already registered.",
                "error"
            )

            return redirect(
                url_for("profile")
            )

        # =====================================================
        # UPDATE NAME AND EMAIL
        # =====================================================

        user.name = name
        user.email = email

        # =====================================================
        # PROFILE IMAGE UPLOAD
        # =====================================================

        profile_image = request.files.get(
            "profile_image"
        )

        if profile_image and profile_image.filename:

            # -------------------------------------------------
            # ALLOWED IMAGE TYPES
            # -------------------------------------------------

            allowed_extensions = {
                "png",
                "jpg",
                "jpeg",
                "webp"
            }

            original_filename = secure_filename(
                profile_image.filename
            )

            if "." not in original_filename:

                flash(
                    "Invalid profile image.",
                    "error"
                )

                return redirect(
                    url_for("profile")
                )

            extension = original_filename.rsplit(
                ".",
                1
            )[1].lower()

            # -------------------------------------------------
            # CHECK EXTENSION
            # -------------------------------------------------

            if extension not in allowed_extensions:

                flash(
                    "Only JPG, JPEG, PNG and WEBP images are allowed.",
                    "error"
                )

                return redirect(
                    url_for("profile")
                )

            # -------------------------------------------------
            # UPLOAD DIRECTORY
            # -------------------------------------------------

            upload_folder = os.path.join(
                app.root_path,
                "static",
                "uploads"
            )

            os.makedirs(
                upload_folder,
                exist_ok=True
            )

            # -------------------------------------------------
            # DELETE OLD PROFILE IMAGE
            # -------------------------------------------------

            if user.profile_image:

                old_image_path = os.path.join(
                    upload_folder,
                    user.profile_image
                )

                if os.path.exists(
                    old_image_path
                ):

                    try:

                        os.remove(
                            old_image_path
                        )

                    except Exception:

                        pass

            # -------------------------------------------------
            # CREATE UNIQUE FILE NAME
            # -------------------------------------------------

            new_filename = (
                str(uuid.uuid4())
                + "."
                + extension
            )

            # -------------------------------------------------
            # COMPLETE FILE PATH
            # -------------------------------------------------

            file_path = os.path.join(
                upload_folder,
                new_filename
            )

            # -------------------------------------------------
            # SAVE IMAGE
            # -------------------------------------------------

            profile_image.save(
                file_path
            )

            # -------------------------------------------------
            # SAVE FILE NAME TO DATABASE
            # -------------------------------------------------

            user.profile_image = new_filename

        # =====================================================
        # SAVE PROFILE
        # =====================================================

        try:

            db.session.commit()

            flash(
                "Profile updated successfully!",
                "success"
            )

        except Exception as e:

            db.session.rollback()

            flash(
                "Unable to update profile. Please try again.",
                "error"
            )

            print(
                "Profile update error:",
                e
            )

        return redirect(
            url_for("profile")
        )

    # =========================================================
    # TRANSACTIONS
    # =========================================================

    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()

    # =========================================================
    # TOTAL INCOME
    # =========================================================

    income = sum(
        float(t.amount or 0)
        for t in transactions
        if t.type == "Income"
    )

    # =========================================================
    # TOTAL EXPENSE
    # =========================================================

    expense = sum(
        float(t.amount or 0)
        for t in transactions
        if t.type == "Expense"
    )

    # =========================================================
    # BALANCE
    # =========================================================

    balance = income - expense

    # =========================================================
    # SAVINGS RATE
    # =========================================================

    if income > 0:

        savings_rate = (
            balance / income
        ) * 100

        savings_rate = max(
            savings_rate,
            0
        )

    else:

        savings_rate = 0

    # =========================================================
    # INVESTMENTS
    # =========================================================

    investments = Investment.query.filter_by(
        user_id=user_id
    ).all()

    investment = sum(
        float(i.current_value or 0)
        for i in investments
    )

    investment_count = len(
        investments
    )

    # =========================================================
    # FINANCIAL GOALS
    # =========================================================

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()

    goal_count = len(
        goals
    )

    # =========================================================
    # COMPLETED GOALS
    # =========================================================

    completed_goals = 0

    for goal in goals:

        target = float(
            goal.target_amount or 0
        )

        saved = float(
            goal.saved_amount or 0
        )

        if target > 0 and saved >= target:

            completed_goals += 1

    # =========================================================
    # TOTAL GOAL TARGET
    # =========================================================

    total_goal_target = sum(
        float(g.target_amount or 0)
        for g in goals
    )

    # =========================================================
    # TOTAL GOAL SAVED
    # =========================================================

    total_goal_saved = sum(
        float(g.saved_amount or 0)
        for g in goals
    )

    # =========================================================
    # GOAL PROGRESS
    # =========================================================

    if total_goal_target > 0:

        goal_progress = (
            total_goal_saved /
            total_goal_target
        ) * 100

        goal_progress = min(
            goal_progress,
            100
        )

    else:

        goal_progress = 0

    # =========================================================
    # FINANCIAL STATUS
    # =========================================================

    if savings_rate >= 30:

        financial_status = "Excellent"

        financial_status_message = (
            "You are maintaining a strong savings habit."
        )

    elif savings_rate >= 20:

        financial_status = "Healthy"

        financial_status_message = (
            "Your savings rate is at a healthy level."
        )

    elif savings_rate > 0:

        financial_status = "Building"

        financial_status_message = (
            "Keep improving your savings rate."
        )

    else:

        financial_status = "Needs Attention"

        financial_status_message = (
            "Try reducing expenses and increasing savings."
        )

    # =========================================================
    # ACHIEVEMENTS
    # =========================================================

    achievements = []

    # =====================================================
    # GOAL SETTER
    # =====================================================

    if goal_count > 0:

        achievements.append({

            "icon": "🎯",

            "title": "Goal Setter",

            "message":
                "You have created financial goals.",

            "status": "Unlocked"

        })

    else:

        achievements.append({

            "icon": "🎯",

            "title": "Goal Setter",

            "message":
                "Create your first financial goal.",

            "status": "Locked"

        })

    # =====================================================
    # SAVER
    # =====================================================

    if balance > 0:

        achievements.append({

            "icon": "💰",

            "title": "Saver",

            "message":
                "You are maintaining positive savings.",

            "status": "Unlocked"

        })

    else:

        achievements.append({

            "icon": "💰",

            "title": "Saver",

            "message":
                "Start building your savings.",

            "status": "Locked"

        })

    # =====================================================
    # EXPENSE TRACKER
    # =====================================================

    if len(transactions) > 0:

        achievements.append({

            "icon": "📊",

            "title": "Expense Tracker",

            "message":
                "You are tracking your financial activity.",

            "status": "Unlocked"

        })

    else:

        achievements.append({

            "icon": "📊",

            "title": "Expense Tracker",

            "message":
                "Add transactions to unlock this achievement.",

            "status": "Locked"

        })

    # =====================================================
    # INVESTOR
    # =====================================================

    if investment_count > 0:

        achievements.append({

            "icon": "📈",

            "title": "Investor",

            "message":
                "You have started building investments.",

            "status": "Unlocked"

        })

    else:

        achievements.append({

            "icon": "📈",

            "title": "Investor",

            "message":
                "Start investing to build long-term wealth.",

            "status": "Locked"

        })

    # =====================================================
    # AI USER
    # =====================================================

    achievements.append({

        "icon": "🤖",

        "title": "AI User",

        "message":
            "Use the AI Finance Assistant for insights.",

        "status": "Unlocked"

    })

    # =========================================================
    # PROFILE COMPLETION
    # =========================================================

    profile_completion = 0

    if user.name:

        profile_completion += 40

    if user.email:

        profile_completion += 30

    if user.profile_image:

        profile_completion += 30

    # =========================================================
    # SECURITY
    # =========================================================

    security_status = "Protected"

    security_message = (
        "Your account has password protection enabled."
    )

    if not user.password:

        security_status = "Needs Attention"

        security_message = (
            "Please configure a secure password."
        )

    # =========================================================
    # ACTIVITY
    # =========================================================

    transaction_count = len(
        transactions
    )

    # =========================================================
    # NOTIFICATIONS
    # =========================================================

    notification_count = Notification.query.filter_by(
        user_id=user_id
    ).count()

    # =========================================================
    # BUDGET
    # =========================================================

    budgets = Budget.query.filter_by(
        user_id=user_id
    ).all()

    total_budget = sum(
        float(b.amount or 0)
        for b in budgets
    )

    # =========================================================
    # PROFILE LEVEL
    # =========================================================

    if (
        goal_count >= 3
        and investment_count >= 2
        and transaction_count >= 10
    ):

        profile_level = "Advanced Planner"

    elif (
        goal_count > 0
        or investment_count > 0
        or transaction_count > 0
    ):

        profile_level = "Smart Planner"

    else:

        profile_level = "Getting Started"

    # =========================================================
    # RENDER PROFILE
    # =========================================================

    return render_template(

        "profile.html",

        user=user,

        income=round(
            income,
            2
        ),

        expense=round(
            expense,
            2
        ),

        investment=round(
            investment,
            2
        ),

        balance=round(
            balance,
            2
        ),

        savings_rate=round(
            savings_rate,
            1
        ),

        goal_count=goal_count,

        completed_goals=completed_goals,

        total_goal_target=round(
            total_goal_target,
            2
        ),

        total_goal_saved=round(
            total_goal_saved,
            2
        ),

        goal_progress=round(
            goal_progress,
            1
        ),

        financial_status=financial_status,

        financial_status_message=(
            financial_status_message
        ),

        achievements=achievements,

        profile_completion=profile_completion,

        security_status=security_status,

        security_message=security_message,

        profile_level=profile_level,

        transaction_count=transaction_count,

        investment_count=investment_count,

        notification_count=notification_count,

        total_budget=round(
            total_budget,
            2
        )

    )
@app.route("/download_report")
def download_report():

    if "user_id" not in session:
        return redirect(url_for("login"))



    transactions = Transaction.query.filter_by(
        user_id=session["user_id"]
    ).all()



    income = sum(
        t.amount
        for t in transactions
        if t.type=="Income"
    )



    expense = sum(
        t.amount
        for t in transactions
        if t.type=="Expense"
    )



    balance = income - expense



    investments = Investment.query.filter_by(
        user_id=session["user_id"]
    ).all()



    total_investment = sum(
        i.current_value
        for i in investments
    )



    profit = sum(
        i.current_value - i.invested_amount
        for i in investments
    )



    filename = "finance_report.pdf"



    generate_pdf(

        filename,

        session["name"],

        income,

        expense,

        balance,

        total_investment,

        profit

    )



    return send_file(
        filename,
        as_attachment=True
    )
@app.route("/notifications")
def notifications():

    # =========================================================
    # LOGIN CHECK
    # =========================================================

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    notifications = []

    # =========================================================
    # CURRENT DATE
    # =========================================================

    from datetime import datetime

    now = datetime.now()

    # =========================================================
    # HELPER FUNCTION
    # =========================================================

    def add_notification(
        icon,
        title,
        message,
        category="General",
        priority="Info",
        action_url=None,
        action_text=None
    ):

        notifications.append({

            "icon": icon,

            "title": title,

            "message": message,

            "category": category,

            "priority": priority,

            "action_url": action_url,

            "action_text": action_text,

            "time": now.strftime("%d %b %Y, %I:%M %p")

        })

    # =========================================================
    # GET TRANSACTIONS
    # =========================================================

    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()

    # =========================================================
    # INCOME
    # =========================================================

    income = sum(
        float(t.amount or 0)
        for t in transactions
        if t.type == "Income"
    )

    # =========================================================
    # EXPENSE
    # =========================================================

    expense = sum(
        float(t.amount or 0)
        for t in transactions
        if t.type == "Expense"
    )

    # =========================================================
    # SAVINGS
    # =========================================================

    savings = income - expense

    # =========================================================
    # SAVINGS RATE
    # =========================================================

    if income > 0:

        savings_rate = (
            savings / income
        ) * 100

    else:

        savings_rate = 0

    # =========================================================
    # 🚨 EMERGENCY SAVINGS ALERT
    # =========================================================

    if savings < 0:

        add_notification(

            "🚨",

            "Emergency: Negative Savings",

            (
                f"Your expenses are ₹{abs(savings):,.2f} higher "
                f"than your income. This requires immediate attention."
            ),

            "Emergency",

            "Emergency",

            "/spending_analysis",

            "Review Spending"

        )

    elif income > 0 and savings_rate < 10:

        add_notification(

            "🚨",

            "Emergency: Very Low Savings",

            (
                f"Your current savings rate is only "
                f"{savings_rate:.1f}%. Try to reduce unnecessary "
                f"expenses and increase your savings."
            ),

            "Savings",

            "Emergency",

            "/spending_analysis",

            "Review Expenses"

        )

    # =========================================================
    # LOW SAVINGS ALERT
    # =========================================================

    if 0 <= savings < 5000:

        add_notification(

            "💰",

            "Low Savings",

            (
                f"Your current savings are ₹{savings:,.2f}. "
                "Consider saving more by reducing unnecessary expenses."
            ),

            "Savings",

            "Warning",

            "/savings_planner",

            "Open Savings Planner"

        )

    elif savings >= 5000:

        add_notification(

            "✅",

            "Good Savings",

            (
                f"You have saved ₹{savings:,.2f}. "
                "Keep maintaining your savings habit."
            ),

            "Savings",

            "Success",

            "/savings_planner",

            "View Savings"

        )

    # =========================================================
    # SAVINGS RATE ALERT
    # =========================================================

    if income > 0:

        if savings_rate < 20:

            add_notification(

                "⚠️",

                "Savings Rate Below Target",

                (
                    f"Your savings rate is {savings_rate:.1f}%. "
                    "A savings rate of 20% or more is recommended "
                    "for stronger financial stability."
                ),

                "Savings",

                "Warning",

                "/savings_planner",

                "Improve Savings"

            )

        else:

            add_notification(

                "🎉",

                "Healthy Savings Rate",

                (
                    f"Excellent! You are saving "
                    f"{savings_rate:.1f}% of your income."
                ),

                "Savings",

                "Success",

                "/savings_planner",

                "View Savings"

            )

    # =========================================================
    # BUDGET
    # =========================================================

    budget = Budget.query.filter_by(
        user_id=user_id
    ).first()

    if budget:

        budget_amount = float(
            budget.amount or 0
        )

        # -----------------------------------------------------
        # EMERGENCY BUDGET
        # -----------------------------------------------------

        if budget_amount > 0 and expense > budget_amount:

            exceeded = expense - budget_amount

            add_notification(

                "🚨",

                "Emergency: Budget Exceeded",

                (
                    f"Your expenses have exceeded your budget by "
                    f"₹{exceeded:,.2f}. Reduce spending immediately."
                ),

                "Budget",

                "Emergency",

                "/budget",

                "Review Budget"

            )

        # -----------------------------------------------------
        # 90% WARNING
        # -----------------------------------------------------

        elif budget_amount > 0 and expense >= budget_amount * 0.90:

            used_percentage = (
                expense / budget_amount
            ) * 100

            add_notification(

                "🔴",

                "Critical Budget Warning",

                (
                    f"You have used {used_percentage:.1f}% of your "
                    "monthly budget. Only a small amount remains."
                ),

                "Budget",

                "Warning",

                "/budget",

                "View Budget"

            )

        # -----------------------------------------------------
        # 80% WARNING
        # -----------------------------------------------------

        elif budget_amount > 0 and expense >= budget_amount * 0.80:

            used_percentage = (
                expense / budget_amount
            ) * 100

            add_notification(

                "⚠️",

                "Budget Warning",

                (
                    f"You have used {used_percentage:.1f}% of your "
                    "monthly budget."
                ),

                "Budget",

                "Warning",

                "/budget",

                "View Budget"

            )

        # -----------------------------------------------------
        # GOOD BUDGET
        # -----------------------------------------------------

        else:

            add_notification(

                "✅",

                "Budget Status",

                "Your spending is currently within your planned budget.",

                "Budget",

                "Success",

                "/budget",

                "View Budget"

            )

    else:

        add_notification(

            "📊",

            "Create a Budget",

            (
                "You have not created a monthly budget yet. "
                "Creating one can help control your spending."
            ),

            "Budget",

            "Info",

            "/budget",

            "Create Budget"

        )

    # =========================================================
    # HIGH SPENDING ALERT
    # =========================================================

    if income > 0:

        spending_percentage = (
            expense / income
        ) * 100

        # -----------------------------------------------------
        # EMERGENCY
        # -----------------------------------------------------

        if spending_percentage > 100:

            add_notification(

                "🚨",

                "Emergency: Spending Above Income",

                (
                    f"You have spent {spending_percentage:.1f}% "
                    "of your income. Your expenses are higher "
                    "than your earnings."
                ),

                "Spending",

                "Emergency",

                "/spending_analysis",

                "Analyze Spending"

            )

        # -----------------------------------------------------
        # CRITICAL
        # -----------------------------------------------------

        elif spending_percentage >= 90:

            add_notification(

                "🔴",

                "Critical Spending Level",

                (
                    f"You have spent {spending_percentage:.1f}% "
                    "of your income. Reduce discretionary spending."
                ),

                "Spending",

                "Warning",

                "/spending_analysis",

                "Analyze Spending"

            )

        # -----------------------------------------------------
        # HIGH SPENDING
        # -----------------------------------------------------

        elif spending_percentage >= 80:

            add_notification(

                "⚠️",

                "High Spending",

                (
                    f"You have spent {spending_percentage:.1f}% "
                    "of your income."
                ),

                "Spending",

                "Warning",

                "/spending_analysis",

                "Analyze Spending"

            )

        else:

            add_notification(

                "📊",

                "Spending Analysis",

                (
                    f"Your spending is {spending_percentage:.1f}% "
                    "of your recorded income."
                ),

                "Spending",

                "Info",

                "/spending_analysis",

                "View Analysis"

            )

    # =========================================================
    # INVESTMENTS
    # =========================================================

    investments = Investment.query.filter_by(
        user_id=user_id
    ).all()

    if investments:

        for investment in investments:

            invested = float(
                investment.invested_amount or 0
            )

            current = float(
                investment.current_value or 0
            )

            profit = current - invested

            # -------------------------------------------------
            # LARGE LOSS
            # -------------------------------------------------

            if invested > 0:

                loss_percentage = (
                    profit / invested
                ) * 100

            else:

                loss_percentage = 0

            if loss_percentage <= -20:

                add_notification(

                    "🚨",

                    "Emergency Investment Loss",

                    (
                        f"{investment.name} has fallen by "
                        f"{abs(loss_percentage):.1f}% "
                        f"(₹{abs(profit):,.2f}). "
                        "Review this investment carefully."
                    ),

                    "Investment",

                    "Emergency",

                    "/investment",

                    "Review Investment"

                )

            # -------------------------------------------------
            # NORMAL LOSS
            # -------------------------------------------------

            elif profit < 0:

                add_notification(

                    "📉",

                    "Investment Loss",

                    (
                        f"{investment.name} has decreased by "
                        f"₹{abs(profit):,.2f}."
                    ),

                    "Investment",

                    "Warning",

                    "/investment",

                    "View Investments"

                )

            # -------------------------------------------------
            # PROFIT
            # -------------------------------------------------

            elif profit > 0:

                add_notification(

                    "📈",

                    "Investment Growth",

                    (
                        f"{investment.name} generated "
                        f"₹{profit:,.2f} profit."
                    ),

                    "Investment",

                    "Success",

                    "/investment",

                    "View Investments"

                )

            # -------------------------------------------------
            # NO CHANGE
            # -------------------------------------------------

            else:

                add_notification(

                    "📊",

                    "Investment Update",

                    (
                        f"{investment.name} currently has "
                        "no change in value."
                    ),

                    "Investment",

                    "Info",

                    "/investment",

                    "View Investment"

                )

    else:

        add_notification(

            "📈",

            "Investment Reminder",

            (
                "You currently have no investments. "
                "Consider learning about suitable long-term "
                "investment options."
            ),

            "Investment",

            "Info",

            "/investment",

            "Explore Investments"

        )

    # =========================================================
    # FINANCIAL GOALS
    # =========================================================

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()

    if goals:

        for goal in goals:

            target = float(
                goal.target_amount or 0
            )

            saved = float(
                goal.saved_amount or 0
            )

            if target > 0:

                progress = (
                    saved / target
                ) * 100

            else:

                progress = 0

            progress = min(
                progress,
                100
            )

            # -------------------------------------------------
            # COMPLETED
            # -------------------------------------------------

            if progress >= 100:

                add_notification(

                    "🎯",

                    "Goal Completed",

                    (
                        f"Congratulations! Your '{goal.name}' "
                        "financial goal has been completed."
                    ),

                    "Goal",

                    "Success",

                    "/goals",

                    "View Goals"

                )

            # -------------------------------------------------
            # 90%+
            # -------------------------------------------------

            elif progress >= 90:

                add_notification(

                    "🚀",

                    "Goal Almost Completed",

                    (
                        f"Your '{goal.name}' goal is "
                        f"{progress:.1f}% complete. "
                        "You are almost there!"
                    ),

                    "Goal",

                    "Success",

                    "/savings_planner",

                    "View Savings Plan"

                )

            # -------------------------------------------------
            # 75%+
            # -------------------------------------------------

            elif progress >= 75:

                add_notification(

                    "🔥",

                    "Goal Progress",

                    (
                        f"Your '{goal.name}' goal is "
                        f"{progress:.1f}% complete."
                    ),

                    "Goal",

                    "Info",

                    "/savings_planner",

                    "View Goal"

                )

            # -------------------------------------------------
            # LOW PROGRESS
            # -------------------------------------------------

            elif progress < 25:

                add_notification(

                    "⚠️",

                    "Goal Needs Attention",

                    (
                        f"Your '{goal.name}' goal is only "
                        f"{progress:.1f}% complete. "
                        "Try increasing your savings contribution."
                    ),

                    "Goal",

                    "Warning",

                    "/savings_planner",

                    "Improve Goal"

                )

            # -------------------------------------------------
            # NORMAL
            # -------------------------------------------------

            else:

                add_notification(

                    "🎯",

                    "Goal Reminder",

                    (
                        f"Continue saving regularly for "
                        f"'{goal.name}'. "
                        f"Current progress: {progress:.1f}%."
                    ),

                    "Goal",

                    "Info",

                    "/savings_planner",

                    "View Goal"

                )

    else:

        add_notification(

            "🎯",

            "Create Financial Goal",

            (
                "You do not have any financial goals yet. "
                "Create a goal to start your savings journey."
            ),

            "Goal",

            "Info",

            "/goals",

            "Create Goal"

        )

    # =========================================================
    # GENERAL FINANCIAL HEALTH
    # =========================================================

    add_notification(

        "❤️",

        "Financial Health Check",

        (
            "Review your financial health regularly to understand "
            "your savings, spending and overall financial stability."
        ),

        "Financial Health",

        "Info",

        "/financial_health",

        "Check Financial Health"

    )

    # =========================================================
    # EXPENSE TRACKING REMINDER
    # =========================================================

    add_notification(

        "📝",

        "Expense Tracking Reminder",

        (
            "Keep updating your daily transactions for more accurate "
            "financial insights and predictions."
        ),

        "General",

        "Info",

        "/add_transaction",

        "Add Transaction"

    )

    # =========================================================
    # MONTHLY REPORT
    # =========================================================

    add_notification(

        "📅",

        "Monthly Financial Review",

        (
            "Review your income, expenses, savings, investments "
            "and goals to stay financially organized."
        ),

        "Report",

        "Info",

        "/dashboard",

        "View Dashboard"

    )

    # =========================================================
    # CALCULATE SUMMARY COUNTS
    # =========================================================

    total_notifications = len(
        notifications
    )

    emergency_count = sum(
        1
        for n in notifications
        if n["priority"] == "Emergency"
    )

    warning_count = sum(
        1
        for n in notifications
        if n["priority"] == "Warning"
    )

    success_count = sum(
        1
        for n in notifications
        if n["priority"] == "Success"
    )

    info_count = sum(
        1
        for n in notifications
        if n["priority"] == "Info"
    )

    # =========================================================
    # CATEGORY COUNTS
    # =========================================================

    investment_count = sum(
        1
        for n in notifications
        if n["category"] == "Investment"
    )

    budget_count = sum(
        1
        for n in notifications
        if n["category"] == "Budget"
    )

    goal_count = sum(
        1
        for n in notifications
        if n["category"] == "Goal"
    )

    savings_count = sum(
        1
        for n in notifications
        if n["category"] == "Savings"
    )

    # =========================================================
    # SORT
    # EMERGENCY FIRST
    # =========================================================

    priority_order = {

        "Emergency": 0,

        "Warning": 1,

        "Success": 2,

        "Info": 3

    }

    notifications.sort(

        key=lambda x:
        priority_order.get(
            x["priority"],
            4
        )

    )

    # =========================================================
    # RENDER
    # =========================================================

    return render_template(

        "notifications.html",

        notifications=notifications,

        total_notifications=total_notifications,

        emergency_count=emergency_count,

        warning_count=warning_count,

        success_count=success_count,

        info_count=info_count,

        investment_count=investment_count,

        budget_count=budget_count,

        goal_count=goal_count,

        savings_count=savings_count,

        income=round(income, 2),

        expense=round(expense, 2),

        savings=round(savings, 2),

        savings_rate=round(savings_rate, 1)

    )
@app.route("/change_password", methods=["GET","POST"])
def change_password():

    if "user_id" not in session:
        return redirect(url_for("login"))


    user = User.query.get(
        session["user_id"]
    )


    if request.method == "POST":


        old_password = request.form["old_password"]

        new_password = request.form["new_password"]

        confirm_password = request.form["confirm_password"]



    if not check_password_hash(
        user.password,
        old_password
):

            return "Old password is incorrect"



    if new_password != confirm_password:

            return "Passwords do not match"



    user.password = generate_password_hash(
    new_password
)


    db.session.commit()



    return redirect(
            url_for("profile")
        )



    return render_template(
        "change_password.html"
    )
@app.route("/spending_analysis")
def spending_analysis():

    if "user_id" not in session:
        return redirect(url_for("login"))

    transactions = Transaction.query.filter_by(
        user_id=session["user_id"]
    ).all()

    expense_data = {}

    total_expense = 0
    budget = Budget.query.filter_by(
    user_id=session["user_id"]
).first()

    for t in transactions:

        if t.type == "Expense":

            total_expense += t.amount

            if t.category in expense_data:
                expense_data[t.category] += t.amount
            else:
                expense_data[t.category] = t.amount

    labels = list(expense_data.keys())

    values = list(expense_data.values())
    budget_amount = 0

    if budget:
        budget_amount = budget.amount


    remaining = max(
        budget_amount - total_expense,
        0
    )

    highest_category = ""

    highest_amount = 0

    if expense_data:

        highest_category = max(
            expense_data,
            key=expense_data.get
        )

        highest_amount = expense_data[highest_category]

    return render_template(

        "spending_analysis.html",

        total_expense=total_expense,

        labels=labels,

        values=values,

        expense_data=expense_data,

        highest_category=highest_category,

        highest_amount=highest_amount,
            budget=budget,

    remaining=remaining

    )

@app.route("/financial_health")
def financial_health():

    if "user_id" not in session:
        return redirect(url_for("login"))


    user_id = session["user_id"]


    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()



    # Income Calculation

    income = sum(
        t.amount for t in transactions
        if t.type == "Income"
    )



    # Expense Calculation

    expense = sum(
        t.amount for t in transactions
        if t.type == "Expense"
    )



    # Savings

    savings = income - expense



    # Investment Calculation

    investments = Investment.query.filter_by(
        user_id=user_id
    ).all()



    investment_value = sum(
    i.current_value for i in investments
)
    # Financial Goals Calculation

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()


    completed_goals = sum(
        1 for g in goals
        if g.saved_amount >= g.target_amount
    )



    # Debt

    debt = 0

    # If you add loan module later,
    # calculate debt here



    # Ratios

    savings_ratio = 0

    investment_ratio = 0


    if income > 0:

        savings_ratio = (
            savings / income
        ) * 100


        investment_ratio = (
            investment_value / income
        ) * 100




    # SCORE CALCULATION


    score = 0



    # Savings Score

    if savings_ratio >= 30:

        score += 30

    elif savings_ratio >= 20:

        score += 20

    elif savings_ratio >= 10:

        score += 10





    # Investment Score

    if investment_ratio >= 20:

        score += 25

    elif investment_ratio >= 10:

        score += 15





    # Expense Control

    expense_ratio = 0


    if income > 0:

        expense_ratio = (
            expense / income
        ) * 100



    if expense_ratio <= 50:

        score += 25

    elif expense_ratio <= 70:

        score += 15





    # Debt Score

    if debt == 0:

        score += 20

    elif debt < income:

        score += 10





    # Status


    if score >= 80:

        status = "Excellent"


    elif score >= 60:

        status = "Good"


    elif score >= 40:

        status = "Fair"


    else:

        status = "Poor"




    return render_template(

    "financial_health.html",

    score=score,

    status=status,

    income=income,

    expense=expense,

    savings=savings,

    investment_value=investment_value,

    savings_ratio=savings_ratio,

    investment_ratio=investment_ratio,

    debt=debt,

    completed_goals=completed_goals

)
@app.route("/expense_prediction")
def expense_prediction():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # ============================================================
    # GET USER TRANSACTIONS
    # ============================================================

    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()

    # ============================================================
    # BASIC TOTALS
    # ============================================================

    income = sum(
        float(t.amount)
        for t in transactions
        if t.type == "Income"
    )

    current_expense = sum(
        float(t.amount)
        for t in transactions
        if t.type == "Expense"
    )

    savings = income - current_expense

    # ============================================================
    # CATEGORY EXPENSES
    # ============================================================

    categories = {
        "Food": 0,
        "Travel": 0,
        "Shopping": 0,
        "Bills": 0,
        "Entertainment": 0,
        "Healthcare": 0,
        "Education": 0,
        "Other": 0
    }

    for t in transactions:

        if t.type == "Expense":

            category = t.category or "Other"

            if category in categories:
                categories[category] += float(t.amount)
            else:
                categories["Other"] += float(t.amount)

    # ============================================================
    # CATEGORY PREDICTION
    # ============================================================

    # Small growth assumption based on spending behaviour.
    # You can later replace this with an ML model.

    prediction_factor = 1.10

    food_prediction = categories["Food"] * prediction_factor
    travel_prediction = categories["Travel"] * prediction_factor
    shopping_prediction = categories["Shopping"] * prediction_factor
    bills_prediction = categories["Bills"] * prediction_factor
    entertainment_prediction = categories["Entertainment"] * prediction_factor
    healthcare_prediction = categories["Healthcare"] * prediction_factor
    education_prediction = categories["Education"] * prediction_factor
    other_prediction = categories["Other"] * prediction_factor

    # ============================================================
    # TOTAL PREDICTION
    # ============================================================

    predicted_expense = current_expense * prediction_factor

    difference = predicted_expense - current_expense

    # Percentage change

    if current_expense > 0:

        expense_change_percent = (
            difference / current_expense
        ) * 100

    else:

        expense_change_percent = 0

    # ============================================================
    # AVERAGE EXPENSE
    # ============================================================

    expense_transactions = [
        float(t.amount)
        for t in transactions
        if t.type == "Expense"
    ]

    if expense_transactions:

        average_expense = (
            sum(expense_transactions)
            / len(expense_transactions)
        )

    else:

        average_expense = 0

    # ============================================================
    # HIGHEST CATEGORY
    # ============================================================

    highest_category = "None"
    highest_category_amount = 0

    for category, amount in categories.items():

        if amount > highest_category_amount:

            highest_category = category
            highest_category_amount = amount

    # ============================================================
    # EXPENSE TO INCOME RATIO
    # ============================================================

    if income > 0:

        expense_ratio = (
            current_expense / income
        ) * 100

    else:

        expense_ratio = 0

    # ============================================================
    # RECOMMENDED MONTHLY LIMIT
    # ============================================================

    if income > 0:

        recommended_limit = income * 0.70

    else:

        recommended_limit = predicted_expense * 0.90

    # ============================================================
    # POTENTIAL SAVINGS
    # ============================================================

    potential_savings = max(
        0,
        recommended_limit - predicted_expense
    )

    # ============================================================
    # SPENDING RISK
    # ============================================================

    if expense_ratio <= 50:

        risk_level = "Low"
        risk_message = (
            "Your spending level is healthy compared "
            "with your income."
        )

    elif expense_ratio <= 70:

        risk_level = "Moderate"
        risk_message = (
            "Your spending is manageable, but monitor "
            "unnecessary expenses."
        )

    elif expense_ratio <= 90:

        risk_level = "High"
        risk_message = (
            "A large portion of your income is being spent. "
            "Consider reducing expenses."
        )

    else:

        risk_level = "Critical"
        risk_message = (
            "Your expenses are very high compared with "
            "your income. Immediate action is recommended."
        )

    # ============================================================
    # PREDICTION STATUS
    # ============================================================

    if predicted_expense > current_expense:

        prediction_status = "Increase"

        prediction_message = (
            "Your spending may increase next month. "
            "Review your major spending categories."
        )

    elif predicted_expense < current_expense:

        prediction_status = "Decrease"

        prediction_message = (
            "Your spending may decrease next month. "
            "Continue your current financial habits."
        )

    else:

        prediction_status = "Stable"

        prediction_message = (
            "Your spending is expected to remain stable."
        )

    # ============================================================
    # AI SUGGESTIONS
    # ============================================================

    suggestions = []

    # Highest category suggestion

    if highest_category != "None":

        suggestions.append(
            f"Your highest spending category is "
            f"{highest_category}. Review this category "
            f"to identify unnecessary expenses."
        )

    # Expense ratio

    if expense_ratio > 70:

        suggestions.append(
            "Your expenses are using more than 70% "
            "of your income. Try reducing discretionary spending."
        )

    else:

        suggestions.append(
            "Your expense-to-income ratio is currently "
            "within a manageable range."
        )

    # Shopping

    if categories["Shopping"] > 0:

        suggestions.append(
            "Set a monthly shopping limit to prevent "
            "impulse purchases."
        )

    # Food

    if categories["Food"] > 0:

        suggestions.append(
            "Track food expenses carefully and consider "
            "setting a weekly food budget."
        )

    # Savings

    if income > 0 and savings > 0:

        savings_ratio = (
            savings / income
        ) * 100

        if savings_ratio < 20:

            suggestions.append(
                "Try increasing your savings rate toward "
                "at least 20% of your income."
            )

        else:

            suggestions.append(
                "Your savings rate is healthy. Continue "
                "maintaining consistent savings."
            )

    # Prediction

    if predicted_expense > current_expense:

        suggestions.append(
            "Your predicted expenses are increasing. "
            "Plan next month's budget early."
        )

    # ============================================================
    # CATEGORY DATA FOR CHART
    # ============================================================

    category_names = list(categories.keys())

    category_values = [
        round(value, 2)
        for value in categories.values()
    ]

    predicted_category_values = [
        round(value * prediction_factor, 2)
        for value in categories.values()
    ]

    # ============================================================
    # RENDER PAGE
    # ============================================================

    return render_template(

        "expense_prediction.html",

        # Main values
        current_expense=round(current_expense, 2),

        predicted_expense=round(
            predicted_expense, 2
        ),

        difference=round(
            difference, 2
        ),

        expense_change_percent=round(
            expense_change_percent, 1
        ),

        # Income
        income=round(
            income, 2
        ),

        savings=round(
            savings, 2
        ),

        # Average
        average_expense=round(
            average_expense, 2
        ),

        # Category values
        food_prediction=round(
            food_prediction, 2
        ),

        travel_prediction=round(
            travel_prediction, 2
        ),

        shopping_prediction=round(
            shopping_prediction, 2
        ),

        bills_prediction=round(
            bills_prediction, 2
        ),

        entertainment_prediction=round(
            entertainment_prediction, 2
        ),

        healthcare_prediction=round(
            healthcare_prediction, 2
        ),

        education_prediction=round(
            education_prediction, 2
        ),

        other_prediction=round(
            other_prediction, 2
        ),

        # Category analysis
        highest_category=highest_category,

        highest_category_amount=round(
            highest_category_amount, 2
        ),

        categories=categories,

        # Ratios
        expense_ratio=round(
            expense_ratio, 1
        ),

        # Budget
        recommended_limit=round(
            recommended_limit, 2
        ),

        potential_savings=round(
            potential_savings, 2
        ),

        # Risk
        risk_level=risk_level,

        risk_message=risk_message,

        # Prediction
        prediction_status=prediction_status,

        prediction_message=prediction_message,

        # Suggestions
        suggestions=suggestions,

        # Chart data
        category_names=category_names,

        category_values=category_values,

        predicted_category_values=predicted_category_values
    )

@app.route("/savings_planner")
def savings_planner():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # =========================================================
    # GET USER GOALS
    # =========================================================

    goals = FinancialGoal.query.filter_by(
        user_id=user_id
    ).all()

    plans = []

    # =========================================================
    # TOTAL VALUES
    # =========================================================

    total_goals = len(goals)

    completed = 0

    total_target = 0.0
    total_saved = 0.0
    total_remaining = 0.0

    # =========================================================
    # PROCESS EACH GOAL
    # =========================================================

    for goal in goals:

        target = float(goal.target_amount or 0)
        saved = float(goal.saved_amount or 0)

        # Prevent invalid values
        if target < 0:
            target = 0

        if saved < 0:
            saved = 0

        # Remaining amount
        remaining = max(
            target - saved,
            0
        )

        # =====================================================
        # PROGRESS
        # =====================================================

        if target > 0:

            progress = (
                saved / target
            ) * 100

            progress = min(
                progress,
                100
            )

        else:

            progress = 0

        # =====================================================
        # STATUS
        # =====================================================

        if progress >= 100:

            completed += 1
            status = "Completed"

        elif progress > 0:

            status = "In Progress"

        else:

            status = "Not Started"

        # =====================================================
        # MONTHLY SAVING PLAN
        # =====================================================

        if remaining > 0:

            monthly = remaining / 12
            months = 12

        else:

            monthly = 0
            months = 0

        # =====================================================
        # DAILY SAVING
        # =====================================================

        if monthly > 0:

            daily = monthly / 30

        else:

            daily = 0

        # =====================================================
        # RECOMMENDATION
        # =====================================================

        if progress >= 100:

            recommendation = (
                "🎉 Congratulations! You completed this goal. "
                "Consider creating a new financial target."
            )

        elif progress >= 75:

            recommendation = (
                "🔥 You are very close to achieving this goal. "
                "Keep your current savings discipline."
            )

        elif progress >= 50:

            recommendation = (
                "👍 You have crossed 50% of your target. "
                "Continue saving regularly."
            )

        elif progress > 0:

            recommendation = (
                "💡 Keep saving consistently every month "
                "to reach your target faster."
            )

        else:

            recommendation = (
                "🚀 Start saving regularly toward this goal. "
                "A fixed monthly contribution can help."
            )

        # =====================================================
        # ADD PLAN
        # =====================================================

        plans.append({

            "name": goal.name or "Financial Goal",

            "target": round(
                target,
                2
            ),

            "saved": round(
                saved,
                2
            ),

            "remaining": round(
                remaining,
                2
            ),

            "progress": round(
                progress,
                1
            ),

            "monthly": round(
                monthly,
                2
            ),

            "daily": round(
                daily,
                2
            ),

            "months": months,

            "status": status,

            "recommendation": recommendation

        })

        # =====================================================
        # TOTALS
        # =====================================================

        total_target += target
        total_saved += saved
        total_remaining += remaining

    # =========================================================
    # OVERALL PROGRESS
    # =========================================================

    if total_target > 0:

        overall_progress = (
            total_saved / total_target
        ) * 100

        overall_progress = min(
            overall_progress,
            100
        )

    else:

        overall_progress = 0

    # =========================================================
    # RECOMMENDED SAVINGS
    # =========================================================

    if total_remaining > 0:

        recommended_monthly = (
            total_remaining / 12
        )

        recommended_daily = (
            recommended_monthly / 30
        )

    else:

        recommended_monthly = 0
        recommended_daily = 0

    # =========================================================
    # SAVINGS RATE
    #
    # Since your FinancialGoal model doesn't contain income,
    # use overall goal completion as the planner rate.
    # =========================================================

    savings_rate = round(
        overall_progress,
        1
    )

    # =========================================================
    # SAVINGS SCORE
    # =========================================================

    savings_score = round(
        overall_progress
    )

    savings_score = min(
        max(savings_score, 0),
        100
    )

    # =========================================================
    # SCORE STATUS
    # =========================================================

    if savings_score >= 80:

        score_status = "Excellent Saver"

        score_message = (
            "Your savings progress is excellent. "
            "Keep maintaining your current financial discipline."
        )

    elif savings_score >= 60:

        score_status = "Strong Progress"

        score_message = (
            "You are making strong progress toward your "
            "financial goals. Keep saving consistently."
        )

    elif savings_score >= 40:

        score_status = "Good Start"

        score_message = (
            "You are building a healthy savings habit. "
            "Increase your regular contributions when possible."
        )

    elif savings_score > 0:

        score_status = "Building"

        score_message = (
            "Your savings journey has started. "
            "Consistent monthly contributions will improve your score."
        )

    else:

        score_status = "Getting Started"

        score_message = (
            "Create a savings goal and begin contributing regularly."
        )

    # =========================================================
    # ESTIMATED COMPLETION
    # =========================================================

    if recommended_monthly > 0:

        estimated_months = (
            total_remaining /
            recommended_monthly
        )

        estimated_months = max(
            1,
            round(estimated_months)
        )

    else:

        estimated_months = 0

    # =========================================================
    # NEXT MILESTONE
    # =========================================================

    if overall_progress < 25:

        next_milestone = 25

    elif overall_progress < 50:

        next_milestone = 50

    elif overall_progress < 75:

        next_milestone = 75

    elif overall_progress < 100:

        next_milestone = 100

    else:

        next_milestone = 100

    # =========================================================
    # MILESTONE AMOUNT
    # =========================================================

    if total_target > 0:

        milestone_amount = (
            total_target *
            next_milestone /
            100
        )

    else:

        milestone_amount = 0

    # =========================================================
    # MILESTONE REMAINING
    # =========================================================

    milestone_remaining = max(
        milestone_amount - total_saved,
        0
    )

    # =========================================================
    # MILESTONE PROGRESS
    # =========================================================

    if milestone_amount > 0:

        milestone_progress = (
            total_saved /
            milestone_amount
        ) * 100

        milestone_progress = min(
            milestone_progress,
            100
        )

    else:

        milestone_progress = 0

    # =========================================================
    # OVERALL SAVINGS STATUS
    # =========================================================

    if overall_progress >= 100:

        savings_status = "Excellent"

        savings_message = (
            "🎉 All your savings targets have been achieved!"
        )

    elif overall_progress >= 75:

        savings_status = "Excellent"

        savings_message = (
            "🔥 You are very close to achieving your savings goals."
        )

    elif overall_progress >= 50:

        savings_status = "Good"

        savings_message = (
            "👍 You are making good progress toward your goals."
        )

    elif overall_progress > 0:

        savings_status = "Building"

        savings_message = (
            "💡 Keep saving consistently to accelerate your progress."
        )

    else:

        savings_status = "Getting Started"

        savings_message = (
            "🚀 Start contributing regularly toward your financial goals."
        )

    # =========================================================
    # SAVINGS HEALTH
    # =========================================================

    if overall_progress >= 75:

        savings_health = "Excellent"

    elif overall_progress >= 50:

        savings_health = "Good"

    elif overall_progress > 0:

        savings_health = "Building"

    else:

        savings_health = "Getting Started"

    # =========================================================
    # AI RECOMMENDATIONS
    # =========================================================

    recommendations = []

    if total_goals == 0:

        recommendations.append(
            "Create your first savings goal to start tracking your financial progress."
        )

    else:

        if overall_progress < 25:

            recommendations.append(
                "Focus on building a consistent savings habit before increasing your targets."
            )

        elif overall_progress < 50:

            recommendations.append(
                "Try increasing your monthly contribution to reach your goals faster."
            )

        elif overall_progress < 75:

            recommendations.append(
                "You are making good progress. Continue your regular savings contributions."
            )

        else:

            recommendations.append(
                "You are close to your targets. Maintain your current savings discipline."
            )

        if total_remaining > 0:

            recommendations.append(
                f"Saving approximately ₹{recommended_monthly:,.0f} per month "
                "could help you reach your current targets within about 12 months."
            )

        if completed > 0:

            recommendations.append(
                f"You have completed {completed} savings goal(s). "
                "Consider setting another long-term financial target."
            )

        recommendations.append(
            "Review your spending regularly and redirect unnecessary expenses toward savings."
        )

    # =========================================================
    # RENDER TEMPLATE
    # =========================================================

    return render_template(

        "savings_planner.html",

        # -----------------------------------------------------
        # GOALS
        # -----------------------------------------------------

        plans=plans,

        total_goals=total_goals,

        completed=completed,

        # -----------------------------------------------------
        # FINANCIAL TOTALS
        # -----------------------------------------------------

        total_target=round(
            total_target,
            2
        ),

        total_saved=round(
            total_saved,
            2
        ),

        total_remaining=round(
            total_remaining,
            2
        ),

        # -----------------------------------------------------
        # PROGRESS
        # -----------------------------------------------------

        overall_progress=round(
            overall_progress,
            1
        ),

        savings_rate=round(
            savings_rate,
            1
        ),

        # -----------------------------------------------------
        # SAVINGS SCORE
        # -----------------------------------------------------

        savings_score=savings_score,

        score_status=score_status,

        score_message=score_message,

        # -----------------------------------------------------
        # RECOMMENDED SAVINGS
        # -----------------------------------------------------

        recommended_monthly=round(
            recommended_monthly,
            2
        ),

        recommended_daily=round(
            recommended_daily,
            2
        ),

        estimated_months=estimated_months,

        # -----------------------------------------------------
        # STATUS
        # -----------------------------------------------------

        savings_status=savings_status,

        savings_message=savings_message,

        savings_health=savings_health,

        # -----------------------------------------------------
        # MILESTONE
        # -----------------------------------------------------

        next_milestone=next_milestone,

        milestone_amount=round(
            milestone_amount,
            2
        ),

        milestone_remaining=round(
            milestone_remaining,
            2
        ),

        milestone_progress=round(
            milestone_progress,
            1
        ),

        # -----------------------------------------------------
        # AI
        # -----------------------------------------------------

        recommendations=recommendations

    )
@app.route("/investment_recommendation")
def investment_recommendation():

    if "user_id" not in session:
        return redirect(url_for("login"))

    transactions = Transaction.query.filter_by(
        user_id=session["user_id"]
    ).all()

    income = sum(
        t.amount
        for t in transactions
        if t.type == "Income"
    )

    expense = sum(
        t.amount
        for t in transactions
        if t.type == "Expense"
    )

    savings = income - expense

    if savings <= 5000:

        plan = "Fixed Deposit"

        risk = "Low Risk"

        advice = "Build an emergency fund before investing."

    elif savings <= 20000:

        plan = "SIP / Mutual Fund"

        risk = "Medium Risk"

        advice = "Invest monthly through SIP for long-term growth."

    else:

        plan = "Stocks + Mutual Funds"

        risk = "High Growth"

        advice = "Diversify your portfolio across multiple investments."

    return render_template(

        "investment_recommendation.html",

        savings=savings,

        plan=plan,

        risk=risk,

        advice=advice

    )
# ============================================================
# BILLS & SUBSCRIPTIONS
# ============================================================

@app.route("/bills")
def bills():

    # --------------------------------------------------------
    # LOGIN CHECK
    # --------------------------------------------------------

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # --------------------------------------------------------
    # GET BILLS
    # --------------------------------------------------------

    bills = Bill.query.filter_by(
        user_id=user_id
    ).all()

    # --------------------------------------------------------
    # SORT BILLS BY DUE DATE
    # --------------------------------------------------------

    bills.sort(
        key=lambda bill: str(bill.due_date or "")
    )

    # --------------------------------------------------------
    # GET SUBSCRIPTIONS
    # --------------------------------------------------------

    subscriptions = Subscription.query.filter_by(
        user_id=user_id
    ).all()

    # --------------------------------------------------------
    # MONTHLY BILL TOTAL
    # --------------------------------------------------------

    monthly_total = 0

    for bill in bills:

        amount = float(
            bill.amount or 0
        )

        frequency = (
            bill.frequency or "Monthly"
        ).lower().strip()

        if frequency == "weekly":

            monthly_total += (
                amount * 52 / 12
            )

        elif frequency == "yearly" or frequency == "annual":

            monthly_total += (
                amount / 12
            )

        elif frequency == "quarterly":

            monthly_total += (
                amount / 3
            )

        else:

            monthly_total += amount

    # --------------------------------------------------------
    # SUBSCRIPTION TOTAL
    # --------------------------------------------------------

    subscription_monthly_total = 0

    for subscription in subscriptions:

        amount = float(
            subscription.amount or 0
        )

        cycle = (
            subscription.billing_cycle
            or "Monthly"
        ).lower().strip()

        if cycle == "weekly":

            subscription_monthly_total += (
                amount * 52 / 12
            )

        elif cycle == "yearly" or cycle == "annual":

            subscription_monthly_total += (
                amount / 12
            )

        elif cycle == "quarterly":

            subscription_monthly_total += (
                amount / 3
            )

        else:

            subscription_monthly_total += amount

    # --------------------------------------------------------
    # TOTAL RECURRING MONTHLY COMMITMENT
    # --------------------------------------------------------

    recurring_total = (
        monthly_total +
        subscription_monthly_total
    )

    # --------------------------------------------------------
    # SUBSCRIPTION COUNT
    # --------------------------------------------------------

    subscription_count = len(
        subscriptions
    )

    # --------------------------------------------------------
    # DUE COUNT
    # --------------------------------------------------------

    due_count = 0

    for bill in bills:

        if bill.status != "Paid":

            due_count += 1

    # --------------------------------------------------------
    # PAID COUNT
    # --------------------------------------------------------

    paid_count = 0

    for bill in bills:

        if bill.status == "Paid":

            paid_count += 1

    # --------------------------------------------------------
    # OVERDUE COUNT
    # --------------------------------------------------------

    overdue_count = 0

    for bill in bills:

        if bill.status == "Overdue":

            overdue_count += 1

    # --------------------------------------------------------
    # ACTIVE SUBSCRIPTIONS
    # --------------------------------------------------------

    active_subscriptions = sum(
        1
        for subscription in subscriptions
        if subscription.status == "Active"
    )

    # --------------------------------------------------------
    # RENDER
    # --------------------------------------------------------

    return render_template(

        "bills.html",

        bills=bills,

        subscriptions=subscriptions,

        monthly_total=round(
            monthly_total,
            2
        ),

        subscription_monthly_total=round(
            subscription_monthly_total,
            2
        ),

        recurring_total=round(
            recurring_total,
            2
        ),

        subscription_count=subscription_count,

        active_subscriptions=active_subscriptions,

        due_count=due_count,

        paid_count=paid_count,

        overdue_count=overdue_count
    )
@app.route("/add_bill", methods=["GET", "POST"])
def add_bill():

    # =========================================================
    # LOGIN CHECK
    # =========================================================

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]


    # =========================================================
    # ADD BILL
    # =========================================================

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        amount = request.form.get("amount", "").strip()
        category = request.form.get("category", "").strip()
        due_date = request.form.get("due_date", "").strip()
        frequency = request.form.get(
            "frequency",
            "Monthly"
        ).strip()

        bill_type = request.form.get(
            "bill_type",
            "Bill"
        ).strip()

        status = request.form.get(
            "status",
            "Upcoming"
        ).strip()

        description = request.form.get(
            "description",
            ""
        ).strip()


        # =====================================================
        # VALIDATION
        # =====================================================

        if not name:

            flash(
                "Please enter the bill name.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        if not amount:

            flash(
                "Please enter the bill amount.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        try:

            amount = float(amount)

        except ValueError:

            flash(
                "Please enter a valid amount.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        if amount < 0:

            flash(
                "Amount cannot be negative.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        if not category:

            flash(
                "Please select a category.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        if not due_date:

            flash(
                "Please select a due date.",
                "error"
            )

            return redirect(
                url_for("add_bill")
            )


        # =====================================================
        # CREATE BILL
        # =====================================================

        new_bill = Bill(

            user_id=user_id,

            name=name,

            amount=amount,

            category=category,

            due_date=due_date,

            bill_type=bill_type,

            frequency=frequency,

            status=status,

            description=description

        )


        db.session.add(new_bill)

        db.session.commit()


        # =====================================================
        # SUCCESS
        # =====================================================

        flash(
            "Bill added successfully!",
            "success"
        )


        return redirect(
            url_for("bills")
        )


    # =========================================================
    # GET
    # =========================================================

    return render_template(
        "add_bill.html"
    )
@app.route("/finance_chat", methods=["GET", "POST"])
def finance_chat():

    if "user_id" not in session:
        return redirect(url_for("login"))

    question = ""
    answer = ""

    user_id = session["user_id"]

    # =========================================================
    # GET USER FINANCIAL DATA
    # =========================================================

    transactions = Transaction.query.filter_by(
        user_id=user_id
    ).all()

    # -------------------------
    # INCOME
    # -------------------------

    total_income = sum(
        float(t.amount or 0)
        for t in transactions
        if str(t.type).lower() == "income"
    )

    # -------------------------
    # EXPENSE
    # -------------------------

    total_expense = sum(
        float(t.amount or 0)
        for t in transactions
        if str(t.type).lower() == "expense"
    )

    # -------------------------
    # SAVINGS
    # -------------------------

    total_savings = total_income - total_expense

    # -------------------------
    # SAVINGS RATE
    # -------------------------

    if total_income > 0:
        savings_rate = (
            total_savings / total_income
        ) * 100
    else:
        savings_rate = 0

    # =========================================================
    # BUDGET
    # =========================================================

    try:

        budgets = Budget.query.filter_by(
            user_id=user_id
        ).all()

        total_budget = sum(
            float(b.amount or 0)
            for b in budgets
        )

    except Exception:

        total_budget = 0

    # =========================================================
    # INVESTMENTS
    # =========================================================

    try:

        investments = Investment.query.filter_by(
            user_id=user_id
        ).all()

        total_invested = sum(
            float(i.invested_amount or 0)
            for i in investments
        )

        total_current_value = sum(
            float(i.current_value or 0)
            for i in investments
        )

        investment_profit = (
            total_current_value -
            total_invested
        )

        if total_invested > 0:

            investment_roi = (
                investment_profit /
                total_invested
            ) * 100

        else:

            investment_roi = 0

    except Exception:

        investments = []

        total_invested = 0
        total_current_value = 0
        investment_profit = 0
        investment_roi = 0

    # =========================================================
    # FINANCIAL HEALTH
    # =========================================================

    health_score = 0

    if total_income > 0:

        # Savings component
        if savings_rate >= 30:
            health_score += 40

        elif savings_rate >= 20:
            health_score += 30

        elif savings_rate >= 10:
            health_score += 20

        elif savings_rate > 0:
            health_score += 10

        # Expense component
        expense_ratio = (
            total_expense /
            total_income
        ) * 100

        if expense_ratio <= 50:
            health_score += 30

        elif expense_ratio <= 70:
            health_score += 20

        elif expense_ratio <= 90:
            health_score += 10

        # Investment component
        if total_invested > 0:
            health_score += 20

        # Budget component
        if total_budget > 0:
            health_score += 10

    if health_score >= 80:
        health_status = "Excellent"

    elif health_score >= 60:
        health_status = "Good"

    elif health_score >= 40:
        health_status = "Fair"

    else:
        health_status = "Needs Improvement"

    # =========================================================
    # PROCESS USER QUESTION
    # =========================================================

    if request.method == "POST":

        question = request.form.get(
            "question",
            ""
        ).strip()

        if question:

            q = question.lower().strip()

            # =================================================
            # GREETINGS
            # =================================================

            if any(word in q for word in [
                "hello",
                "hi",
                "hey",
                "hai",
                "good morning",
                "good afternoon",
                "good evening"
            ]):

                answer = (
                    "Hello! 👋 I am JARVIS, your personal "
                    "financial intelligence assistant. "
                    "You can ask me naturally about your "
                    "income, expenses, savings, budget, "
                    "investments, goals or financial decisions."
                )

            # =================================================
            # WHO ARE YOU
            # =================================================

            elif (
                "who are you" in q
                or "what are you" in q
                or "your name" in q
            ):

                answer = (
                    "I am JARVIS, your Smart Finance AI Assistant. "
                    "I can analyze your financial data and also "
                    "answer general questions about budgeting, "
                    "saving, investing and personal finance."
                )

            # =================================================
            # HELP
            # =================================================

            elif (
                "what can you do" in q
                or "help me" in q
                or "how can you help" in q
                or "commands" in q
            ):

                answer = (
                    "I can help you with many financial questions. "
                    "For example, you can ask: "
                    "\"How much did I spend?\", "
                    "\"Am I saving enough?\", "
                    "\"How are my finances?\", "
                    "\"Can I afford a bike?\", "
                    "\"What is SIP?\", "
                    "\"Should I invest in gold?\", "
                    "\"How can I reduce my expenses?\", "
                    "\"What is a good budget?\", "
                    "or \"Tell me about my investments.\""
                )

            # =================================================
            # INCOME
            # =================================================

            elif any(phrase in q for phrase in [
                "my income",
                "total income",
                "how much income",
                "how much did i earn",
                "how much have i earned",
                "money i earned",
                "money have i earned",
                "earnings",
                "my earnings",
                "salary",
                "how much do i earn"
            ]):

                answer = (
                    f"Based on your recorded transactions, "
                    f"your total income is ₹{total_income:,.2f}. "
                )

                if total_income > 0:

                    answer += (
                        f"Your total recorded expenses are "
                        f"₹{total_expense:,.2f}, leaving you with "
                        f"₹{total_savings:,.2f} after expenses."
                    )

                else:

                    answer += (
                        "I don't see any recorded income "
                        "transactions yet."
                    )

            # =================================================
            # EXPENSES
            # =================================================

            elif any(phrase in q for phrase in [
                "my expense",
                "my expenses",
                "total expense",
                "total expenses",
                "how much did i spend",
                "how much have i spent",
                "money i spent",
                "money have i spent",
                "spending",
                "my spending",
                "where did i spend"
            ]):

                answer = (
                    f"Your total recorded expenses are "
                    f"₹{total_expense:,.2f}. "
                )

                if total_income > 0:

                    expense_ratio = (
                        total_expense /
                        total_income
                    ) * 100

                    answer += (
                        f"That is approximately "
                        f"{expense_ratio:.1f}% of your recorded "
                        f"income."
                    )

                else:

                    answer += (
                        "You currently have no recorded income, "
                        "so I cannot calculate your expense ratio."
                    )

            # =================================================
            # SAVINGS
            # =================================================

            elif any(phrase in q for phrase in [
                "my savings",
                "how much am i saving",
                "how much can i save",
                "how much did i save",
                "how much have i saved",
                "am i saving",
                "saving enough",
                "money saved",
                "saved money"
            ]):

                answer = (
                    f"Your calculated savings are "
                    f"₹{total_savings:,.2f}. "
                    f"Your current savings rate is "
                    f"{savings_rate:.1f}% of your income."
                )

                if savings_rate >= 20:

                    answer += (
                        " That's a healthy savings rate. "
                        "Keep maintaining this discipline."
                    )

                elif savings_rate > 0:

                    answer += (
                        " You are saving money, but increasing "
                        "your savings rate gradually could "
                        "strengthen your financial position."
                    )

                else:

                    answer += (
                        " Your expenses currently equal or exceed "
                        "your recorded income. Reducing unnecessary "
                        "expenses should be a priority."
                    )

            # =================================================
            # BUDGET
            # =================================================

            elif any(phrase in q for phrase in [
                "my budget",
                "total budget",
                "budget status",
                "how is my budget",
                "am i within budget",
                "budget doing",
                "how much budget"
            ]):

                if total_budget > 0:

                    answer = (
                        f"Your recorded total budget is "
                        f"₹{total_budget:,.2f}. "
                        f"Your recorded expenses are "
                        f"₹{total_expense:,.2f}."
                    )

                    remaining = (
                        total_budget -
                        total_expense
                    )

                    if remaining >= 0:

                        answer += (
                            f" You currently have approximately "
                            f"₹{remaining:,.2f} remaining within "
                            f"the recorded budget."
                        )

                    else:

                        answer += (
                            f" You are approximately "
                            f"₹{abs(remaining):,.2f} over the "
                            f"recorded budget."
                        )

                else:

                    answer = (
                        "I don't see a recorded budget yet. "
                        "Creating category-based monthly budgets "
                        "can help you control spending."
                    )

            # =================================================
            # INVESTMENTS
            # =================================================

            elif any(phrase in q for phrase in [
                "my investment",
                "my investments",
                "investment portfolio",
                "portfolio",
                "where have i invested",
                "how much invested",
                "tell me about my investments"
            ]):

                if investments:

                    answer = (
                        f"You currently have "
                        f"{len(investments)} investment(s). "
                        f"Your total invested amount is "
                        f"₹{total_invested:,.2f}, while the current "
                        f"recorded value is "
                        f"₹{total_current_value:,.2f}. "
                    )

                    if investment_profit >= 0:

                        answer += (
                            f"Your current profit is "
                            f"₹{investment_profit:,.2f}, with an ROI "
                            f"of {investment_roi:.2f}%."
                        )

                    else:

                        answer += (
                            f"Your current loss is "
                            f"₹{abs(investment_profit):,.2f}, with an "
                            f"ROI of {investment_roi:.2f}%."
                        )

                else:

                    answer = (
                        "You currently don't have any recorded "
                        "investments in Smart Finance."
                    )

            # =================================================
            # ROI / RETURNS
            # =================================================

            elif any(phrase in q for phrase in [
                "roi",
                "return on investment",
                "investment return",
                "my returns",
                "portfolio return",
                "profit from investment",
                "investment profit",
                "investment loss"
            ]):

                answer = (
                    f"Your current recorded portfolio ROI is "
                    f"{investment_roi:.2f}%. "
                    f"You invested ₹{total_invested:,.2f} and your "
                    f"current recorded value is "
                    f"₹{total_current_value:,.2f}."
                )

            # =================================================
            # FINANCIAL HEALTH
            # =================================================

            elif any(phrase in q for phrase in [
                "financial health",
                "how are my finances",
                "how is my financial situation",
                "am i financially healthy",
                "financial condition",
                "financial position",
                "am i doing financially"
            ]):

                answer = (
                    f"Your current estimated financial health "
                    f"score is {health_score}/100, classified as "
                    f"{health_status}. "
                )

                if savings_rate >= 20:

                    answer += (
                        "Your savings rate is a positive strength."
                    )

                elif savings_rate > 0:

                    answer += (
                        "Your savings rate could be improved."
                    )

                else:

                    answer += (
                        "Your first priority should be bringing "
                        "expenses below income."
                    )

                if total_invested > 0:

                    answer += (
                        " You also have recorded investments, "
                        "which is a positive sign for long-term "
                        "financial planning."
                    )

            # =================================================
            # EXPENSE REDUCTION
            # =================================================

            elif any(phrase in q for phrase in [
                "reduce expenses",
                "reduce my expenses",
                "cut expenses",
                "cut my expenses",
                "spend less",
                "save more money",
                "control spending",
                "reduce spending",
                "how can i save more"
            ]):

                answer = (
                    "To reduce expenses, start by identifying "
                    "your largest spending categories. Separate "
                    "needs from wants, set category limits, avoid "
                    "impulse purchases and review subscriptions "
                    "regularly. A practical goal is to reduce "
                    "unnecessary spending gradually rather than "
                    "making unrealistic cuts."
                )

            # =================================================
            # GENERAL SAVING ADVICE
            # =================================================

            elif any(phrase in q for phrase in [
                "how to save",
                "how can i save",
                "saving tips",
                "saving money",
                "better savings",
                "build savings"
            ]):

                answer = (
                    "A simple savings strategy is to save first "
                    "and spend what remains. Try setting aside "
                    "a fixed percentage of your income, automate "
                    "your savings, maintain an emergency fund and "
                    "track your expenses every month."
                )

            # =================================================
            # FINANCIAL ADVICE
            # =================================================

            elif any(phrase in q for phrase in [
                "financial advice",
                "give me advice",
                "what should i do with my money",
                "what should i do",
                "money advice",
                "personal finance advice",
                "help with my finances"
            ]):

                answer = (
                    "A strong personal-finance approach is to first "
                    "control expenses, then build an emergency fund, "
                    "pay down expensive debt, save consistently and "
                    "invest according to your goals and risk tolerance. "
                    f"Based on your current data, your calculated "
                    f"savings are ₹{total_savings:,.2f}."
                )

            # =================================================
            # SIP
            # =================================================

            elif any(phrase in q for phrase in [
                "what is sip",
                "what's sip",
                "explain sip",
                "tell me about sip",
                "sip meaning",
                "how does sip work"
            ]):

                answer = (
                    "SIP stands for Systematic Investment Plan. "
                    "It allows you to invest a fixed amount at "
                    "regular intervals, commonly into mutual funds. "
                    "SIP encourages disciplined investing and can "
                    "be useful for long-term goals. Returns are "
                    "market-linked and are not guaranteed."
                )

            # =================================================
            # GOLD
            # =================================================

            elif any(phrase in q for phrase in [
                "gold investment",
                "invest in gold",
                "should i invest in gold",
                "is gold a good investment",
                "gold good investment",
                "about gold investment"
            ]):

                answer = (
                    "Gold can be useful for diversification and "
                    "wealth preservation, but it should generally "
                    "be considered as one part of a diversified "
                    "portfolio rather than your entire investment. "
                    "The right allocation depends on your goals, "
                    "risk tolerance and investment horizon."
                )

            # =================================================
            # EMERGENCY FUND
            # =================================================

            elif any(phrase in q for phrase in [
                "emergency fund",
                "what is emergency fund",
                "how much emergency fund",
                "emergency savings"
            ]):

                answer = (
                    "An emergency fund is money kept aside for "
                    "unexpected expenses such as medical costs, "
                    "job loss or urgent repairs. A common planning "
                    "target is around 3–6 months of essential "
                    "expenses, depending on your situation."
                )

            # =================================================
            # BIKE / PURCHASE DECISION
            # =================================================

            elif any(phrase in q for phrase in [
                "buy a bike",
                "buy bike",
                "can i afford a bike",
                "should i buy a bike",
                "afford bike",
                "buy a car",
                "can i afford a car"
            ]):

                answer = (
                    "Before making a major purchase, check whether "
                    "you can comfortably afford the upfront cost or "
                    "EMI while continuing to save. Also consider "
                    "insurance, fuel, maintenance and other recurring "
                    "costs. Based on your recorded data, your current "
                    f"calculated savings are ₹{total_savings:,.2f}."
                )

            # =================================================
            # DEBT / LOAN
            # =================================================

            elif any(phrase in q for phrase in [
                "loan",
                "debt",
                "credit card debt",
                "pay off debt",
                "manage debt",
                "should i take a loan"
            ]):

                answer = (
                    "When managing debt, prioritize high-interest "
                    "debt first, avoid taking on unnecessary new debt "
                    "and maintain an emergency reserve. Before taking "
                    "a loan, compare the total interest cost and make "
                    "sure the repayment fits comfortably within your "
                    "monthly budget."
                )

            # =================================================
            # INVESTMENT BASICS
            # =================================================

            elif any(phrase in q for phrase in [
                "how should i invest",
                "where should i invest",
                "investment advice",
                "best investment",
                "how to invest",
                "start investing",
                "begin investing"
            ]):

                answer = (
                    "A good starting point is to define your goal, "
                    "time horizon and risk tolerance before choosing "
                    "an investment. Diversification is important. "
                    "For long-term goals, people commonly consider "
                    "options such as diversified mutual funds, "
                    "index funds, fixed-income products or other "
                    "investments depending on their risk profile."
                )

            # =================================================
            # GENERAL FINANCE QUESTIONS
            # =================================================

            elif any(word in q for word in [
                "budgeting",
                "budget",
                "saving",
                "investing",
                "investment",
                "finance",
                "financial",
                "money",
                "wealth",
                "expenses",
                "income"
            ]):

                answer = (
                    "That's a good financial question. In general, "
                    "focus on four areas: earn consistently, control "
                    "unnecessary expenses, build savings and invest "
                    "according to your goals and risk tolerance. "
                    "If you want an answer based specifically on "
                    "your Smart Finance data, ask me something like "
                    "\"How are my finances?\" or "
                    "\"Am I saving enough?\""
                )

            # =================================================
            # UNKNOWN / NATURAL LANGUAGE FALLBACK
            # =================================================

            else:

                answer = (
                    "I can help you with that. I may not have a "
                    "specific answer for every question yet, but "
                    "you can ask me naturally about personal finance, "
                    "budgeting, saving, investing, income, expenses, "
                    "SIP, gold, emergency funds, loans or financial "
                    "planning. "
                    f"Your current recorded savings are "
                    f"₹{total_savings:,.2f}."
                )

    return render_template(
        "finance_chat.html",
        question=question,
        answer=answer
    )

# ================================================================
# SMART FINANCE INSIGHTS
# COMPLETE REPORT CENTER
# 12 PDF + 12 EXCEL REPORTS
# ================================================================


# ================================================================
# REPORT TYPES
# ================================================================

REPORT_TYPES = [

    "dashboard",

    "expense",

    "budget",

    "investment",

    "goals",

    "financial_health",

    "spending_analysis",

    "expense_prediction",

    "savings_planner",

    "bills",

    "transactions",

    "notifications"

]


# ================================================================
# HELPER FUNCTIONS
# ================================================================

def report_user_id():

    return session.get("user_id")


def report_number(value):

    try:

        if value is None:
            return 0.0

        if isinstance(value, Decimal):
            return float(value)

        return float(value)

    except Exception:

        return 0.0


def report_money(value):

    return "₹{:,.2f}".format(
        report_number(value)
    )


def report_attr(
    obj,
    *names,
    default=""
):

    for name in names:

        try:

            value = getattr(
                obj,
                name,
                None
            )

            if value is not None:

                return value

        except Exception:

            pass

    return default


def report_records(
    model,
    user_id
):

    if model is None:

        return []

    try:

        if hasattr(
            model,
            "user_id"
        ):

            return model.query.filter_by(
                user_id=user_id
            ).all()

        if hasattr(
            model,
            "owner_id"
        ):

            return model.query.filter_by(
                owner_id=user_id
            ).all()

        if hasattr(
            model,
            "account_id"
        ):

            return model.query.filter_by(
                account_id=user_id
            ).all()

        return []

    except Exception as e:

        print(
            "REPORT QUERY ERROR:",
            e
        )

        return []


# ================================================================
# GET REPORT DATA
# ================================================================

def get_all_report_data():

    user_id = report_user_id()

    if not user_id:

        return None


    # ------------------------------------------------------------
    # MODELS
    # ------------------------------------------------------------

    TransactionModel = globals().get(
        "Transaction"
    )

    InvestmentModel = globals().get(
        "Investment"
    )

    FinancialGoalModel = globals().get(
        "FinancialGoal"
    )

    BudgetModel = globals().get(
        "Budget"
    )

    BillModel = globals().get(
        "Bill"
    )

    NotificationModel = globals().get(
        "Notification"
    )


    # ------------------------------------------------------------
    # RECORDS
    # ------------------------------------------------------------

    transactions = report_records(
        TransactionModel,
        user_id
    )

    investments = report_records(
        InvestmentModel,
        user_id
    )

    goals = report_records(
        FinancialGoalModel,
        user_id
    )

    budgets = report_records(
        BudgetModel,
        user_id
    )

    bills = report_records(
        BillModel,
        user_id
    )

    notifications = report_records(
        NotificationModel,
        user_id
    )


    # ============================================================
    # TRANSACTIONS
    # ============================================================

    income = 0.0

    expense = 0.0

    expense_categories = {}


    for transaction in transactions:

        amount = report_number(
            report_attr(
                transaction,
                "amount",
                default=0
            )
        )

        transaction_type = str(
            report_attr(
                transaction,
                "type",
                "transaction_type",
                default=""
            )
        ).lower().strip()


        category = str(
            report_attr(
                transaction,
                "category",
                default="General"
            )
        )


        if transaction_type == "income":

            income += amount

        else:

            expense += amount

            expense_categories[category] = (
                expense_categories.get(
                    category,
                    0
                )
                + amount
            )


    balance = income - expense


    # ============================================================
    # INVESTMENTS
    # ============================================================

    invested_amount = 0.0

    portfolio_value = 0.0


    for investment in investments:

        invested_amount += report_number(
            report_attr(
                investment,
                "invested_amount",
                "amount",
                default=0
            )
        )

        portfolio_value += report_number(
            report_attr(
                investment,
                "current_value",
                "current_amount",
                "value",
                default=0
            )
        )


    investment_profit = (
        portfolio_value -
        invested_amount
    )


    investment_roi = (

        investment_profit /
        invested_amount *
        100

        if invested_amount > 0

        else 0
    )


    # ============================================================
    # GOALS
    # ============================================================

    total_goals = len(goals)

    completed_goals = 0

    ongoing_goals = 0


    for goal in goals:

        target = report_number(
            report_attr(
                goal,
                "target_amount",
                "target",
                default=0
            )
        )

        saved = report_number(
            report_attr(
                goal,
                "saved_amount",
                "saved",
                default=0
            )
        )


        if target > 0 and saved >= target:

            completed_goals += 1

        else:

            ongoing_goals += 1


    # ============================================================
    # SAVINGS
    # ============================================================

    savings = balance


    savings_rate = (

        savings /
        income *
        100

        if income > 0

        else 0
    )


    # ============================================================
    # FINANCIAL HEALTH
    # ============================================================

    health_score = 0


    if income > 0:

        saving_score = min(
            max(
                savings_rate,
                0
            ),
            40
        )


        expense_ratio = (
            expense /
            income
        )


        expense_score = max(
            0,
            30 -
            (expense_ratio * 30)
        )


        investment_score = min(

            (
                portfolio_value /
                income
            ) * 15,

            15
        )


        goal_score = (

            (
                completed_goals /
                total_goals
            ) * 15

            if total_goals > 0

            else 0
        )


        health_score = round(
            saving_score +
            expense_score +
            investment_score +
            goal_score
        )


        health_score = max(
            0,
            min(
                health_score,
                100
            )
        )


    if health_score >= 80:

        financial_status = "Excellent"

    elif health_score >= 60:

        financial_status = "Good"

    elif health_score >= 40:

        financial_status = "Fair"

    else:

        financial_status = "Needs Attention"


    # ============================================================
    # BUDGET
    # ============================================================

    total_budget = 0.0


    for budget in budgets:

        total_budget += report_number(
            report_attr(
                budget,
                "amount",
                "budget_amount",
                "limit",
                "total",
                default=0
            )
        )


    budget_remaining = (
        total_budget -
        expense
    )


    budget_utilization = (

        expense /
        total_budget *
        100

        if total_budget > 0

        else 0
    )


    # ============================================================
    # BILLS
    # ============================================================

    monthly_bill_total = 0.0

    subscription_count = 0

    due_count = 0


    for bill in bills:

        amount = report_number(
            report_attr(
                bill,
                "amount",
                "bill_amount",
                "monthly_amount",
                default=0
            )
        )


        monthly_bill_total += amount


        bill_type = str(
            report_attr(
                bill,
                "type",
                "category",
                default=""
            )
        ).lower()


        if (
            "subscription" in bill_type
            or "subscribe" in bill_type
        ):

            subscription_count += 1


        status = str(
            report_attr(
                bill,
                "status",
                default=""
            )
        ).lower()


        if status in (
            "due",
            "pending",
            "unpaid"
        ):

            due_count += 1


    # ============================================================
    # SAVINGS PLAN
    # ============================================================

    recommended_saving = (
        income * 0.20
    )


    recommended_expense = (
        income -
        recommended_saving
    )


    # ============================================================
    # RETURN
    # ============================================================

    return {

        "user_id": user_id,

        "transactions": transactions,

        "investments": investments,

        "goals": goals,

        "budgets": budgets,

        "bills": bills,

        "notifications": notifications,

        "income": income,

        "expense": expense,

        "balance": balance,

        "invested_amount": invested_amount,

        "portfolio_value": portfolio_value,

        "investment_profit": investment_profit,

        "investment_roi": investment_roi,

        "expense_categories": expense_categories,

        "total_goals": total_goals,

        "completed_goals": completed_goals,

        "ongoing_goals": ongoing_goals,

        "savings": savings,

        "savings_rate": savings_rate,

        "health_score": health_score,

        "financial_status": financial_status,

        "total_budget": total_budget,

        "budget_remaining": budget_remaining,

        "budget_utilization": budget_utilization,

        "monthly_bill_total": monthly_bill_total,

        "subscription_count": subscription_count,

        "due_count": due_count,

        "recommended_saving": recommended_saving,

        "recommended_expense": recommended_expense

    }


# ================================================================
# PDF STYLES
# ================================================================

def report_pdf_styles():

    styles = getSampleStyleSheet()


    styles.add(
        ParagraphStyle(
            name="SFTitle",
            parent=styles["Title"],
            fontSize=20,
            leading=24,
            alignment=TA_CENTER,
            spaceAfter=10
        )
    )


    styles.add(
        ParagraphStyle(
            name="SFHeading",
            parent=styles["Heading2"],
            fontSize=14,
            leading=18,
            spaceBefore=12,
            spaceAfter=8
        )
    )


    styles.add(
        ParagraphStyle(
            name="SFBody",
            parent=styles["BodyText"],
            fontSize=9,
            leading=13
        )
    )


    return styles


# ================================================================
# PDF HEADER / FOOTER
# ================================================================

def report_pdf_header_footer(
    canvas,
    doc
):

    canvas.saveState()


    width, height = A4


    canvas.setStrokeColor(
        colors.HexColor("#2563eb")
    )


    canvas.setLineWidth(1)


    canvas.line(
        15 * mm,
        height - 15 * mm,
        width - 15 * mm,
        height - 15 * mm
    )


    canvas.setFont(
        "Helvetica-Bold",
        8
    )


    canvas.setFillColor(
        colors.HexColor("#2563eb")
    )


    canvas.drawString(
        15 * mm,
        height - 11 * mm,
        "SMART FINANCE INSIGHTS"
    )


    canvas.setFillColor(
        colors.grey
    )


    canvas.setFont(
        "Helvetica",
        8
    )


    canvas.drawString(
        15 * mm,
        9 * mm,
        "Smart Finance Insights - Financial Report"
    )


    canvas.drawRightString(
        width - 15 * mm,
        9 * mm,
        "Page {}".format(
            doc.page
        )
    )


    canvas.restoreState()


# ================================================================
# PDF TABLE
# ================================================================

def report_pdf_table(
    headers,
    rows
):

    table_data = [
        headers
    ]


    for row in rows:

        table_data.append(
            [
                str(value)
                for value in row
            ]
        )


    table = Table(
        table_data,
        repeatRows=1
    )


    table.setStyle(
        TableStyle([

            (
                "BACKGROUND",
                (0, 0),
                (-1, 0),
                colors.HexColor("#2563eb")
            ),

            (
                "TEXTCOLOR",
                (0, 0),
                (-1, 0),
                colors.white
            ),

            (
                "FONTNAME",
                (0, 0),
                (-1, 0),
                "Helvetica-Bold"
            ),

            (
                "FONTNAME",
                (0, 1),
                (-1, -1),
                "Helvetica"
            ),

            (
                "FONTSIZE",
                (0, 0),
                (-1, -1),
                7.5
            ),

            (
                "GRID",
                (0, 0),
                (-1, -1),
                0.4,
                colors.HexColor("#d1d5db")
            ),

            (
                "VALIGN",
                (0, 0),
                (-1, -1),
                "MIDDLE"
            ),

            (
                "ROWBACKGROUNDS",
                (0, 1),
                (-1, -1),
                [
                    colors.white,
                    colors.HexColor("#f8fafc")
                ]
            ),

            (
                "LEFTPADDING",
                (0, 0),
                (-1, -1),
                5
            ),

            (
                "RIGHTPADDING",
                (0, 0),
                (-1, -1),
                5
            ),

            (
                "TOPPADDING",
                (0, 0),
                (-1, -1),
                5
            ),

            (
                "BOTTOMPADDING",
                (0, 0),
                (-1, -1),
                5
            )

        ])
    )


    return table


# ================================================================
# ADD SUMMARY
# ================================================================

def report_summary(
    story,
    data,
    styles
):

    story.append(
        Paragraph(
            "Financial Summary",
            styles["SFHeading"]
        )
    )


    rows = [

        [
            "Total Income",
            report_money(
                data["income"]
            )
        ],

        [
            "Total Expense",
            report_money(
                data["expense"]
            )
        ],

        [
            "Current Balance",
            report_money(
                data["balance"]
            )
        ],

        [
            "Investment Value",
            report_money(
                data["portfolio_value"]
            )
        ],

        [
            "Investment ROI",
            "{:.2f}%".format(
                data["investment_roi"]
            )
        ],

        [
            "Savings",
            report_money(
                data["savings"]
            )
        ],

        [
            "Savings Rate",
            "{:.2f}%".format(
                data["savings_rate"]
            )
        ],

        [
            "Financial Health",
            "{}/100".format(
                data["health_score"]
            )
        ]

    ]


    story.append(
        report_pdf_table(
            [
                "Metric",
                "Value"
            ],
            rows
        )
    )


    story.append(
        Spacer(1, 12)
    )


# ================================================================
# GENERATE PDF
# ================================================================

def generate_report_pdf(
    report_type,
    data
):

    output = BytesIO()


    document = SimpleDocTemplate(

        output,

        pagesize=A4,

        rightMargin=15 * mm,

        leftMargin=15 * mm,

        topMargin=22 * mm,

        bottomMargin=18 * mm

    )


    styles = report_pdf_styles()


    story = []


    titles = {

        "dashboard":
            "Complete Dashboard Report",

        "expense":
            "Expense Report",

        "budget":
            "Budget Report",

        "investment":
            "Investment Report",

        "goals":
            "Financial Goals Report",

        "financial_health":
            "Financial Health Report",

        "spending_analysis":
            "Spending Analysis Report",

        "expense_prediction":
            "Expense Prediction Report",

        "savings_planner":
            "Savings Planner Report",

        "bills":
            "Bills and Subscriptions Report",

        "transactions":
            "Transactions Report",

        "notifications":
            "Notifications Report"

    }


    title = titles.get(
        report_type,
        "Financial Report"
    )


    # ============================================================
    # PDF TITLE
    # ============================================================

    story.append(
        Paragraph(
            "Smart Finance Insights",
            styles["SFTitle"]
        )
    )


    story.append(
        Paragraph(
            title,
            styles["SFHeading"]
        )
    )


    story.append(
        Paragraph(
            "Generated on " +
            datetime.now().strftime(
                "%d %B %Y, %I:%M %p"
            ),
            styles["SFBody"]
        )
    )


    story.append(
        Spacer(1, 10)
    )


    # ============================================================
    # 1 DASHBOARD
    # ============================================================

    if report_type == "dashboard":

        report_summary(
            story,
            data,
            styles
        )


        story.append(
            Paragraph(
                "Transactions",
                styles["SFHeading"]
            )
        )


        rows = []


        for transaction in data[
            "transactions"
        ]:

            rows.append([

                report_attr(
                    transaction,
                    "date",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "title",
                    "name",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "category",
                    default="General"
                ),

                report_money(
                    report_attr(
                        transaction,
                        "amount",
                        default=0
                    )
                ),

                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default="-"
                )

            ])


        if rows:

            story.append(
                report_pdf_table(

                    [
                        "Date",
                        "Title",
                        "Category",
                        "Amount",
                        "Type"
                    ],

                    rows
                )
            )

        else:

            story.append(
                Paragraph(
                    "No transactions available.",
                    styles["SFBody"]
                )
            )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            Paragraph(
                "Investment Portfolio",
                styles["SFHeading"]
            )
        )


        rows = []


        for investment in data[
            "investments"
        ]:

            invested = report_number(
                report_attr(
                    investment,
                    "invested_amount",
                    "amount",
                    default=0
                )
            )


            current = report_number(
                report_attr(
                    investment,
                    "current_value",
                    "value",
                    default=0
                )
            )


            rows.append([

                report_attr(
                    investment,
                    "name",
                    default="-"
                ),

                report_money(
                    invested
                ),

                report_money(
                    current
                ),

                report_money(
                    current - invested
                )

            ])


        if rows:

            story.append(
                report_pdf_table(

                    [
                        "Investment",
                        "Invested",
                        "Current",
                        "Profit/Loss"
                    ],

                    rows
                )
            )


    # ============================================================
    # 2 EXPENSE
    # ============================================================

    elif report_type == "expense":

        story.append(
            Paragraph(
                "Total Expense: " +
                report_money(
                    data["expense"]
                ),
                styles["SFHeading"]
            )
        )


        rows = []


        for category, amount in sorted(
            data[
                "expense_categories"
            ].items(),

            key=lambda x: x[1],

            reverse=True
        ):

            percentage = (

                amount /
                data["expense"] *
                100

                if data["expense"] > 0

                else 0
            )


            rows.append([

                category,

                report_money(
                    amount
                ),

                "{:.2f}%".format(
                    percentage
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Category",
                    "Amount",
                    "Percentage"
                ],

                rows
            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            Paragraph(
                "Expense Transactions",
                styles["SFHeading"]
            )
        )


        rows = []


        for transaction in data[
            "transactions"
        ]:

            transaction_type = str(
                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default=""
                )
            ).lower()


            if transaction_type != "income":

                rows.append([

                    report_attr(
                        transaction,
                        "date",
                        default="-"
                    ),

                    report_attr(
                        transaction,
                        "title",
                        "name",
                        default="-"
                    ),

                    report_attr(
                        transaction,
                        "category",
                        default="General"
                    ),

                    report_money(
                        report_attr(
                            transaction,
                            "amount",
                            default=0
                        )
                    )

                ])


        if rows:

            story.append(
                report_pdf_table(

                    [
                        "Date",
                        "Title",
                        "Category",
                        "Amount"
                    ],

                    rows
                )
            )


    # ============================================================
    # 3 BUDGET
    # ============================================================

    elif report_type == "budget":

        rows = []


        for budget in data[
            "budgets"
        ]:

            rows.append([

                report_attr(
                    budget,
                    "category",
                    "name",
                    default="Budget"
                ),

                report_money(
                    report_attr(
                        budget,
                        "amount",
                        "budget_amount",
                        "limit",
                        default=0
                    )
                )

            ])


        if rows:

            story.append(
                report_pdf_table(

                    [
                        "Budget Category",
                        "Budget Amount"
                    ],

                    rows
                )
            )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            report_pdf_table(

                [
                    "Budget Metric",
                    "Value"
                ],

                [

                    [
                        "Total Budget",
                        report_money(
                            data["total_budget"]
                        )
                    ],

                    [
                        "Total Expense",
                        report_money(
                            data["expense"]
                        )
                    ],

                    [
                        "Remaining",
                        report_money(
                            data["budget_remaining"]
                        )
                    ],

                    [
                        "Utilization",
                        "{:.2f}%".format(
                            data[
                                "budget_utilization"
                            ]
                        )
                    ]

                ]

            )
        )


    # ============================================================
    # 4 INVESTMENT
    # ============================================================

    elif report_type == "investment":

        rows = []


        for investment in data[
            "investments"
        ]:

            invested = report_number(
                report_attr(
                    investment,
                    "invested_amount",
                    "amount",
                    default=0
                )
            )


            current = report_number(
                report_attr(
                    investment,
                    "current_value",
                    "value",
                    default=0
                )
            )


            profit = current - invested


            roi = (

                profit /
                invested *
                100

                if invested > 0

                else 0
            )


            rows.append([

                report_attr(
                    investment,
                    "name",
                    default="-"
                ),

                report_money(
                    invested
                ),

                report_money(
                    current
                ),

                report_money(
                    profit
                ),

                "{:.2f}%".format(
                    roi
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Investment",
                    "Invested",
                    "Current",
                    "Profit/Loss",
                    "ROI"
                ],

                rows
            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            report_pdf_table(

                [
                    "Portfolio Metric",
                    "Value"
                ],

                [

                    [
                        "Total Invested",
                        report_money(
                            data[
                                "invested_amount"
                            ]
                        )
                    ],

                    [
                        "Portfolio Value",
                        report_money(
                            data[
                                "portfolio_value"
                            ]
                        )
                    ],

                    [
                        "Profit/Loss",
                        report_money(
                            data[
                                "investment_profit"
                            ]
                        )
                    ],

                    [
                        "ROI",
                        "{:.2f}%".format(
                            data[
                                "investment_roi"
                            ]
                        )
                    ]

                ]

            )
        )


    # ============================================================
    # 5 GOALS
    # ============================================================

    elif report_type == "goals":

        rows = []


        for goal in data[
            "goals"
        ]:

            target = report_number(
                report_attr(
                    goal,
                    "target_amount",
                    "target",
                    default=0
                )
            )


            saved = report_number(
                report_attr(
                    goal,
                    "saved_amount",
                    "saved",
                    default=0
                )
            )


            remaining = max(
                target - saved,
                0
            )


            progress = (

                saved /
                target *
                100

                if target > 0

                else 0
            )


            rows.append([

                report_attr(
                    goal,
                    "name",
                    "title",
                    default="-"
                ),

                report_money(
                    target
                ),

                report_money(
                    saved
                ),

                report_money(
                    remaining
                ),

                "{:.2f}%".format(
                    min(
                        progress,
                        100
                    )
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Goal",
                    "Target",
                    "Saved",
                    "Remaining",
                    "Progress"
                ],

                rows
            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            report_pdf_table(

                [
                    "Goal Summary",
                    "Count"
                ],

                [

                    [
                        "Total Goals",
                        data[
                            "total_goals"
                        ]
                    ],

                    [
                        "Completed",
                        data[
                            "completed_goals"
                        ]
                    ],

                    [
                        "In Progress",
                        data[
                            "ongoing_goals"
                        ]
                    ]

                ]

            )
        )


    # ============================================================
    # 6 FINANCIAL HEALTH
    # ============================================================

    elif report_type == "financial_health":

        story.append(
            Paragraph(
                "Financial Status: " +
                data[
                    "financial_status"
                ],
                styles["SFHeading"]
            )
        )


        story.append(
            report_pdf_table(

                [
                    "Financial Health Metric",
                    "Value"
                ],

                [

                    [
                        "Health Score",
                        "{}/100".format(
                            data[
                                "health_score"
                            ]
                        )
                    ],

                    [
                        "Status",
                        data[
                            "financial_status"
                        ]
                    ],

                    [
                        "Income",
                        report_money(
                            data["income"]
                        )
                    ],

                    [
                        "Expense",
                        report_money(
                            data["expense"]
                        )
                    ],

                    [
                        "Balance",
                        report_money(
                            data["balance"]
                        )
                    ],

                    [
                        "Savings",
                        report_money(
                            data["savings"]
                        )
                    ],

                    [
                        "Savings Rate",
                        "{:.2f}%".format(
                            data[
                                "savings_rate"
                            ]
                        )
                    ],

                    [
                        "Investment Portfolio",
                        report_money(
                            data[
                                "portfolio_value"
                            ]
                        )
                    ]

                ]

            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            Paragraph(
                "This report summarizes your current financial "
                "position using the financial records available "
                "in your Smart Finance account.",
                styles["SFBody"]
            )
        )


    # ============================================================
    # 7 SPENDING ANALYSIS
    # ============================================================

    elif report_type == "spending_analysis":

        rows = []


        for category, amount in sorted(
            data[
                "expense_categories"
            ].items(),

            key=lambda x: x[1],

            reverse=True
        ):

            percentage = (

                amount /
                data["expense"] *
                100

                if data["expense"] > 0

                else 0
            )


            rows.append([

                category,

                report_money(
                    amount
                ),

                "{:.2f}%".format(
                    percentage
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Category",
                    "Total Spending",
                    "Share"
                ],

                rows
            )
        )


        if rows:

            story.append(
                Spacer(1, 10)
            )


            story.append(
                Paragraph(
                    "Highest spending category: " +
                    str(rows[0][0]),
                    styles["SFBody"]
                )
            )


    # ============================================================
    # 8 EXPENSE PREDICTION
    # ============================================================

    elif report_type == "expense_prediction":

        predicted_expense = (
            data["expense"]
        )


        expense_values = []


        for transaction in data[
            "transactions"
        ]:

            transaction_type = str(
                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default=""
                )
            ).lower()


            if transaction_type != "income":

                expense_values.append(
                    report_number(
                        report_attr(
                            transaction,
                            "amount",
                            default=0
                        )
                    )
                )


        if expense_values:

            predicted_expense = (
                sum(
                    expense_values
                )
                /
                len(
                    expense_values
                )
                *
                len(
                    expense_values
                )
            )


        difference = (
            predicted_expense -
            data["expense"]
        )


        story.append(
            report_pdf_table(

                [
                    "Prediction Metric",
                    "Value"
                ],

                [

                    [
                        "Current Expense",
                        report_money(
                            data[
                                "expense"
                            ]
                        )
                    ],

                    [
                        "Predicted Expense",
                        report_money(
                            predicted_expense
                        )
                    ],

                    [
                        "Expected Difference",
                        report_money(
                            difference
                        )
                    ]

                ]

            )
        )


        story.append(
            Spacer(1, 10)
        )


        story.append(
            Paragraph(
                "The prediction in this report is a basic "
                "historical estimate using available transaction data.",
                styles["SFBody"]
            )
        )


    # ============================================================
    # 9 SAVINGS PLANNER
    # ============================================================

    elif report_type == "savings_planner":

        story.append(
            report_pdf_table(

                [
                    "Savings Planning Metric",
                    "Value"
                ],

                [

                    [
                        "Income",
                        report_money(
                            data["income"]
                        )
                    ],

                    [
                        "Current Savings",
                        report_money(
                            data["savings"]
                        )
                    ],

                    [
                        "Recommended Saving",
                        report_money(
                            data[
                                "recommended_saving"
                            ]
                        )
                    ],

                    [
                        "Recommended Maximum Expense",
                        report_money(
                            data[
                                "recommended_expense"
                            ]
                        )
                    ],

                    [
                        "Current Savings Rate",
                        "{:.2f}%".format(
                            data[
                                "savings_rate"
                            ]
                        )
                    ]

                ]

            )
        )


        story.append(
            Spacer(1, 10)
        )


        story.append(
            Paragraph(
                "The recommended saving target is calculated "
                "using 20% of recorded income.",
                styles["SFBody"]
            )
        )


    # ============================================================
    # 10 BILLS
    # ============================================================

    elif report_type == "bills":

        rows = []


        for bill in data[
            "bills"
        ]:

            rows.append([

                report_attr(
                    bill,
                    "name",
                    "title",
                    default="-"
                ),

                report_attr(
                    bill,
                    "category",
                    "type",
                    default="-"
                ),

                report_money(
                    report_attr(
                        bill,
                        "amount",
                        "bill_amount",
                        "monthly_amount",
                        default=0
                    )
                ),

                report_attr(
                    bill,
                    "due_date",
                    "date",
                    default="-"
                ),

                report_attr(
                    bill,
                    "status",
                    default="-"
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Bill",
                    "Category",
                    "Amount",
                    "Due Date",
                    "Status"
                ],

                rows
            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            report_pdf_table(

                [
                    "Bill Summary",
                    "Value"
                ],

                [

                    [
                        "Monthly Bills",
                        report_money(
                            data[
                                "monthly_bill_total"
                            ]
                        )
                    ],

                    [
                        "Subscriptions",
                        data[
                            "subscription_count"
                        ]
                    ],

                    [
                        "Due Payments",
                        data[
                            "due_count"
                        ]
                    ]

                ]

            )
        )


    # ============================================================
    # 11 TRANSACTIONS
    # ============================================================

    elif report_type == "transactions":

        rows = []


        for transaction in data[
            "transactions"
        ]:

            rows.append([

                report_attr(
                    transaction,
                    "date",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "title",
                    "name",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "category",
                    default="General"
                ),

                report_money(
                    report_attr(
                        transaction,
                        "amount",
                        default=0
                    )
                ),

                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default="-"
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Date",
                    "Title",
                    "Category",
                    "Amount",
                    "Type"
                ],

                rows
            )
        )


        story.append(
            Spacer(1, 12)
        )


        story.append(
            report_pdf_table(

                [
                    "Transaction Summary",
                    "Value"
                ],

                [

                    [
                        "Total Transactions",
                        len(
                            data[
                                "transactions"
                            ]
                        )
                    ],

                    [
                        "Income",
                        report_money(
                            data["income"]
                        )
                    ],

                    [
                        "Expense",
                        report_money(
                            data["expense"]
                        )
                    ],

                    [
                        "Balance",
                        report_money(
                            data["balance"]
                        )
                    ]

                ]

            )
        )


    # ============================================================
    # 12 NOTIFICATIONS
    # ============================================================

    elif report_type == "notifications":

        rows = []


        for notification in data[
            "notifications"
        ]:

            rows.append([

                report_attr(
                    notification,
                    "date",
                    "created_at",
                    default="-"
                ),

                report_attr(
                    notification,
                    "title",
                    default="-"
                ),

                report_attr(
                    notification,
                    "message",
                    default="-"
                ),

                report_attr(
                    notification,
                    "status",
                    default="-"
                )

            ])


        story.append(
            report_pdf_table(

                [
                    "Date",
                    "Title",
                    "Message",
                    "Status"
                ],

                rows
            )
        )


    # ============================================================
    # BUILD PDF
    # ============================================================

    document.build(

        story,

        onFirstPage=
        report_pdf_header_footer,

        onLaterPages=
        report_pdf_header_footer

    )


    output.seek(0)


    return output


# ================================================================
# EXCEL STYLE
# ================================================================

def style_report_excel(
    worksheet
):

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="2563EB"
    )


    header_font = Font(
        color="FFFFFF",
        bold=True
    )


    border_side = Side(
        style="thin",
        color="D1D5DB"
    )


    for cell in worksheet[1]:

        cell.fill = header_fill

        cell.font = header_font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

        cell.border = Border(
            bottom=border_side
        )


    for row in worksheet.iter_rows():

        for cell in row:

            cell.alignment = Alignment(
                vertical="center"
            )


    for column in worksheet.columns:

        maximum = 0


        column_letter = get_column_letter(
            column[0].column
        )


        for cell in column:

            try:

                maximum = max(
                    maximum,
                    len(
                        str(
                            cell.value
                        )
                    )
                )

            except Exception:

                pass


        worksheet.column_dimensions[
            column_letter
        ].width = min(
            max(
                maximum + 3,
                12
            ),
            45
        )


    worksheet.freeze_panes = "A2"


# ================================================================
# GENERATE EXCEL
# ================================================================

def generate_report_excel(
    report_type,
    data
):

    workbook = Workbook()


    worksheet = workbook.active


    worksheet.title = (
        report_type
        .replace(
            "_",
            " "
        )
        .title()
        [:31]
    )


    # ============================================================
    # DASHBOARD
    # ============================================================

    if report_type == "dashboard":

        worksheet.append([
            "Metric",
            "Value"
        ])


        rows = [

            [
                "Total Income",
                data["income"]
            ],

            [
                "Total Expense",
                data["expense"]
            ],

            [
                "Current Balance",
                data["balance"]
            ],

            [
                "Invested Amount",
                data["invested_amount"]
            ],

            [
                "Portfolio Value",
                data["portfolio_value"]
            ],

            [
                "Investment Profit/Loss",
                data["investment_profit"]
            ],

            [
                "Investment ROI %",
                data["investment_roi"]
            ],

            [
                "Savings",
                data["savings"]
            ],

            [
                "Savings Rate %",
                data["savings_rate"]
            ],

            [
                "Financial Health Score",
                data["health_score"]
            ]

        ]


        for row in rows:

            worksheet.append(row)


        transaction_sheet = workbook.create_sheet(
            "Transactions"
        )


        transaction_sheet.append([

            "Date",
            "Title",
            "Category",
            "Amount",
            "Type"

        ])


        for transaction in data[
            "transactions"
        ]:

            transaction_sheet.append([

                report_attr(
                    transaction,
                    "date",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "title",
                    "name",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "category",
                    default="General"
                ),

                report_number(
                    report_attr(
                        transaction,
                        "amount",
                        default=0
                    )
                ),

                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default="-"
                )

            ])


    # ============================================================
    # EXPENSE
    # ============================================================

    elif report_type == "expense":

        worksheet.append([
            "Category",
            "Amount",
            "Percentage"
        ])


        for category, amount in sorted(

            data[
                "expense_categories"
            ].items(),

            key=lambda x: x[1],

            reverse=True

        ):

            percentage = (

                amount /
                data["expense"] *
                100

                if data["expense"] > 0

                else 0
            )


            worksheet.append([

                category,

                amount,

                percentage

            ])


    # ============================================================
    # BUDGET
    # ============================================================

    elif report_type == "budget":

        worksheet.append([

            "Budget Category",
            "Budget Amount"

        ])


        for budget in data[
            "budgets"
        ]:

            worksheet.append([

                report_attr(
                    budget,
                    "category",
                    "name",
                    default="Budget"
                ),

                report_number(
                    report_attr(
                        budget,
                        "amount",
                        "budget_amount",
                        "limit",
                        default=0
                    )
                )

            ])


        worksheet.append([])


        worksheet.append([
            "Total Budget",
            data["total_budget"]
        ])


        worksheet.append([
            "Total Expense",
            data["expense"]
        ])


        worksheet.append([
            "Remaining Budget",
            data["budget_remaining"]
        ])


        worksheet.append([
            "Utilization %",
            data["budget_utilization"]
        ])


    # ============================================================
    # INVESTMENT
    # ============================================================

    elif report_type == "investment":

        worksheet.append([

            "Investment",
            "Invested",
            "Current Value",
            "Profit/Loss",
            "ROI %"

        ])


        for investment in data[
            "investments"
        ]:

            invested = report_number(
                report_attr(
                    investment,
                    "invested_amount",
                    "amount",
                    default=0
                )
            )


            current = report_number(
                report_attr(
                    investment,
                    "current_value",
                    "value",
                    default=0
                )
            )


            profit = (
                current -
                invested
            )


            roi = (

                profit /
                invested *
                100

                if invested > 0

                else 0
            )


            worksheet.append([

                report_attr(
                    investment,
                    "name",
                    default="-"
                ),

                invested,

                current,

                profit,

                roi

            ])


    # ============================================================
    # GOALS
    # ============================================================

    elif report_type == "goals":

        worksheet.append([

            "Goal",
            "Target",
            "Saved",
            "Remaining",
            "Progress %"

        ])


        for goal in data[
            "goals"
        ]:

            target = report_number(
                report_attr(
                    goal,
                    "target_amount",
                    "target",
                    default=0
                )
            )


            saved = report_number(
                report_attr(
                    goal,
                    "saved_amount",
                    "saved",
                    default=0
                )
            )


            remaining = max(
                target - saved,
                0
            )


            progress = (

                saved /
                target *
                100

                if target > 0

                else 0
            )


            worksheet.append([

                report_attr(
                    goal,
                    "name",
                    "title",
                    default="-"
                ),

                target,

                saved,

                remaining,

                min(
                    progress,
                    100
                )

            ])


    # ============================================================
    # FINANCIAL HEALTH
    # ============================================================

    elif report_type == "financial_health":

        worksheet.append([
            "Metric",
            "Value"
        ])


        rows = [

            [
                "Health Score",
                data["health_score"]
            ],

            [
                "Status",
                data["financial_status"]
            ],

            [
                "Income",
                data["income"]
            ],

            [
                "Expense",
                data["expense"]
            ],

            [
                "Balance",
                data["balance"]
            ],

            [
                "Savings",
                data["savings"]
            ],

            [
                "Savings Rate %",
                data["savings_rate"]
            ],

            [
                "Portfolio Value",
                data["portfolio_value"]
            ]

        ]


        for row in rows:

            worksheet.append(row)


    # ============================================================
    # SPENDING ANALYSIS
    # ============================================================

    elif report_type == "spending_analysis":

        worksheet.append([

            "Category",
            "Amount",
            "Percentage"

        ])


        for category, amount in sorted(

            data[
                "expense_categories"
            ].items(),

            key=lambda x: x[1],

            reverse=True

        ):

            percentage = (

                amount /
                data["expense"] *
                100

                if data["expense"] > 0

                else 0
            )


            worksheet.append([

                category,
                amount,
                percentage

            ])


    # ============================================================
    # EXPENSE PREDICTION
    # ============================================================

    elif report_type == "expense_prediction":

        worksheet.append([

            "Metric",
            "Amount"

        ])


        current_expense = (
            data["expense"]
        )


        predicted_expense = (
            current_expense
        )


        worksheet.append([

            "Current Expense",
            current_expense

        ])


        worksheet.append([

            "Predicted Expense",
            predicted_expense

        ])


        worksheet.append([

            "Difference",
            predicted_expense -
            current_expense

        ])


    # ============================================================
    # SAVINGS PLANNER
    # ============================================================

    elif report_type == "savings_planner":

        worksheet.append([

            "Metric",
            "Value"

        ])


        worksheet.append([

            "Income",
            data["income"]

        ])


        worksheet.append([

            "Current Savings",
            data["savings"]

        ])


        worksheet.append([

            "Recommended Saving",
            data["recommended_saving"]

        ])


        worksheet.append([

            "Recommended Maximum Expense",
            data["recommended_expense"]

        ])


        worksheet.append([

            "Savings Rate %",
            data["savings_rate"]

        ])


    # ============================================================
    # BILLS
    # ============================================================

    elif report_type == "bills":

        worksheet.append([

            "Bill",
            "Category",
            "Amount",
            "Due Date",
            "Status"

        ])


        for bill in data[
            "bills"
        ]:

            worksheet.append([

                report_attr(
                    bill,
                    "name",
                    "title",
                    default="-"
                ),

                report_attr(
                    bill,
                    "category",
                    "type",
                    default="-"
                ),

                report_number(
                    report_attr(
                        bill,
                        "amount",
                        "bill_amount",
                        "monthly_amount",
                        default=0
                    )
                ),

                report_attr(
                    bill,
                    "due_date",
                    "date",
                    default="-"
                ),

                report_attr(
                    bill,
                    "status",
                    default="-"
                )

            ])


    # ============================================================
    # TRANSACTIONS
    # ============================================================

    elif report_type == "transactions":

        worksheet.append([

            "Date",
            "Title",
            "Category",
            "Amount",
            "Type"

        ])


        for transaction in data[
            "transactions"
        ]:

            worksheet.append([

                report_attr(
                    transaction,
                    "date",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "title",
                    "name",
                    default="-"
                ),

                report_attr(
                    transaction,
                    "category",
                    default="General"
                ),

                report_number(
                    report_attr(
                        transaction,
                        "amount",
                        default=0
                    )
                ),

                report_attr(
                    transaction,
                    "type",
                    "transaction_type",
                    default="-"
                )

            ])


    # ============================================================
    # NOTIFICATIONS
    # ============================================================

    elif report_type == "notifications":

        worksheet.append([

            "Date",
            "Title",
            "Message",
            "Status"

        ])


        for notification in data[
            "notifications"
        ]:

            worksheet.append([

                report_attr(
                    notification,
                    "date",
                    "created_at",
                    default="-"
                ),

                report_attr(
                    notification,
                    "title",
                    default="-"
                ),

                report_attr(
                    notification,
                    "message",
                    default="-"
                ),

                report_attr(
                    notification,
                    "status",
                    default="-"
                )

            ])


    # ============================================================
    # STYLE ALL SHEETS
    # ============================================================

    for sheet in workbook.worksheets:

        style_report_excel(
            sheet
        )


    # ============================================================
    # OUTPUT
    # ============================================================

    output = BytesIO()


    workbook.save(
        output
    )


    output.seek(0)


    return output


# ================================================================
# REPORT PAGE
# ================================================================

@app.route("/reports")
def reports():

    if "user_id" not in session:

        return redirect(
            url_for("login")
        )


    data = get_all_report_data()


    if data is None:

        return redirect(
            url_for("login")
        )


    status_message = {

        "Excellent":
            "Your financial position is excellent. Keep maintaining your current financial habits.",

        "Good":
            "Your financial position is good. Continue saving and managing your expenses.",

        "Fair":
            "Your financial position is fair. Consider improving your savings and expense management.",

        "Needs Attention":
            "Your finances need attention. Review your expenses and increase your savings where possible."

    }.get(

        data["financial_status"],

        "Continue tracking your finances regularly."

    )


    return render_template(

        "reports.html",

        income=data["income"],

        expense=data["expense"],

        balance=data["balance"],

        investment=data["portfolio_value"],

        savings_rate=data["savings_rate"],

        health_score=data["health_score"],

        financial_status=data["financial_status"],

        financial_status_message=status_message

    )


# ================================================================
# PDF DOWNLOAD
# ================================================================

@app.route(
    "/export_pdf/<report_type>"
)
def export_pdf(
    report_type
):

    if "user_id" not in session:

        return redirect(
            url_for("login")
        )


    if report_type not in REPORT_TYPES:

        flash(
            "Invalid report type.",
            "error"
        )

        return redirect(
            url_for("reports")
        )


    try:

        data = get_all_report_data()


        if data is None:

            flash(
                "Unable to load financial data.",
                "error"
            )

            return redirect(
                url_for("reports")
            )


        pdf_file = generate_report_pdf(

            report_type,

            data

        )


        pdf_file.seek(0)


        filename = (

            "Smart_Finance_"
            + report_type
            + "_"
            + datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )
            + ".pdf"

        )


        return send_file(

            pdf_file,

            mimetype="application/pdf",

            as_attachment=True,

            download_name=filename,

            max_age=0

        )


    except Exception as error:

        print(
            "================================"
        )

        print(
            "PDF DOWNLOAD ERROR:"
        )

        print(
            repr(error)
        )

        print(
            "================================"
        )


        flash(

            "PDF could not be generated. "
            "Check the Flask terminal for the error.",

            "error"

        )


        return redirect(
            url_for("reports")
        )


# ================================================================
# EXCEL DOWNLOAD
# ================================================================

@app.route(
    "/export_excel/<report_type>"
)
def export_excel(
    report_type
):

    if "user_id" not in session:

        return redirect(
            url_for("login")
        )


    if report_type not in REPORT_TYPES:

        flash(
            "Invalid report type.",
            "error"
        )

        return redirect(
            url_for("reports")
        )


    try:

        data = get_all_report_data()


        if data is None:

            flash(
                "Unable to load financial data.",
                "error"
            )

            return redirect(
                url_for("reports")
            )


        excel_file = generate_report_excel(

            report_type,

            data

        )


        excel_file.seek(0)


        filename = (

            "Smart_Finance_"
            + report_type
            + "_"
            + datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )
            + ".xlsx"

        )


        return send_file(

            excel_file,

            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),

            as_attachment=True,

            download_name=filename,

            max_age=0

        )


    except Exception as error:

        print(
            "================================"
        )

        print(
            "EXCEL DOWNLOAD ERROR:"
        )

        print(
            repr(error)
        )

        print(
            "================================"
        )


        flash(

            "Excel file could not be generated. "
            "Check the Flask terminal for the error.",

            "error"

        )


        return redirect(
            url_for("reports")
        )
# ============================================================
# FEEDBACK
# ============================================================

@app.route("/feedback", methods=["GET", "POST"])
def feedback():

    # --------------------------------------------------------
    # CHECK LOGIN
    # --------------------------------------------------------

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    # --------------------------------------------------------
    # SUBMIT FEEDBACK
    # --------------------------------------------------------

    if request.method == "POST":

        rating = request.form.get("rating", "").strip()
        category = request.form.get("category", "").strip()
        message = request.form.get("message", "").strip()

        # ----------------------------------------------------
        # VALIDATION
        # ----------------------------------------------------

        if not rating:
            flash("Please select a rating.", "error")
            return redirect(url_for("feedback"))

        try:
            rating = int(rating)
        except ValueError:
            flash("Invalid rating.", "error")
            return redirect(url_for("feedback"))

        if rating < 1 or rating > 5:
            flash("Rating must be between 1 and 5.", "error")
            return redirect(url_for("feedback"))

        if not category:
            flash("Please select a feedback category.", "error")
            return redirect(url_for("feedback"))

        if not message:
            flash("Please enter your feedback.", "error")
            return redirect(url_for("feedback"))

        if len(message) < 5:
            flash(
                "Please provide a little more detail in your feedback.",
                "error"
            )
            return redirect(url_for("feedback"))

        if len(message) > 2000:
            flash(
                "Feedback cannot exceed 2000 characters.",
                "error"
            )
            return redirect(url_for("feedback"))

        # ----------------------------------------------------
        # SAVE FEEDBACK
        # ----------------------------------------------------

        try:

            new_feedback = Feedback(
                user_id=user_id,
                rating=rating,
                category=category,
                message=message
            )

            db.session.add(new_feedback)
            db.session.commit()

            flash(
                "Thank you! Your feedback has been submitted successfully.",
                "success"
            )

            return redirect(url_for("feedback"))

        except Exception as e:

            db.session.rollback()

            print("Feedback Error:", e)

            flash(
                "Unable to submit feedback. Please try again.",
                "error"
            )

            return redirect(url_for("feedback"))

    # --------------------------------------------------------
    # GET FEEDBACK PAGE
    # --------------------------------------------------------

    return render_template(
        "feedback.html"
    )
@app.route("/admin/feedback")
def admin_feedback():

    if "user_id" not in session:
        return redirect(url_for("login"))

    feedbacks = Feedback.query.order_by(
        Feedback.created_at.desc()
    ).all()

    return render_template(
        "admin_feedback.html",
        feedbacks=feedbacks
    )