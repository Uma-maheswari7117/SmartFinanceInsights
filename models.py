from app import db
from datetime import datetime


# ============================================================
# USER
# ============================================================

class User(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    name = db.Column(
        db.String(100),
        nullable=False
    )

    email = db.Column(
        db.String(120),
        unique=True,
        nullable=False
    )

    password = db.Column(
        db.String(200),
        nullable=False
    )

    profile_image = db.Column(
        db.String(255),
        nullable=True
    )


# ============================================================
# TRANSACTION
# ============================================================

class Transaction(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    title = db.Column(
        db.String(100),
        nullable=False
    )

    amount = db.Column(
        db.Float,
        nullable=False
    )

    category = db.Column(
        db.String(50)
    )

    type = db.Column(
        db.String(20)
    )

    date = db.Column(
        db.DateTime,
        default=db.func.current_timestamp()
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id")
    )


# ============================================================
# BUDGET
# ============================================================

class Budget(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    amount = db.Column(
        db.Float,
        nullable=False
    )

    month = db.Column(
        db.String(20)
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id")
    )


# ============================================================
# INVESTMENT
# ============================================================

class Investment(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    name = db.Column(
        db.String(100),
        nullable=False
    )

    category = db.Column(
        db.String(50)
    )

    invested_amount = db.Column(
        db.Float,
        nullable=False
    )

    current_value = db.Column(
        db.Float,
        nullable=False
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id")
    )


# ============================================================
# FINANCIAL GOAL
# ============================================================

class FinancialGoal(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    name = db.Column(
        db.String(100),
        nullable=False
    )

    target_amount = db.Column(
        db.Float,
        nullable=False
    )

    saved_amount = db.Column(
        db.Float,
        default=0
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id")
    )


# ============================================================
# NOTIFICATION
# ============================================================

class Notification(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    message = db.Column(
        db.String(255),
        nullable=False
    )

    created_at = db.Column(
        db.DateTime,
        default=db.func.current_timestamp()
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id")
    )


# ============================================================
# BILL
# ============================================================

class Bill(db.Model):

    __tablename__ = "bills"

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id"),
        nullable=False
    )

    name = db.Column(
        db.String(150),
        nullable=False
    )

    amount = db.Column(
        db.Float,
        nullable=False,
        default=0
    )

    category = db.Column(
        db.String(100),
        nullable=False,
        default="General"
    )

    due_date = db.Column(
        db.String(50),
        nullable=False
    )

    bill_type = db.Column(
        db.String(50),
        default="Bill"
    )

    frequency = db.Column(
        db.String(50),
        default="Monthly"
    )

    status = db.Column(
        db.String(50),
        default="Upcoming"
    )

    description = db.Column(
        db.String(500),
        nullable=True
    )

    created_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )


# ============================================================
# SUBSCRIPTION
# ============================================================

class Subscription(db.Model):

    __tablename__ = "subscriptions"

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id"),
        nullable=False
    )

    name = db.Column(
        db.String(150),
        nullable=False
    )

    amount = db.Column(
        db.Float,
        nullable=False,
        default=0
    )

    billing_cycle = db.Column(
        db.String(50),
        nullable=False,
        default="Monthly"
    )

    next_payment = db.Column(
        db.Date,
        nullable=True
    )

    category = db.Column(
        db.String(100),
        nullable=True,
        default="Subscription"
    )

    status = db.Column(
        db.String(50),
        nullable=False,
        default="Active"
    )

    created_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

# ============================================================
# FEEDBACK MODEL
# ============================================================

class Feedback(db.Model):

    __tablename__ = "feedback"

    id = db.Column(db.Integer, primary_key=True)

    # User who submitted the feedback
    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id"),
        nullable=False
    )

    # Feedback details
    rating = db.Column(
        db.Integer,
        nullable=False
    )

    category = db.Column(
        db.String(50),
        nullable=False
    )

    message = db.Column(
        db.Text,
        nullable=False
    )

    # Date and time
    created_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

    # Relationship with User
    user = db.relationship(
        "User",
        backref=db.backref(
            "feedbacks",
            lazy=True
        )
    )

    def __repr__(self):
        return (
            f"<Feedback {self.id} "
            f"User={self.user_id} "
            f"Rating={self.rating}>"
        )