def generate_insights(transactions):

    income = sum(
        t.amount for t in transactions
        if t.type == "Income"
    )

    expense = sum(
        t.amount for t in transactions
        if t.type == "Expense"
    )

    insights = []

    if expense > income:

        insights.append(
            "⚠️ Your expenses are higher than your income. Try reducing unnecessary spending."
        )

    else:

        insights.append(
            "✅ Your income is greater than your expenses."
        )

    savings = income - expense

    if savings > 5000:

        insights.append(
            "💰 You have good savings. Consider investing in SIPs or Mutual Funds."
        )

    category = {}

    for t in transactions:

        if t.type == "Expense":

            if t.category in category:

                category[t.category] += t.amount

            else:

                category[t.category] = t.amount

    if category:

        highest = max(
            category,
            key=category.get
        )

        insights.append(
            f"📊 Highest spending category is {highest}. Try reducing expenses in this category."
        )

    return insights