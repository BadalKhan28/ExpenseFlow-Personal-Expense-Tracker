from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session
from werkzeug.security import generate_password_hash, check_password_hash
import pyodbc
from openpyxl import Workbook
from io import BytesIO
app = Flask(__name__)
app.secret_key = "expenseflow_secret_key"


# SQL Server Connection
def get_db_connection():
    conn = pyodbc.connect(
        "DRIVER={ODBC Driver 17 for SQL Server};"
        "SERVER=BADAL_KHAN;"
        "DATABASE=PersonalExpenseTrackerDB;"
        "Trusted_Connection=yes;"
    )
    return conn


# User Registration / Sign Up
@app.route("/signup", methods=["GET", "POST"])
def signup():

    if request.method == "POST":

        full_name = request.form.get("full_name", "").strip()
        email = request.form.get("email", "").strip()
        phone_number = request.form.get("phone_number", "").strip()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")
        created_at = request.form.get("created_at", "").strip()

        if not all([full_name, email, phone_number,
                    password, confirm_password, created_at]):
            flash("Please fill in all fields.", "error")
            return redirect(url_for("signup"))

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return redirect(url_for("signup"))

        if len(password) < 8:
            flash("Password must be at least 8 characters.", "error")
            return redirect(url_for("signup"))

        conn = None

        try:
            from datetime import datetime

            account_date = datetime.strptime(created_at, "%Y-%m-%d")

            conn = get_db_connection()
            cursor = conn.cursor()

            cursor.execute("""
                INSERT INTO Customers
                (FullName, Email, PhoneNumber, PasswordHash, CreatedAt)
                OUTPUT INSERTED.UserID
                VALUES (?, ?, ?, ?, ?)
            """, (
                full_name,
                email,
                phone_number,
                generate_password_hash(password),
                account_date
            ))

            user = cursor.fetchone()

            conn.commit()

            session.clear()
            session["user_id"] = user[0]
            session["user_name"] = full_name

            flash("Account created successfully!", "success")

            return redirect(url_for("home"))

        except ValueError:
            flash("Please select a valid account creation date.", "error")

        except pyodbc.IntegrityError:
            flash("This email address is already registered.", "error")

        except Exception as e:
            print("SIGNUP ERROR:", e)
            flash("Unable to create account. Please try again.", "error")

        finally:
            if conn:
                conn.close()

    return render_template("signup.html")
# User Login / Sign In
@app.route("/signin", methods=["GET", "POST"])
def signin():

    if request.method == "POST":

        login = request.form.get("login", "").strip()
        password = request.form.get("password", "")

        if not login or not password:
            flash("Please enter your login details.", "error")
            return redirect(url_for("signin"))

        conn = None

        try:
            conn = get_db_connection()
            cursor = conn.cursor()

            cursor.execute("""
                SELECT UserID, FullName, Email, PasswordHash
                FROM Customers
                WHERE Email = ? OR PhoneNumber = ?
            """, (login, login))

            customer = cursor.fetchone()

            if customer and check_password_hash(
                customer.PasswordHash, password
            ):

                session.clear()

                session["user_id"] = customer.UserID
                session["user_name"] = customer.FullName

                flash("Welcome back!", "success")
                return redirect(url_for("home"))

            flash("Invalid email, phone number or password.", "error")
            return redirect(url_for("signin"))

        except Exception as e:
            print("SIGNIN ERROR:", e)
            flash("Unable to sign in. Please try again.", "error")
            return redirect(url_for("signin"))

        finally:
            if conn:
                conn.close()

    return render_template("signin.html")
# Dashboard
@app.route("/")
def home():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    # Total Transactions
    cursor.execute("""
        SELECT COUNT(*)
        FROM Transactions
        WHERE UserID = ?
    """, (user_id,))

    total_transactions = cursor.fetchone()[0]

    # Recent Transactions
    cursor.execute("""
        SELECT TOP 5
            Title,
            Category,
            TransactionDate,
            Amount,
            TransactionType
        FROM Transactions
        WHERE UserID = ?
        ORDER BY TransactionDate DESC, TransactionID DESC
    """, (user_id,))

    recent_transactions = cursor.fetchall()

    # Income and Expenses
    cursor.execute("""
        SELECT
            ISNULL(SUM(CASE WHEN LOWER(TransactionType) = 'income'
                THEN Amount ELSE 0 END), 0),
            ISNULL(SUM(CASE WHEN LOWER(TransactionType) = 'expense'
                THEN Amount ELSE 0 END), 0)
        FROM Transactions
        WHERE UserID = ?
    """, (user_id,))

    result = cursor.fetchone()

    total_income = float(result[0])
    total_expenses = float(result[1])
    total_balance = total_income - total_expenses

    # Monthly Chart Data
    cursor.execute("""
        SELECT
            YEAR(TransactionDate),
            MONTH(TransactionDate),
            SUM(CASE WHEN LOWER(TransactionType) = 'income'
                THEN Amount ELSE 0 END),
            SUM(CASE WHEN LOWER(TransactionType) = 'expense'
                THEN Amount ELSE 0 END)
        FROM Transactions
        WHERE UserID = ?
        GROUP BY YEAR(TransactionDate), MONTH(TransactionDate)
        ORDER BY YEAR(TransactionDate), MONTH(TransactionDate)
    """, (user_id,))

    monthly_data = cursor.fetchall()

    monthly_labels = [
        f"{row[0]}-{row[1]:02d}" for row in monthly_data
    ]

    monthly_income = [
        float(row[2]) for row in monthly_data
    ]

    monthly_expenses = [
        float(row[3]) for row in monthly_data
    ]

    # Category-wise Expense Data
    cursor.execute("""
        SELECT Category, SUM(Amount)
        FROM Transactions
        WHERE LOWER(TransactionType) = 'expense'
        AND UserID = ?
        GROUP BY Category
    """, (user_id,))

    category_data = cursor.fetchall()

    category_labels = [
        row[0] for row in category_data
    ]

    category_amounts = [
        float(row[1]) for row in category_data
    ]

    conn.close()

    return render_template(
        "index.html",
        total_customers=1,
        total_transactions=total_transactions,
        total_income=total_income,
        total_expenses=total_expenses,
        total_balance=total_balance,
        recent_transactions=recent_transactions,
        monthly_labels=monthly_labels,
        monthly_income=monthly_income,
        monthly_expenses=monthly_expenses,
        category_labels=category_labels,
        category_amounts=category_amounts
    )

# Add Transaction
@app.route("/add-transaction", methods=["GET", "POST"])
def add_transaction():

    if "user_id" not in session:
        flash("Please sign in first.", "error")
        return redirect(url_for("signin"))

    if request.method == "POST":

        title = request.form.get("title", "").strip()
        amount = request.form.get("amount", "")
        category = request.form.get("category", "").strip()
        transaction_type = request.form.get("transaction_type", "")
        transaction_date = request.form.get("transaction_date", "")
        notes = request.form.get("notes", "").strip()

        if not title or not category or transaction_type not in ["Income", "Expense"] or not transaction_date:
            flash("Please enter valid transaction details.", "error")
            return redirect(url_for("add_transaction"))

        try:
            amount = float(amount)

            if amount <= 0:
                raise ValueError

        except ValueError:
            flash("Please enter a valid amount greater than zero.", "error")
            return redirect(url_for("add_transaction"))

        conn = get_db_connection()
        cursor = conn.cursor()

        user_id = session["user_id"]

        cursor.execute("""
            INSERT INTO Transactions
            (
                Title,
                Amount,
                Category,
                TransactionType,
                TransactionDate,
                Notes,
                UserID
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            title,
            amount,
            category,
            transaction_type,
            transaction_date,
            notes,
            user_id
        ))

        conn.commit()
        conn.close()

        flash("Transaction added successfully!", "success")

        return redirect(url_for("home"))

    return render_template("add_transaction.html")

# All Transactions Page
@app.route("/transactions")
def transactions():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    search = request.args.get("search", "").strip()
    transaction_type = request.args.get("type", "").strip()

    conn = get_db_connection()
    cursor = conn.cursor()

    query = """
        SELECT
            TransactionID,
            Title,
            Amount,
            Category,
            TransactionType,
            TransactionDate
        FROM Transactions
        WHERE UserID = ?
    """

    params = [user_id]

    if search:
        query += """
            AND (
                Title LIKE ?
                OR Category LIKE ?
            )
        """
        params.extend([f"%{search}%", f"%{search}%"])

    if transaction_type in ["Income", "Expense"]:
        query += " AND TransactionType = ?"
        params.append(transaction_type)

    query += """
        ORDER BY TransactionDate DESC, TransactionID DESC
    """

    cursor.execute(query, params)

    all_transactions = cursor.fetchall()

    conn.close()

    return render_template(
        "transactions.html",
        all_transactions=all_transactions,
        search=search,
        transaction_type=transaction_type
    )
    # Income Page
@app.route("/income")
def income():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT
            TransactionID,
            Title,
            Amount,
            Category,
            TransactionType,
            TransactionDate
        FROM Transactions
        WHERE TransactionType = 'Income'
        AND UserID = ?
        ORDER BY TransactionDate DESC, TransactionID DESC
    """, (user_id,))

    all_transactions = cursor.fetchall()

    conn.close()

    return render_template(
        "income.html",
        all_transactions=all_transactions
    )

# Expenses Page
@app.route("/expenses")
def expenses():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT
            TransactionID,
            Title,
            Amount,
            Category,
            TransactionType,
            TransactionDate
        FROM Transactions
        WHERE TransactionType = 'Expense'
        AND UserID = ?
        ORDER BY TransactionDate DESC, TransactionID DESC
    """, (user_id,))

    all_transactions = cursor.fetchall()

    conn.close()

    return render_template(
        "expenses.html",
        all_transactions=all_transactions
    )
    # Reports Page
@app.route("/reports")
def reports():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    # Income and Expense Summary
    cursor.execute("""
        SELECT
            TransactionType,
            SUM(Amount)
        FROM Transactions
        WHERE UserID = ?
        GROUP BY TransactionType
    """, (user_id,))

    summary = cursor.fetchall()

    # Category-wise Expenses
    cursor.execute("""
        SELECT
            Category,
            SUM(Amount)
        FROM Transactions
        WHERE TransactionType = 'Expense'
        AND UserID = ?
        GROUP BY Category
        ORDER BY SUM(Amount) DESC
    """, (user_id,))

    category_expenses = cursor.fetchall()

    # Monthly Income and Expenses
    cursor.execute("""
        SELECT
            YEAR(TransactionDate),
            MONTH(TransactionDate),
            SUM(CASE WHEN TransactionType = 'Income'
                THEN Amount ELSE 0 END),
            SUM(CASE WHEN TransactionType = 'Expense'
                THEN Amount ELSE 0 END)
        FROM Transactions
        WHERE UserID = ?
        GROUP BY YEAR(TransactionDate), MONTH(TransactionDate)
        ORDER BY YEAR(TransactionDate), MONTH(TransactionDate)
    """, (user_id,))

    monthly_data = cursor.fetchall()

    conn.close()

    return render_template(
        "reports.html",
        summary=summary,
        category_expenses=category_expenses,
        monthly_data=monthly_data
    )
    # Settings Page
# Settings / Update User Profile
@app.route("/settings", methods=["GET", "POST"])
def settings():

    if "user_id" not in session:
        flash("Please sign in first.", "error")
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = None

    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        if request.method == "POST":

            full_name = request.form.get("full_name", "").strip()
            email = request.form.get("email", "").strip()
            phone_number = request.form.get("phone_number", "").strip()

            if not full_name or not email or not phone_number:
                flash("Please fill in all fields.", "error")

            else:
                cursor.execute("""
                    SELECT UserID
                    FROM Customers
                    WHERE (Email = ? OR PhoneNumber = ?)
                    AND UserID != ?
                """, (email, phone_number, user_id))

                existing_user = cursor.fetchone()

                if existing_user:
                    flash("Email or phone number is already in use.", "error")

                else:
                    cursor.execute("""
                        UPDATE Customers
                        SET FullName = ?,
                            Email = ?,
                            PhoneNumber = ?
                        WHERE UserID = ?
                    """, (
                        full_name,
                        email,
                        phone_number,
                        user_id
                    ))

                    conn.commit()

                    session["user_name"] = full_name

                    flash("Profile updated successfully!", "success")

        cursor.execute("""
            SELECT UserID, FullName, Email, PhoneNumber, CreatedAt
            FROM Customers
            WHERE UserID = ?
        """, (user_id,))

        customer = cursor.fetchone()

        if not customer:
            flash("Profile not found.", "error")
            return redirect(url_for("signin"))

        return render_template("settings.html", customer=customer)

    except Exception as e:
        if conn:
            conn.rollback()

        print("SETTINGS ERROR:", e)
        flash("Something went wrong while updating your profile.", "error")
        return redirect(url_for("settings"))

    finally:
        if conn:
            conn.close()

    # Edit Transaction
@app.route("/edit-transaction/<int:transaction_id>", methods=["GET", "POST"])
def edit_transaction(transaction_id):

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    if request.method == "POST":

        title = request.form.get("title", "").strip()
        amount = request.form.get("amount", "")
        category = request.form.get("category", "").strip()
        transaction_type = request.form.get("transaction_type", "")
        transaction_date = request.form.get("transaction_date", "")
        notes = request.form.get("notes", "").strip()

        if not title or not category or transaction_type not in ["Income", "Expense"] or not transaction_date:
            conn.close()
            flash("Please enter valid transaction details.")
            return redirect(url_for("edit_transaction", transaction_id=transaction_id))

        try:
            amount = float(amount)

            if amount <= 0:
                raise ValueError

        except ValueError:
            conn.close()
            flash("Please enter a valid amount.")
            return redirect(url_for("edit_transaction", transaction_id=transaction_id))

        cursor.execute("""
            UPDATE Transactions
            SET
                Title = ?,
                Amount = ?,
                Category = ?,
                TransactionType = ?,
                TransactionDate = ?,
                Notes = ?
            WHERE TransactionID = ?
            AND UserID = ?
        """, (
            title,
            amount,
            category,
            transaction_type,
            transaction_date,
            notes,
            transaction_id,
            user_id
        ))

        updated = cursor.rowcount

        conn.commit()
        conn.close()

        if updated == 0:
            flash("Transaction not found or access denied.")
            return redirect(url_for("transactions"))

        flash("Transaction updated successfully!")
        return redirect(url_for("transactions"))

    cursor.execute("""
        SELECT
            TransactionID,
            Title,
            Amount,
            Category,
            TransactionType,
            TransactionDate,
            Notes
        FROM Transactions
        WHERE TransactionID = ?
        AND UserID = ?
    """, (transaction_id, user_id))

    transaction = cursor.fetchone()

    conn.close()

    if transaction is None:
        flash("Transaction not found or access denied.")
        return redirect(url_for("transactions"))

    return render_template(
        "edit_transaction.html",
        transaction=transaction
    )
    # Export Transactions to Excel
@app.route("/export-transactions")
def export_transactions():

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT
            TransactionID,
            Title,
            Amount,
            Category,
            TransactionType,
            TransactionDate,
            Notes
        FROM Transactions
        WHERE UserID = ?
        ORDER BY TransactionDate DESC
    """, (user_id,))

    transactions = cursor.fetchall()
    conn.close()

    # Create Excel Workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Transactions"

    # Column Headings
    sheet.append([
        "Transaction ID",
        "Title",
        "Amount (PKR)",
        "Category",
        "Type",
        "Date",
        "Description"
    ])

    # Add Transaction Records
    for transaction in transactions:
        sheet.append([
            transaction[0],
            transaction[1],
            float(transaction[2]),
            transaction[3],
            transaction[4],
            transaction[5].strftime("%Y-%m-%d") if transaction[5] else "",
            transaction[6] or ""
        ])

    # Adjust Column Widths
    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column
        )
        sheet.column_dimensions[column[0].column_letter].width = max_length + 4

    # Prepare Excel File
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="ExpenseFlow_Transactions.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    # Delete Transaction
# Delete Transaction
@app.route("/delete-transaction/<int:transaction_id>", methods=["POST"])
def delete_transaction(transaction_id):

    if "user_id" not in session:
        return redirect(url_for("signin"))

    user_id = session["user_id"]

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        DELETE FROM Transactions
        WHERE TransactionID = ?
        AND UserID = ?
    """, (transaction_id, user_id))

    deleted = cursor.rowcount

    conn.commit()
    conn.close()

    if deleted > 0:
        flash("Transaction deleted successfully!")
    else:
        flash("Transaction not found or access denied.")

    return redirect(url_for("transactions"))
@app.route("/logout")
def logout():
    session.clear()
    flash("You have been logged out successfully!", "success")
    return redirect(url_for("signin"))
if __name__ == "__main__":
    app.run(debug=True)