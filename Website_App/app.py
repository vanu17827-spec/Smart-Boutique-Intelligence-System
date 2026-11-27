import os
from flask import Flask, render_template, request, redirect, send_file
from io import BytesIO
from openpyxl import Workbook
import mysql.connector

app = Flask(__name__)

# Database Connection
def get_db_connection():
    return mysql.connector.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT", "4000")),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        database=os.getenv("DB_NAME"),
        ssl_ca="/etc/ssl/certs/ca-certificates.crt",
        ssl_verify_cert=True,
        ssl_verify_identity=True
    )
def export_to_excel(query, filename, sheet_name):

    connection = get_db_connection()
    cursor = connection.cursor()

    cursor.execute(query)

    headers = [column[0] for column in cursor.description]
    rows = cursor.fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name

    sheet.append(headers)

    for row in rows:
        sheet.append(list(row))

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    cursor.close()
    connection.close()

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# Dashboard
@app.route("/")
def home():
    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute("""
        SELECT
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock,
            SUM(CASE WHEN LOWER(is_returned) = 'true' THEN 1 ELSE 0 END) AS total_returns,
            SUM(CASE WHEN CAST(stock_quantity AS UNSIGNED) < 10 THEN 1 ELSE 0 END) AS low_stock
        FROM fashion_products
    """)
    data = cursor.fetchone()

    cursor.execute("""
        SELECT category,
               SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock
        FROM fashion_products
        GROUP BY category
        ORDER BY total_stock DESC
    """)
    category_data = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "index.html",
        data=data,
        category_data=category_data
    )

# Products Page
@app.route("/products")
def products():
    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute("""
    SELECT *
    FROM fashion_products
""")
    product_list = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "products.html",
        products=product_list
    )


@app.route('/export-products')
def export_products():
    query = """
        SELECT * FROM fashion_products
    """
    return export_to_excel(
        query,
        "Boutique_Products.xlsx",
        "Products"
    )


@app.route('/export-inventory')
def export_inventory():
    query = """
        SELECT product_id, category, brand, size, color, stock_quantity
        FROM fashion_products
    """
    return export_to_excel(
        query,
        "Boutique_Inventory.xlsx",
        "Inventory"
    )


@app.route('/export-returns')
def export_returns():
    query = """
        SELECT *
        FROM fashion_products
        WHERE LOWER(is_returned) = 'true'
    """
    return export_to_excel(
        query,
        "Boutique_Returns.xlsx",
        "Returns"
    )


@app.route('/export-analytics')
def export_analytics():
    query = """
        SELECT category, COUNT(*) AS total_products,
               AVG(CAST(customer_rating AS DECIMAL(5,2))) AS average_rating
        FROM fashion_products
        GROUP BY category
    """
    return export_to_excel(
        query,
        "Boutique_Analytics.xlsx",
        "Analytics"
    )

# Reports Excel Export
@app.route('/export-reports')
def export_reports():

    query = """
        SELECT
            category,
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock
        FROM fashion_products
        GROUP BY category
        ORDER BY total_stock DESC
    """

    return export_to_excel(
        query,
        "Boutique_Reports.xlsx",
        "Reports"
    )


@app.route('/export-dashboard')
def export_dashboard():
    query = """
        SELECT
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock,
            SUM(CASE WHEN LOWER(is_returned) = 'true'
                THEN 1 ELSE 0 END) AS total_returns,
            SUM(CASE WHEN CAST(stock_quantity AS UNSIGNED) < 10
                THEN 1 ELSE 0 END) AS low_stock
        FROM fashion_products
    """

    return export_to_excel(
        query,
        "Boutique_Dashboard_Summary.xlsx",
        "Dashboard"
    )


    # Inventory Management Page
@app.route("/inventory")
def inventory():

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute("""
        SELECT
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock,
            SUM(
                CASE
                    WHEN CAST(stock_quantity AS UNSIGNED) < 10
                    THEN 1 ELSE 0
                END
            ) AS low_stock
        FROM fashion_products
    """)

    inventory_summary = cursor.fetchone()

    cursor.execute("""
        SELECT *
        FROM fashion_products
        ORDER BY CAST(stock_quantity AS UNSIGNED) ASC
    """)

    inventory_list = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "inventory.html",
        summary=inventory_summary,
        inventory=inventory_list
    )

# Add Product Page
@app.route("/add-product", methods=["GET", "POST"])
def add_product():

    if request.method == "POST":

        connection = None
        cursor = None

        try:
            connection = get_db_connection()
            cursor = connection.cursor()

            query = """
                INSERT INTO fashion_products (
                    product_id, category, brand, season,
                    size, color, original_price,
                    markdown_percentage, current_price,
                    purchase_date, stock_quantity,
                    customer_rating, is_returned, return_reason
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s,
                        %s, %s, %s, %s, %s, %s, %s)
            """

            values = (
                request.form["product_id"],
                request.form["category"],
                request.form["brand"],
                request.form["season"],
                request.form["size"],
                request.form["color"],
                request.form["original_price"],
                request.form["markdown_percentage"],
                request.form["current_price"],
                request.form["purchase_date"],
                request.form["stock_quantity"],
                request.form.get("customer_rating", "0"),
                "false",
                None
            )

            cursor.execute(query, values)
            connection.commit()

            return redirect("/products")

        except mysql.connector.IntegrityError:
            return "Product ID already exists. Please enter a different ID.", 400

        except Exception as e:
            return f"Database Error: {e}", 500

        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()



    return render_template("add_product.html")

# Returns Management Page
@app.route("/returns")
def returns():

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute("""
        SELECT
            COUNT(*) AS total_returns,
            COUNT(DISTINCT return_reason) AS total_reasons
        FROM fashion_products
        WHERE LOWER(is_returned) = 'true'
    """)

    summary = cursor.fetchone()

    cursor.execute("""
        SELECT product_id, category, brand, color, size, return_reason
        FROM fashion_products
        WHERE LOWER(is_returned) = 'true'
        ORDER BY product_id
    """)

    return_list = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "returns.html",
        summary=summary,
        returns=return_list
    )
    # Analytics Page
@app.route("/analytics")
def analytics():

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Overall Analytics
    cursor.execute("""
        SELECT
            COUNT(DISTINCT category) AS total_categories,
            COUNT(DISTINCT brand) AS total_brands,
            ROUND(AVG(CAST(customer_rating AS DECIMAL(5,2))), 2) AS average_rating,
            ROUND(
                SUM(CASE WHEN LOWER(is_returned) = 'true' THEN 1 ELSE 0 END)
                * 100.0 / COUNT(*), 2
            ) AS return_rate
        FROM fashion_products
    """)

    overall = cursor.fetchone()

    # Category Analysis
    cursor.execute("""
        SELECT
            category,
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock
        FROM fashion_products
        GROUP BY category
        ORDER BY total_products DESC
    """)

    category_analysis = cursor.fetchall()

    # Brand Analysis
    cursor.execute("""
        SELECT
            brand,
            COUNT(*) AS total_products,
            ROUND(AVG(CAST(customer_rating AS DECIMAL(5,2))), 2)
            AS average_rating
        FROM fashion_products
        GROUP BY brand
        ORDER BY total_products DESC
    """)

    brand_analysis = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "analytics.html",
        total_categories=overall["total_categories"],
        total_brands=overall["total_brands"],
        average_rating=overall["average_rating"],
        return_rate=overall["return_rate"],
        category_analysis=category_analysis,
        brand_analysis=brand_analysis
    )
    # Reports Page
@app.route("/reports")
def reports():

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Overall Report
    cursor.execute("""
        SELECT
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock,
            SUM(CASE WHEN LOWER(is_returned) = 'true'
                THEN 1 ELSE 0 END) AS total_returns,
            SUM(CASE WHEN CAST(stock_quantity AS UNSIGNED) < 10
                THEN 1 ELSE 0 END) AS low_stock
        FROM fashion_products
    """)

    report = cursor.fetchone()

    # Category-wise Report
    cursor.execute("""
        SELECT
            category,
            COUNT(*) AS total_products,
            SUM(CAST(stock_quantity AS UNSIGNED)) AS total_stock
        FROM fashion_products
        GROUP BY category
        ORDER BY total_stock DESC
    """)

    category_report = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "reports.html",
        report=report,
        category_report=category_report
    )
    # Edit Product
@app.route("/edit-product/<product_id>", methods=["GET", "POST"])
def edit_product(product_id):

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    if request.method == "POST":

        update_query = """
            UPDATE fashion_products
            SET category = %s,
                brand = %s,
                season = %s,
                size = %s,
                color = %s,
                original_price = %s,
                markdown_percentage = %s,
                current_price = %s,
                purchase_date = %s,
                stock_quantity = %s,
                customer_rating = %s
            WHERE product_id = %s
        """

        values = (
            request.form["category"],
            request.form["brand"],
            request.form["season"],
            request.form["size"],
            request.form["color"],
            request.form["original_price"],
            request.form["markdown_percentage"],
            request.form["current_price"],
            request.form["purchase_date"],
            request.form["stock_quantity"],
            request.form.get("customer_rating", "0"),
            product_id
        )

        cursor.execute(update_query, values)
        connection.commit()

        cursor.close()
        connection.close()

        return redirect("/products")

    cursor.execute(
        "SELECT * FROM fashion_products WHERE product_id = %s",
        (product_id,)
    )

    product = cursor.fetchone()

    cursor.close()
    connection.close()

    if product is None:
        return "Product not found", 404

    return render_template("edit_product.html", product=product)
    # Delete Product
@app.route("/delete-product/<product_id>", methods=["POST"])
def delete_product(product_id):

    connection = get_db_connection()
    cursor = connection.cursor()

    cursor.execute(
        "DELETE FROM fashion_products WHERE product_id = %s",
        (product_id,)
    )

    connection.commit()

    cursor.close()
    connection.close()

    return redirect("/products")
# Run Application
if __name__ == "__main__":
    app.run(debug=True)