import os
from flask import Flask, jsonify, render_template, request
import pyodbc
from datetime import datetime

app = Flask(__name__)


def get_db_connection():
    base_dir = os.path.abspath(os.path.dirname(__file__))
    db_path = os.path.join(base_dir, "avtoshkola.accdb")
    conn_str = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    return pyodbc.connect(conn_str)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/manager")
def manager_panel():
    return render_template("manager.html")


# API: Получение списка курсов + ПОИСК + ФИЛЬТР ПО КАТЕГОРИЯМ И ЦЕНЕ
@app.route("/api/courses", methods=["GET"])
def get_courses():
    try:
        show_all = request.args.get("all") == "1"
        search_query = request.args.get("q", "").strip()
        category = request.args.get("category", "").strip()
        max_price = request.args.get("max_price", "").strip()

        conn = get_db_connection()
        cursor = conn.cursor()

        conditions = []
        params = []

        if not show_all:
            conditions.append("C.Seats > 0")

        if search_query:
            conditions.append(
                "(C.Title LIKE ? OR C.Category LIKE ? OR I.FullName LIKE ? OR B.BranchName LIKE ?)"
            )
            like_val = f"%{search_query}%"
            params.extend([like_val, like_val, like_val, like_val])

        # Фильтр по выбранной категории
        if category:
            conditions.append("C.Category LIKE ?")
            params.append(f"%{category}%")

        if max_price and max_price.isdigit():
            conditions.append("C.Price <= ?")
            params.append(float(max_price))

        where_clause = "WHERE " + " AND ".join(conditions) if conditions else ""

        query = f"""
            SELECT 
                C.ID_Course, 
                C.Title, 
                I.FullName AS Instructor, 
                B.BranchName AS Branch, 
                C.Category, 
                C.Seats,
                C.Price
            FROM ((Courses AS C
            LEFT JOIN Instructors AS I ON C.ID_Instructor = I.ID_Instructor)
            LEFT JOIN Branches AS B ON C.ID_Branch = B.ID_Branch)
            {where_clause};
        """
        cursor.execute(query, params)

        courses = []
        for row in cursor.fetchall():
            courses.append({
                "ID_Course": str(row[0]),
                "Название_курса": row[1] or "",
                "Инструктор": row[2] if row[2] else "Не назначен",
                "Филиал": row[3] if row[3] else "Главный офис",
                "Категория": row[4] if row[4] else "Категория B",
                "Свободные_места": int(row[5]) if row[5] is not None else 0,
                "Цена": float(row[6]) if row[6] is not None else 0.0
            })

        cursor.close()
        conn.close()
        return jsonify(courses)
    except Exception as e:
        print("ОШИБКА /api/courses:", e)
        return jsonify({"error": str(e)}), 500


@app.route("/api/manager/orders", methods=["GET"])
def get_orders():
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        query = """
            SELECT A.ID_App, A.AppDate, S.FullName, S.Phone, A.TotalPrice, A.Status, A.CourseTitle
            FROM Applications AS A
            LEFT JOIN Students AS S ON A.ID_Student = S.ID_Student
            ORDER BY A.ID_App DESC;
        """
        cursor.execute(query)

        orders = []
        for row in cursor.fetchall():
            date_str = row[1].strftime("%d.%m.%Y %H:%M") if isinstance(row[1], datetime) else str(row[1] or "Не указана")
            orders.append({
                "ID_Zayavka": int(row[0]),
                "Дата_заявки": date_str,
                "Курсант": row[2] if row[2] else "Новый курсант",
                "Телефон": row[3] if row[3] else "Не указан",
                "Итоговая_сумма": float(row[4]) if row[4] else 0.0,
                "Статус": f"{row[5]} ({row[6]})" if row[6] else (row[5] or "Новая заявка")
            })

        cursor.close()
        conn.close()
        return jsonify(orders)
    except Exception as e:
        print("ОШИБКА /api/manager/orders:", e)
        return jsonify({"error": str(e)}), 500


@app.route("/api/orders/create", methods=["POST"])
def create_order():
    try:
        data = request.json or {}
        name = (data.get('client_name') or '').strip()
        phone = (data.get('client_phone') or '').strip()
        items = data.get('items') or []

        if not name or not phone or not items:
            return jsonify({"success": False, "error": "Заполните имя, телефон и выберите курс"}), 400

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT ID_Student FROM Students WHERE FullName = ? AND Phone = ?", (name, phone))
        student_row = cursor.fetchone()

        if student_row:
            student_id = int(student_row[0])
        else:
            cursor.execute("INSERT INTO Students (FullName, Phone) VALUES (?, ?)", (name, phone))
            cursor.execute("SELECT MAX(ID_Student) FROM Students")
            student_id = int(cursor.fetchone()[0])

        current_date = datetime.now()

        for item in items:
            cursor.execute(
                "INSERT INTO Applications (ID_Student, CourseTitle, TotalPrice, AppDate, Status) VALUES (?, ?, ?, ?, ?)",
                (student_id, str(item['title']), float(item['price']), current_date, "Новая заявка")
            )
            cursor.execute(
                "UPDATE Courses SET Seats = Seats - 1 WHERE ID_Course = ? AND Seats > 0",
                (int(item['id']),)
            )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        print("ОШИБКА /api/orders/create:", e)
        return jsonify({"success": False, "error": str(e)}), 500


def get_or_create_refs(cursor, instructor_name, branch_name):
    instructor_name = (instructor_name or "Не назначен").strip()
    branch_name = (branch_name or "Главный офис").strip()

    cursor.execute("SELECT ID_Instructor FROM Instructors WHERE FullName = ?", (instructor_name,))
    row = cursor.fetchone()
    if row:
        instructor_id = int(row[0])
    else:
        cursor.execute("INSERT INTO Instructors (FullName) VALUES (?)", (instructor_name,))
        cursor.execute("SELECT MAX(ID_Instructor) FROM Instructors")
        instructor_id = int(cursor.fetchone()[0])

    cursor.execute("SELECT ID_Branch FROM Branches WHERE BranchName = ?", (branch_name,))
    row = cursor.fetchone()
    if row:
        branch_id = int(row[0])
    else:
        cursor.execute("INSERT INTO Branches (BranchName) VALUES (?)", (branch_name,))
        cursor.execute("SELECT MAX(ID_Branch) FROM Branches")
        branch_id = int(cursor.fetchone()[0])

    return instructor_id, branch_id


@app.route("/api/manager/add_course", methods=["POST"])
def add_manager_course():
    try:
        data = request.json or {}
        conn = get_db_connection()
        cursor = conn.cursor()

        instructor_id, branch_id = get_or_create_refs(cursor, data.get("instructor"), data.get("branch"))

        title = (data.get("title") or "Новый курс").strip()
        category = (data.get("category") or "B").strip()
        price = float(data.get("price") or 0)
        seats = int(data.get("seats") or 10)

        cursor.execute(
            "INSERT INTO Courses (Title, Category, ID_Instructor, ID_Branch, Price, Seats) VALUES (?, ?, ?, ?, ?, ?)",
            (title, category, instructor_id, branch_id, price, seats)
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        print("ОШИБКА /api/manager/add_course:", e)
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/manager/edit_course", methods=["POST"])
def edit_manager_course():
    try:
        data = request.json or {}
        course_id = int(data.get("id"))
        conn = get_db_connection()
        cursor = conn.cursor()

        instructor_id, branch_id = get_or_create_refs(cursor, data.get("instructor"), data.get("branch"))

        cursor.execute(
            """UPDATE Courses 
               SET Title = ?, Category = ?, ID_Instructor = ?, ID_Branch = ?, Price = ?, Seats = ? 
               WHERE ID_Course = ?""",
            (
                str(data.get("title")),
                str(data.get("category")),
                instructor_id,
                branch_id,
                float(data.get("price") or 0),
                int(data.get("seats") or 0),
                course_id
            )
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        print("ОШИБКА /api/manager/edit_course:", e)
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/manager/delete_course", methods=["POST"])
def delete_manager_course():
    try:
        data = request.json or {}
        course_id = int(data.get("id"))
        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("DELETE FROM Courses WHERE ID_Course = ?", (course_id,))

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        print("ОШИБКА /api/manager/delete_course:", e)
        return jsonify({"success": False, "error": str(e)}), 500


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5088, debug=True)
