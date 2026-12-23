# Smart Mess Management System

A web-based Mess Management System developed using Python, Flask, MySQL, HTML, CSS, and JavaScript to simplify and manage daily mess operations.

## Features

- **Dashboard:** Overview of students, payments, expenses, and daily meals.
- **Student Management:** Add, edit, view, and delete student records.
- **Meal Management:** Record daily breakfast, lunch, and dinner.
- **Meal Reports:** View monthly and student-wise meal reports.
- **Billing System:** Calculate monthly student bills automatically.
- **Payment Management:** Record payments and track pending balances.
- **Expense Management:** Add, edit, delete, and track mess expenses.
- **Profit & Loss Report:** View monthly financial performance.
- **PDF & Excel Reports:** Download student billing reports.

## Technologies Used

- Python
- Flask
- MySQL
- HTML5
- CSS3
- JavaScript
- Chart.js
- OpenPyXL

## Meal Rates

| Meal | Rate |
|---|---:|
| Breakfast | ₹30 |
| Lunch | ₹40 |
| Dinner | ₹50 |

## Project Setup

1. Clone the repository:

   ```bash
   git clone https://github.com/msadiquemau/Smart-Mess-Management-System.git
   ```

2. Open the project folder:

   ```bash
   cd Smart-Mess-Management-System
   ```

3. Create and activate a virtual environment:

   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   ```

4. Install the required packages:

   ```bash
   pip install flask mysql-connector-python python-dotenv openpyxl
   ```

5. Create a MySQL database named:

   ```sql
   CREATE DATABASE mess_management;
   ```

6. Create a `.env` file in the project root and configure your own database credentials:

   ```env
   DB_HOST=localhost
   DB_USER=root
   DB_PASSWORD=your_mysql_password
   DB_NAME=mess_management
   ```

   Make sure the required database tables are created before running the application.

7. Run the Flask application:

   ```bash
   python app.py
   ```

8. Open your browser and visit:

   `http://127.0.0.1:5000/`

## Author

**Mohammad Sadique**

B.Tech – Data Science  
Maulana Azad National Urdu University (MANUU)

GitHub: [msadiquemau](https://github.com/msadiquemau)

---

*This project was developed as a learning and portfolio project to practice Python, Flask, MySQL, and web application development.*
---

## 📸 Project Screenshots

### Dashboard
![Dashboard](static/screenshots/dashboard.png)

### Student Management
![Students](static/screenshots/students.png)

### Meal Management
![Meals](static/screenshots/MEALS.png)

### Payment Management
![Payments](static/screenshots/payments.png)

### Expense Management
![Expenses](static/screenshots/expenses.png)

### Monthly Meals Report
![Monthly Meals Report](static/screenshots/monthly%20meals%20report.png)

### Student-wise Report
![Student-wise Report](static/screenshots/studentwise_report.png)

### Student Bill Report
![Student Bill Report](static/screenshots/studentwise_billreport.png)

### Profit & Loss Report
![Profit & Loss](static/screenshots/profit_loss.png)