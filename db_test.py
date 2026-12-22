
import os
import mysql.connector
from dotenv import load_dotenv

load_dotenv()

try:
    db = mysql.connector.connect(
        host=os.getenv("DB_HOST", "localhost"),
        user=os.getenv("DB_USER", "root"),
        password=os.getenv("DB_PASSWORD"),
        database=os.getenv("DB_NAME", "mess_management")
    )

    if db.is_connected():
        print("MySQL Database Connected Successfully!")

    db.close()

except mysql.connector.Error as error:
    print("Database Connection Error:", error)
