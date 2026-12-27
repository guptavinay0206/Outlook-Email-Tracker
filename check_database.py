import sqlite3
from pathlib import Path

# Find database in the same folder as this file
db_path = Path(__file__).with_name("email_tracker.db")

print("Database location:", db_path.resolve())

conn = sqlite3.connect(db_path)
cursor = conn.cursor()

# Count all records
cursor.execute("SELECT COUNT(*) FROM emails")
total = cursor.fetchone()[0]

print("\nTotal records:", total)

# Display all records
cursor.execute("""
SELECT id, message_id, subject, sent_date, status
FROM emails
ORDER BY id
""")

records = cursor.fetchall()

print("\nEMAIL RECORDS\n")

for record in records:
    print(record)

conn.close()