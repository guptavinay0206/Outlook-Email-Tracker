import sqlite3
from pathlib import Path

DB_NAME = Path(__file__).resolve().with_name("email_tracker.db")


def connect_db():
    return sqlite3.connect(DB_NAME)


def setup_database():

    conn = connect_db()
    cursor = conn.cursor()

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS emails (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        subject TEXT,
        sent_date TEXT,
        status TEXT,
        reply_from TEXT,
        reply_date TEXT,
        message_id TEXT,
        internet_message_id TEXT
    )
    """)

    cursor.execute("PRAGMA table_info(emails)")
    columns = [column[1] for column in cursor.fetchall()]

    if "message_id" not in columns:
        cursor.execute("""
        ALTER TABLE emails ADD COLUMN message_id TEXT
        """)

    if "internet_message_id" not in columns:
        cursor.execute("""
        ALTER TABLE emails ADD COLUMN internet_message_id TEXT
        """)

    cursor.execute("""
    CREATE UNIQUE INDEX IF NOT EXISTS idx_message_id
    ON emails(message_id)
    """)

    conn.commit()
    conn.close()


def save_email(message_id, subject, sent_date,
               status, reply_from, reply_date,
               internet_message_id=None):

    conn = connect_db()
    cursor = conn.cursor()

    cursor.execute("""
    INSERT INTO emails
    (message_id, subject, sent_date, status,
     reply_from, reply_date, internet_message_id)
    VALUES (?, ?, ?, ?, ?, ?, ?)

    ON CONFLICT(message_id) DO UPDATE SET
        subject = excluded.subject,
        sent_date = excluded.sent_date,
        status = CASE
            WHEN emails.status = 'Failed Delivery'
            THEN emails.status
            ELSE excluded.status
        END,
        reply_from = excluded.reply_from,
        reply_date = excluded.reply_date,
        internet_message_id = excluded.internet_message_id
    """, (
        message_id,
        subject,
        sent_date,
        status,
        reply_from,
        reply_date,
        internet_message_id
    ))

    conn.commit()
    conn.close()


def mark_failed_delivery(internet_message_id):

    conn = connect_db()
    cursor = conn.cursor()

    cursor.execute("""
    UPDATE emails
    SET status = 'Failed Delivery'
    WHERE internet_message_id = ?
    """, (internet_message_id,))

    updated = cursor.rowcount

    conn.commit()
    conn.close()

    return updated


def get_all_emails():

    conn = connect_db()
    cursor = conn.cursor()

    cursor.execute("""
    SELECT id, subject, sent_date, status,
           reply_from, reply_date, message_id
    FROM emails
    WHERE message_id IS NOT NULL
    """)

    records = cursor.fetchall()

    conn.close()

    return records


def test_failed_delivery_storage():

    conn = connect_db()
    cursor = conn.cursor()

    test_id = "TEMP_FAILED_DELIVERY_TEST"

    cursor.execute("""
    INSERT INTO emails
    (message_id, subject, sent_date, status,
     reply_from, reply_date, internet_message_id)
    VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        test_id,
        "Temporary Delivery Test",
        "2026-12-28",
        "Failed Delivery",
        "-",
        "-",
        "TEMP_INTERNET_MESSAGE_ID"
    ))

    cursor.execute("""
    SELECT status FROM emails
    WHERE message_id = ?
    """, (test_id,))

    result = cursor.fetchone()

    conn.rollback()
    conn.close()

    return result[0] if result else "Test Failed"


if __name__ == "__main__":
    setup_database()
    print("Database updated successfully!")