from database import save_email, get_all_emails

# Insert sample email
save_email(
    "Test Email",
    "2026-12-27",
    "Pending",
    "-",
    "-"
)

# Display saved emails
emails = get_all_emails()

for email in emails:
    print(email)