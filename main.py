import msal
import requests

# --------------------------------
# 1. MICROSOFT ACCOUNT SETTINGS
# --------------------------------

CLIENT_ID = "57c70c7d-abe2-41d0-9e1c-5eff0fec68c1"

AUTHORITY = "https://login.microsoftonline.com/consumers"

SCOPES = ["Mail.Read"]

# --------------------------------
# 2. MICROSOFT LOGIN
# --------------------------------

app = msal.PublicClientApplication(
    CLIENT_ID,
    authority=AUTHORITY
)

flow = app.initiate_device_flow(scopes=SCOPES)

if "user_code" not in flow:
    print("Unable to start login.")
    print(flow)
    raise SystemExit()

print(flow["message"])

result = app.acquire_token_by_device_flow(flow)

if "access_token" not in result:
    print("Login failed:")
    print(result.get("error_description"))
    raise SystemExit()

print("\nSuccessfully connected to Outlook!")

# --------------------------------
# 3. CONNECT TO OUTLOOK
# --------------------------------

headers = {
    "Authorization": "Bearer " + result["access_token"]
}

BASE_URL = "https://graph.microsoft.com/v1.0/me/mailFolders"

# --------------------------------
# 4. FUNCTION TO GET EMAILS
# --------------------------------

def get_emails(folder):

    url = f"{BASE_URL}/{folder}/messages"

    params = {
        "$top": 50,
        "$select": (
            "subject,conversationId,sentDateTime,"
            "receivedDateTime,toRecipients,from"
        )
    }

    response = requests.get(
        url,
        headers=headers,
        params=params
    )

    if response.status_code != 200:
        print("Error retrieving", folder)
        print(response.text)
        raise SystemExit()

    return response.json().get("value", [])


# --------------------------------
# 5. GET SENT AND RECEIVED EMAILS
# --------------------------------

print("\nFetching your sent emails...")

sent_emails = get_emails("sentitems")

print("Fetching your received emails...")

received_emails = get_emails("inbox")

print("\nSent emails:", len(sent_emails))
print("Received emails:", len(received_emails))


# --------------------------------
# 6. CHECK FOR REPLIES
# --------------------------------

print("\n========== EMAIL TRACKING REPORT ==========\n")

replied = 0
pending = 0

for sent in sent_emails:

    subject = sent.get("subject", "No Subject")

    conversation_id = sent.get("conversationId")

    sent_date = sent.get("sentDateTime", "")

    matching_replies = []

    for received in received_emails:

        if received.get("conversationId") == conversation_id:

            received_date = received.get("receivedDateTime", "")

            if received_date > sent_date:
                matching_replies.append(received)

    print("Subject:", subject)
    print("Sent Date:", sent_date)

    if matching_replies:

        replied += 1

        latest_reply = max(
            matching_replies,
            key=lambda email: email.get("receivedDateTime", "")
        )

        sender = latest_reply.get("from", {})
        sender_address = sender.get("emailAddress", {}).get(
            "address", "Unknown"
        )

        print("Status: REPLIED")
        print("Reply From:", sender_address)
        print(
            "Reply Date:",
            latest_reply.get("receivedDateTime")
        )

    else:

        pending += 1

        print("Status: PENDING")
        print("No matching reply found in Inbox.")

    print("------------------------------------------")


# --------------------------------
# 7. FINAL SUMMARY
# --------------------------------

print("\n========== FINAL SUMMARY ==========")

print("Total sent emails:", len(sent_emails))
print("Replies received:", replied)
print("Awaiting replies:", pending)

print("\nReply percentage:")

if sent_emails:
    percentage = (replied / len(sent_emails)) * 100
    print(round(percentage, 2), "%")
else:
    print("No sent emails found.")

print("\nEmail tracking completed!")