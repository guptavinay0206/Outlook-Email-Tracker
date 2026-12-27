import streamlit as st
import msal
import requests
import pandas as pd

from database import (
    setup_database,
    save_email,
    get_all_emails,
    mark_failed_delivery
)

# -------------------------------
# 1. PAGE SETTINGS
# -------------------------------

setup_database()

st.set_page_config(
    page_title="Outlook Email Tracker",
    page_icon="📧",
    layout="wide"
)

st.title("📧 Outlook Email Tracker")
st.write("Track your sent emails, replies and pending responses.")

# -------------------------------
# 2. MICROSOFT SETTINGS
# -------------------------------

CLIENT_ID = st.secrets["CLIENT_ID"]

AUTHORITY = "https://login.microsoftonline.com/consumers"
SCOPES = ["Mail.Read"]

# -------------------------------
# 3. MICROSOFT LOGIN
# -------------------------------

if "token" not in st.session_state:
    st.session_state.token = None

if "flow" not in st.session_state:
    st.session_state.flow = None

if not st.session_state.token:

    st.subheader("Connect your Outlook account")

    if st.button("Connect to Microsoft Outlook"):

        app = msal.PublicClientApplication(
            CLIENT_ID,
            authority=AUTHORITY
        )

        flow = app.initiate_device_flow(scopes=SCOPES)

        if "user_code" not in flow:
            st.error("Unable to start Microsoft login.")
            st.write(flow)
        else:
            st.session_state.flow = flow

    if st.session_state.flow:

        flow = st.session_state.flow
        st.info(flow["message"])

        if st.button("I have completed Microsoft sign-in"):

            app = msal.PublicClientApplication(
                CLIENT_ID,
                authority=AUTHORITY
            )

            with st.spinner("Connecting to Outlook..."):
                result = app.acquire_token_by_device_flow(flow)

            if "access_token" in result:
                st.session_state.token = result["access_token"]
                st.session_state.flow = None
                st.rerun()
            else:
                st.error(
                    result.get(
                        "error_description",
                        "Login failed."
                    )
                )

    st.stop()

# -------------------------------
# 4. GET EMAILS FROM OUTLOOK
# -------------------------------

headers = {
    "Authorization": "Bearer " + st.session_state.token
}

BASE_URL = "https://graph.microsoft.com/v1.0/me/mailFolders"


def get_emails(folder):

    url = f"{BASE_URL}/{folder}/messages"

    params = {
        "$top": 50,
        "$select": (
            "id,subject,conversationId,sentDateTime,"
            "receivedDateTime,from,toRecipients,bodyPreview,"
            "internetMessageId,internetMessageHeaders"
        )
    }

    emails = []

    while url:

        response = requests.get(
            url,
            headers=headers,
            params=params if url.endswith("/messages") else None
        )

        if response.status_code != 200:
            raise Exception(response.text)

        data = response.json()

        emails.extend(data.get("value", []))

        url = data.get("@odata.nextLink")
        params = None

    return emails


# -------------------------------
# 5. DELIVERY FAILURE FUNCTIONS
# -------------------------------

def is_delivery_failure(email):

    sender = email.get("from", {}).get(
        "emailAddress", {}
    ).get("address", "").lower()

    subject = email.get("subject", "").lower()

    failure_senders = [
        "postmaster",
        "mailer-daemon"
    ]

    failure_subjects = [
        "undeliverable",
        "delivery status notification (failure)",
        "delivery has failed",
        "delivery failure",
        "returned mail"
    ]

    sender_match = any(
        name in sender for name in failure_senders
    )

    subject_match = any(
        phrase in subject for phrase in failure_subjects
    )

    return sender_match or subject_match


def get_original_message_id(notification):

    message_headers = notification.get(
        "internetMessageHeaders", []
    )

    possible_headers = [
        "original-message-id",
        "x-original-message-id"
    ]

    for header in message_headers:

        name = header.get("name", "").lower()
        value = header.get("value", "").strip()

        if name in possible_headers and value:
            return value

    return None


def normalize_message_id(message_id):

    if not message_id:
        return ""

    return message_id.strip().strip("<>").strip().lower()


# -------------------------------
# 6. LOAD EMAIL DATA
# -------------------------------

st.subheader("Your Email Dashboard")

if st.button("Refresh Email Data") or "email_data" not in st.session_state:

    try:

        with st.spinner("Fetching your Outlook emails..."):

            # Fetch Outlook emails
            sent_emails = get_emails("sentitems")
            received_emails = get_emails("inbox")

            # Find exact original message ID matches
            failed_message_ids = set()

            for notification in received_emails:

                if not is_delivery_failure(notification):
                    continue

                original_id = get_original_message_id(notification)

                if not original_id:
                    continue

                normalized_id = normalize_message_id(original_id)

                for sent in sent_emails:

                    sent_id = normalize_message_id(
                        sent.get("internetMessageId", "")
                    )

                    if normalized_id == sent_id and sent_id:
                        failed_message_ids.add(sent_id)
                        break

            print(
                "Matched failed delivery emails:",
                len(failed_message_ids)
            )

            rows = []

            for sent in sent_emails:

                conversation_id = sent.get("conversationId")
                sent_date = sent.get("sentDateTime", "")

                sent_internet_id = sent.get(
                    "internetMessageId", ""
                )

                normalized_sent_id = normalize_message_id(
                    sent_internet_id
                )

                matching_replies = []

                for received in received_emails:

                    if (
                        received.get("conversationId") == conversation_id
                        and received.get("receivedDateTime", "") > sent_date
                    ):
                        matching_replies.append(received)

                if matching_replies:

                    latest_reply = max(
                        matching_replies,
                        key=lambda x: x.get("receivedDateTime", "")
                    )

                    sender = latest_reply.get("from", {})

                    sender_email = sender.get(
                        "emailAddress", {}
                    ).get("address", "Unknown")

                    status = "Replied"

                    reply_date = latest_reply.get(
                        "receivedDateTime", ""
                    )

                else:

                    status = "Pending"
                    sender_email = "-"
                    reply_date = "-"

                # Delivery failure takes priority
                if normalized_sent_id in failed_message_ids:

                    status = "Failed Delivery"
                    sender_email = "-"
                    reply_date = "-"

                # Prepare email record
                rows.append({
                    "Subject": sent.get("subject", "No Subject"),
                    "Sent Date": sent_date,
                    "Status": status,
                    "Reply From": sender_email,
                    "Reply Date": reply_date
                })

                # Save or update SQLite record
                save_email(
                    sent.get("id", ""),
                    sent.get("subject", "No Subject"),
                    sent_date,
                    status,
                    sender_email,
                    reply_date,
                    sent_internet_id
                )

                # Update database for confirmed matches
                if normalized_sent_id in failed_message_ids:
                    mark_failed_delivery(sent_internet_id)

            # Update dashboard session data
            st.session_state.email_data = rows

            # Load saved database records
            saved_emails = get_all_emails()

            db_df = pd.DataFrame(
                saved_emails,
                columns=[
                    "ID",
                    "Subject",
                    "Sent Date",
                    "Status",
                    "Reply From",
                    "Reply Date",
                    "Message ID"
                ]
            )

            st.subheader("Emails Stored in Database")
            st.dataframe(db_df, use_container_width=True)

    except Exception as e:

        st.error("Unable to retrieve emails.")
        st.code(str(e))
        st.stop()


# -------------------------------
# 7. DASHBOARD STATISTICS
# -------------------------------

rows = st.session_state.email_data

df = pd.DataFrame(
    rows,
    columns=[
        "Subject",
        "Sent Date",
        "Status",
        "Reply From",
        "Reply Date"
    ]
)

total_sent = len(df)

if total_sent > 0:

    replied = int((df["Status"] == "Replied").sum())
    pending = int((df["Status"] == "Pending").sum())
    percentage = round((replied / total_sent) * 100, 2)

else:

    replied = 0
    pending = 0
    percentage = 0


# -------------------------------
# 8. DISPLAY METRICS
# -------------------------------

col1, col2, col3, col4, col5 = st.columns(5)

col1.metric("Total Emails Sent", total_sent)
col2.metric("Replies Received", replied)
col3.metric("Pending Replies", pending)
col4.metric("Reply Percentage", f"{percentage}%")

failed = int((df["Status"] == "Failed Delivery").sum())

col5.metric("Failed Delivery", failed)


# -------------------------------
# 9. EMAIL STATUS CHART
# -------------------------------

st.subheader("📊 Email Reply Statistics")

if total_sent > 0:

    chart_data = pd.DataFrame({
        "Status": [
            "Replied",
            "Pending",
            "Failed Delivery"
        ],
        "Emails": [
            replied,
            pending,
            failed
        ]
    })

    st.bar_chart(
        chart_data,
        x="Status",
        y="Emails"
    )

else:

    st.info("No sent emails found.")


# -------------------------------
# 10. EMAIL DETAILS TABLE
# -------------------------------

st.subheader("📋 Email Tracking Details")

if total_sent > 0:

    search = st.text_input(
        "Search emails by subject"
    )

    filtered_df = df[
        df["Subject"].str.contains(
            search,
            case=False,
            na=False
        )
    ]

    status_filter = st.selectbox(
        "Filter by status",
        [
            "All",
            "Replied",
            "Pending",
            "Failed Delivery"
        ]
    )

    if status_filter != "All":

        filtered_df = filtered_df[
            filtered_df["Status"] == status_filter
        ]

    st.dataframe(
        filtered_df,
        use_container_width=True,
        hide_index=True
    )

    csv = filtered_df.to_csv(index=False).encode("utf-8")

    st.download_button(
        "Download Email Report",
        data=csv,
        file_name="email_tracking_report.csv",
        mime="text/csv"
    )

else:

    st.info("Your email list is empty.")


# -------------------------------
# 11. LOGOUT
# -------------------------------

st.divider()

if st.button("Disconnect Outlook"):

    st.session_state.token = None
    st.session_state.flow = None
    st.session_state.pop("email_data", None)

    st.rerun()