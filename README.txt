SIKA WhatsApp Messenger - Desktop

Requirements:
  python -m pip install openpyxl pywinauto pywin32 pyperclip

Run:
  python app.py

Before running:
  1. Open WhatsApp Business Desktop and make sure you are logged in.
  2. Prepare an .xlsx file whose first row contains a column named Phone.
  3. Import the Excel file and enter the shared message.

Behavior:
  - Uses the already-open WhatsApp Desktop window; it does not open Chrome or WhatsApp Web.
  - Searches each phone number and enters the message in the chat composer.
  - Does NOT click Send. You must review and send manually.
  - Waits 15 seconds between contacts, as in the previous project.
  - Saves results to logs/sending_results.xlsx.

If the WhatsApp Desktop interface changes, UI element selectors may need adjustment.
Use only with recipients who have agreed to receive your messages.
