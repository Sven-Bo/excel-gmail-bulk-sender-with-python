# Excel Gmail Bulk Sender with Python 📧

This tool lets you send personalized bulk emails directly from Excel using Python and Gmail. It's perfect for automating email campaigns, sending reports, or any task that involves reaching multiple recipients efficiently.

> **Updated November 2026:** The Gmail Excel Blaster that this tool linked to (in its finished-sending message and in the Excel file) is retired. Its successor is [SheetCourier](https://pythonandvba.com/sheetcourier/), my mail merge app for Gmail and Outlook, so the links in `gmail_bulk_sender.py` and in the Excel file now point there. The app password guide link was updated too, because the old docs address no longer works. The email-sending code itself did not change.

[![Download Files](https://img.shields.io/badge/Download-Files-blue?style=for-the-badge&logo=github)](gmail_bulk_sender)

![Demo](demo.png)

## Features
- Send emails to multiple recipients with just one click.
- Include CC, attachments, and placeholders for personalized content.
- Fully customizable email content from Excel.

## Installation
1. **Install Python**:
   - Make sure Python is installed on your system. You can download it from [python.org](https://www.python.org/downloads/).

2. **Install Required Libraries**:
   - Open a terminal or command prompt and run:
     ```bash
     pip install xlwings
     ```

3. **Enable Macros in Excel**:
   - This tool uses Excel macros for interaction with Python. Ensure that macros are enabled in your Excel settings.

4. **Set Up Gmail App Password**:
   - For security, Gmail requires an app password instead of your regular password.
   - Follow this [tutorial](https://pythonandvba.com/docs/sheetcourier/guides/sheetcourier-connect-gmail/) to create your app password (steps 1 and 2 apply to this tool as well).

## Usage
1. Open the Excel file.
2. Fill in the **Sender Email** and **App Password** in the `SEND_LIST` sheet.
3. Add recipients, email content, and attachments in the `SEND_LIST` sheet.
4. Write your email body in the `EMAIL_BODY` sheet.
5. Click the **Send Emails** button to start sending!

## Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/FA2awDU9AV8/0.jpg)](https://youtu.be/FA2awDU9AV8)

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
