# WhatsApp Bulk Sender

A Python automation script that reads contacts from an Excel spreadsheet and sends a customized WhatsApp message to each number. It uses Selenium to automate WhatsApp Web, allowing you to send bulk messages without manually saving the numbers to your contacts.

## Features

- Reads contacts directly from an Excel file (`Recipients data.xlsx`).
- Automatically formats numbers to include country codes.
- Supports randomized delays between messages to avoid bans.
- Handles invalid numbers gracefully and saves them to a separate Excel file (`Invalid Numbers.xlsx`).

## Prerequisites

- **Python 3.x** installed.
- **Google Chrome** installed.
- Required Python packages: `pandas`, `selenium`, `openpyxl`.

## Installation & Setup

1. **Install dependencies:** Run `install.bat` to automatically install the required Python packages, or run:
   ```bash
   pip install pandas selenium openpyxl
   ```
2. **Prepare your data:** Ensure your Excel file is named `Recipients data.xlsx` and place it in the same directory as the script. The script expects the numbers in specific columns (default columns F and G in the 'Recipients' sheet).
3. **Configure the script:** Open `whatsapp_sender.py` in a text editor to modify the `MESSAGE`, `COUNTRY_CODE`, `CONTACT_COLUMNS`, and delay settings if necessary.

## Usage

1. Run the script by double-clicking `run.bat` or by executing the following in your terminal:
   ```bash
   python whatsapp_sender.py
   ```
2. A Chrome browser window will open displaying WhatsApp Web. **Scan the QR code** with your phone to log in.
3. Wait for your chats to fully load, then go back to the command prompt/terminal and press **ENTER** to start the bulk sending process.
4. The script will automatically open a chat for each contact and send the message, pausing randomly between messages.
5. Invalid or failed numbers are automatically exported to `Invalid Numbers.xlsx` after execution.

## Disclaimer

This script is for educational purposes only. Automated bulk messaging can violate WhatsApp's Terms of Service and result in your account being banned. Use it responsibly and at your own risk.
