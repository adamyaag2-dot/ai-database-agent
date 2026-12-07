# AI Database Agent

A WhatsApp chatbot that lets employees ask questions about products and materials by text or voice note. It answers product questions directly. For material and cost questions, it writes a SQL query, runs it against a MySQL database, and sends the results back as a formatted Excel spreadsheet.

> All company names, product data, and prices in this repository are fictional.

## Technologies Used
- n8n
- WhatsApp Business Cloud API
- OpenAI API
- Python (Flask, openpyxl)
- JavaScript
- Google Cloud Platform
- MySQL

## How It Works
A user sends a text or voice message to the WhatsApp chatbot. Voice messages are first transcribed to text with OpenAI Whisper. An AI agent then reads the message and decides whether it is asking for information from the database or asking something else.

If the user is asking something else, such as a product spec or a link to a datasheet, the agent answers directly and the reply is sent back as a WhatsApp message.

If the user is requesting information from the database, the agent translates the question into a SQL query using only the fields defined in the schema. The query results are converted to JSON and sent to a Python service hosted on a Google Cloud VM, which turns them into an Excel file (.xlsx). The file is then sent back to the user in the WhatsApp chat, where they can download it.

## Files
- `sql-chatbot-workflow.json`: n8n workflow export
- `xlsx_function.py`: Python service that converts JSON to Excel
- `requirements.txt`: Python dependencies
