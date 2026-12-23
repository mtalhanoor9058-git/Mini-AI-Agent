# Mini AI Agent

A smart desktop AI assistant built with Python.

## Features

1. AI Chat - Ask questions and receive AI-generated answers.
2. PowerPoint Generator - Create formatted presentations by entering a topic and slide count.
3. Email Assistant - Open Gmail with a pre-filled recipient, subject, and message.

## Technologies Used

- Python
- Ollama
- Llama 3.2:1b
- CustomTkinter
- python-pptx
- Requests

## Requirements

- Python 3
- Ollama
- Llama 3.2:1b model

## Installation

1. Install Python.
2. Install Ollama from https://ollama.com/
3. Open PowerShell and download the model:

   ollama pull llama3.2:1b

4. Open the project folder in PowerShell.
5. Install Python dependencies:

   pip install -r requirements.txt

6. Run the application:

   python gui.py

## How to Use

- Open AI Chat to ask questions.
- Open PowerPoint to generate a presentation.
- Open Email to prepare an email in Gmail.

Note: The Email Assistant opens Gmail with pre-filled details. The user must attach the presentation and send the email manually.

## Project Structure

- main.py - AI logic and main functions.
- gui.py - Desktop graphical interface.
- requirements.txt - Required Python packages.
- Generated_Presentations - Generated PowerPoint files.

## Security

Never upload API keys, passwords, or private environment files to GitHub.

## Author

Mini AI Agent Project
