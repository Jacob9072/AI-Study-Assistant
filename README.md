# AI Study Assistant

A desktop AI-powered study application built with Python, PySide6, SQLite, and Ollama. Designed to help students learn, organize study materials, and practice with AI-generated study tools.

## Features

- **AI Chatbot:** Tutor, Study, and General Assistant modes.
- **Voice Tutor:** Ask questions using voice input.
- **Image Questions:** Upload images and ask the AI questions about them.
- **Document Import:** Extract study material from PDF, DOCX, PPTX, TXT, and XLSX files.
- **AI Flashcards:** Generate flashcards from study materials, track mastery, and review decks.
- **AI Quizzes:** Generate multiple-choice quizzes with adjustable difficulty and explanations.
- **Persistent Storage:** Save conversations, flashcard decks, and quiz attempts using SQLite.
- **Ollama Integration:** Run AI models locally on your computer.
- **Automatic Setup Checks:** Detect missing Ollama installations and AI models.

## Technologies

- Python 3.13
- PySide6
- Ollama
- SQLite
- PyMuPDF
- python-docx
- python-pptx
- openpyxl
- SpeechRecognition
- PyInstaller

## Requirements

- Windows 10 or 11
- Ollama installed
- The `gemma3:4b` model
- Internet connection for initial model download and voice recognition

## Installation

1. Download and install Ollama from https://ollama.com/download.
2. Download or clone this repository.
3. Install the required Python packages.
4. Run the application using `python main.py`.

Download the AI model with:

```bash
ollama pull gemma3:4b
```

## Running the Application

```bash
python main.py
```

## Windows Executable

A packaged Windows version will be available in the GitHub Releases section.

Ollama and the `gemma3:4b` model must be installed separately. The model is not bundled with the executable.

## Project Purpose

This project was developed to explore desktop application development, AI integration, database management, document processing, speech recognition, and user interface design.