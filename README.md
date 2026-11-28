# AI Meeting Summarizer & Action Item Extractor

**Generative AI Capstone Project | Great Learning – IIT Bombay**

An AI-powered meeting assistant that converts audio recordings, video recordings, and meeting transcripts into structured meeting summaries, key decisions, and actionable tasks using Google's Gemini AI models.

## 🚀 Live Application

[Launch AI Meeting Summarizer](https://ai-meeting-summarizer-95ib5xatzubhpdg4gzmdhk.streamlit.app/)

## 📌 Project Overview

Meetings often generate lengthy discussions, making it difficult to identify important decisions, responsibilities, and follow-up actions.

This project addresses that challenge by using Generative AI to process meeting conversations and automatically generate structured, easy-to-understand reports.

The application supports multilingual meeting conversations, including Hindi, Marathi, English, and mixed-language discussions.

## ✨ Key Features

- **Audio Upload:** Upload meeting recordings for AI-powered transcription.
- **Video Upload:** Process video recordings to extract meeting conversations.
- **Manual Transcript Input:** Paste an existing meeting transcript.
- **Automatic Language Detection:** Detect spoken languages and preserve the original language in transcripts.
- **Speaker Identification:** Generate neutral speaker labels where distinguishable.
- **Transcript Review:** Review and edit generated transcripts.
- **AI Meeting Summary:** Generate concise executive summaries and key discussion points.
- **Decision Extraction:** Identify important meeting decisions.
- **Action Item Extraction:** Extract tasks, owners, deadlines, and status where supported by the conversation.
- **Risk Identification:** Highlight potential issues and risks discussed during meetings.
- **Multiple Export Formats:** Download meeting reports in PDF, Excel, and TXT formats.

## 🌐 Language Support

The application has been tested with:

- English
- Hindi
- Marathi
- Mixed Hindi-English conversations

Transcripts are maintained in the original spoken language rather than automatically translated into English.

## ⚙️ Technology Stack

| Component | Technology |
|---|---|
| Programming Language | Python |
| User Interface | Streamlit |
| Generative AI | Google Gemini API |
| Audio and Video Processing | Gemini API |
| Data Processing | Python |
| Excel Export | OpenPyXL |
| PDF Generation | ReportLab |
| Configuration Management | Python Dotenv |
| Version Control | Git and GitHub |
| Deployment | Streamlit Community Cloud |

## 🏗️ Application Workflow

1. User uploads an audio/video recording or pastes a transcript.
2. Gemini AI processes the recording and generates a transcript where applicable.
3. The application detects the spoken language.
4. The user reviews and edits the transcript.
5. Gemini AI analyses the conversation.
6. The application generates structured meeting outputs.
7. The user reviews the summary and action items.
8. Meeting reports can be downloaded in PDF, Excel, and TXT formats.

## 📂 Project Structure

```text
AI-Meeting-Summarizer/
│
├── app.py
├── requirements.txt
├── .gitignore
└── README.md
```

## 💻 Installation and Setup

### Prerequisites

- Python 3.10 or compatible version
- Git
- Google Gemini API key

### 1. Clone the repository

```bash
git clone https://github.com/govindsaraf19-hash/AI-Meeting-Summarizer.git
```

### 2. Navigate to the project directory

```bash
cd AI-Meeting-Summarizer
```

### 3. Create a virtual environment

```bash
python -m venv .venv
```

Activate it on Windows:

```bash
.venv\Scripts\activate
```

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

### 5. Configure environment variables

Create a `.env` file in the project directory and configure the Gemini API credentials and model names required by the application.

Do not upload your API key or `.env` file to GitHub.

### 6. Run the application

```bash
streamlit run app.py
```

The application will open in your local browser.

## 📊 Export Functionality

The application provides three downloadable report formats:

- **PDF:** Formatted meeting report for sharing and documentation.
- **Excel:** Editable meeting summary and action-item worksheets.
- **TXT:** Editable text-based meeting report.

## 🧪 Testing and Validation

The application has been tested locally and on Streamlit Community Cloud.

| Test Area | Result |
|---|---|
| Audio transcription | Successful |
| Video transcription | Successful |
| Hindi transcription | Successful |
| Marathi transcription | Successful |
| English transcription | Successful |
| Mixed Hindi-English | Successful |
| Meeting summarisation | Successful |
| PDF export | Successful |
| Excel export | Successful |
| TXT export | Successful |

These results represent functional testing and are not formal benchmark evaluations.

## ⚠️ Limitations

- Transcription accuracy depends on audio quality, background noise, and speaker clarity.
- Speaker identification may not always be accurate.
- Owners and deadlines can only be extracted when sufficiently supported by the conversation.
- AI-generated summaries and action items require human review before operational use.
- Processing time depends on recording length, file size, and API availability.

## 🔮 Future Enhancements

- Real-time meeting transcription and summarisation.
- Improved speaker diarisation.
- Calendar integration and automated meeting scheduling.
- Email and collaboration-platform integrations.
- Meeting history and searchable archives.
- Advanced analytics and meeting insights.

## 👨‍💻 Project Information

**Project:** AI Meeting Summarizer and Action Item Extractor

**Learner:** Govind Pralhad Saraf

**Programme:** Certificate in Generative AI – IIT Bombay

**Learning Platform:** Great Learning

**Repository:** [GitHub – AI Meeting Summarizer](https://github.com/govindsaraf19-hash/AI-Meeting-Summarizer)

**Live Application:** [Streamlit Deployment](https://ai-meeting-summarizer-95ib5xatzubhpdg4gzmdhk.streamlit.app/)

---

*Developed as a Generative AI capstone project to demonstrate practical applications of Large Language Models in meeting productivity and information extraction.*
