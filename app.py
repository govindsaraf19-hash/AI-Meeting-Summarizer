import os
import json
import re
import mimetypes
import time
import tempfile
from pathlib import Path
from io import BytesIO
from datetime import datetime
from xml.sax.saxutils import escape

import streamlit as st
from dotenv import load_dotenv
from google import genai
from google.genai import types

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table as PDFTable,
    TableStyle,
)


# =====================================================
# 1. CONFIGURATION
# =====================================================

load_dotenv()

st.set_page_config(
    page_title="AI Meeting Summarizer",
    page_icon="📑",
    layout="wide",
)

API_KEY = os.getenv("GEMINI_API_KEY")
MODEL_NAME = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
AUDIO_MODEL_NAME = os.getenv("GEMINI_AUDIO_MODEL", MODEL_NAME)
VIDEO_MODEL_NAME = os.getenv("GEMINI_VIDEO_MODEL", MODEL_NAME)

if not API_KEY:
    st.error(
        "Gemini API key not found. Add GEMINI_API_KEY=your_key "
        "to your .env file, save it, and restart Streamlit."
    )
    st.stop()

client = genai.Client(api_key=API_KEY)


# =====================================================
# 2. COMMON HELPERS
# =====================================================

def clean_text(value, default="Not specified"):
    """Return a clean, display-safe string."""
    if value is None:
        return default
    value = str(value).strip()
    return value if value else default


def clean_list(value):
    """Normalize a JSON list into non-empty strings."""
    if not isinstance(value, list):
        return []
    return [str(item).strip() for item in value if str(item).strip()]


def clean_participants(value):
    """Keep actual names; discard generic diarization labels such as Speaker 1."""
    if not isinstance(value, list):
        return []

    participants = []
    seen = set()

    for item in value:
        name = str(item).strip()
        if not name:
            continue

        # Speaker labels are transcription placeholders, not participant names.
        if re.fullmatch(
            r"(?:speaker|spk|unknown speaker|unknown)\s*#?\s*\d*",
            name,
            flags=re.IGNORECASE,
        ):
            continue

        key = name.casefold()
        if key not in seen:
            seen.add(key)
            participants.append(name)

    return participants


def find_speaker_labels(transcript):
    """Return neutral speaker labels found in a transcript, in numeric order."""
    found = {
        int(number)
        for number in re.findall(
            r"\[?\s*(?:speaker|spk)\s*#?\s*(\d+)\s*\]?",
            transcript or "",
            flags=re.IGNORECASE,
        )
    }
    return [f"Speaker {number}" for number in sorted(found)]


def apply_speaker_mapping(transcript, mapping):
    """Replace neutral speaker tags with names confirmed by the user."""
    result = transcript or ""

    for speaker_label, person_name in mapping.items():
        replacement = (person_name or "").strip() or speaker_label

        # Convert [Speaker 2] markers into readable speaker-turn headings.
        bracket_pattern = rf"\[\s*{re.escape(speaker_label)}\s*\]"
        result = re.sub(
            bracket_pattern,
            lambda _match, name=replacement: f"\n{name}: ",
            result,
            flags=re.IGNORECASE,
        )

        # Also support plain labels such as Speaker 2:
        plain_pattern = rf"(?im)(?<![\w]){re.escape(speaker_label)}\s*:"
        result = re.sub(
            plain_pattern,
            lambda _match, name=replacement: f"\n{name}:",
            result,
            flags=re.IGNORECASE,
        )

    result = re.sub(r"\n{3,}", "\n\n", result)
    return result.strip()


def normalize_report(data):
    """Validate the report structure returned by Gemini."""
    if not isinstance(data, dict):
        raise ValueError("The AI response was not a JSON object.")

    report = {
        "meeting_title": clean_text(data.get("meeting_title")),
        "participants": clean_participants(data.get("participants")),
        "executive_summary": clean_text(data.get("executive_summary")),
        "discussion_points": [],
        "decisions": clean_list(data.get("decisions")),
        "action_items": [],
        "risks": clean_list(data.get("risks")),
        "next_meeting": clean_text(data.get("next_meeting")),
    }

    discussion_points = data.get("discussion_points", [])
    if isinstance(discussion_points, list):
        for item in discussion_points:
            if isinstance(item, dict):
                report["discussion_points"].append({
                    "topic": clean_text(item.get("topic")),
                    "details": clean_text(item.get("details")),
                })

    action_items = data.get("action_items", [])
    if isinstance(action_items, list):
        for item in action_items:
            if not isinstance(item, dict):
                continue

            task = clean_text(item.get("task"))
            if task == "Not specified":
                continue

            action_type = clean_text(item.get("type"), "Assigned task")
            allowed_types = {
                "Assigned task",
                "Progress update request",
                "Other explicit follow-up",
            }
            if action_type not in allowed_types:
                action_type = "Assigned task"

            status = clean_text(item.get("status"), "Pending")
            if status not in {"Pending", "In Progress", "Completed", "Blocked"}:
                status = "Pending"

            report["action_items"].append({
                "task": task,
                "type": action_type,
                "owner": clean_text(item.get("owner")),
                "deadline": clean_text(item.get("deadline")),
                "status": status,
            })

    if not report["discussion_points"]:
        report["discussion_points"] = [{
            "topic": "Not specified",
            "details": "No discussion points identified.",
        }]

    if not report["decisions"]:
        report["decisions"] = ["No confirmed decisions identified."]

    if not report["risks"]:
        report["risks"] = ["No explicit risks or blockers identified."]

    return report


def apply_user_metadata(report, title, meeting_date, participants_text):
    """Apply user-entered metadata without inventing meeting facts."""
    report = dict(report)
    if title.strip():
        report["meeting_title"] = title.strip()

    report["meeting_date"] = meeting_date.strip() or "Not specified"

    if participants_text.strip():
        report["participants"] = [
            name.strip()
            for name in participants_text.split(",")
            if name.strip()
        ]
    else:
        report["participants"] = report.get("participants", [])

    return report


# =====================================================
# 3. GEMINI MEETING ANALYSIS
# =====================================================

def analyze_meeting(transcript):
    prompt = f"""
You are an expert meeting assistant and business reporting specialist.

Analyze the meeting transcript and return ONLY valid JSON.

LANGUAGE RULES:
- Automatically identify the primary language used in the transcript.
- Write the human-readable report values (title, summary, discussion details, decisions, tasks, owners when appropriate, risks and next-meeting details) in the same primary language as the transcript.
- Preserve the original script for Hindi, Marathi and other regional-language content. Do not translate the report into English unless the transcript is primarily English.
- For meetings that switch between languages, use the dominant language for the report while preserving important names, technical terms and phrases in their original form.
- Keep the JSON property names and the action-item type/status values in the exact English forms required by the application schema.

STRICT ACCURACY RULES:
1. Use only information explicitly stated or clearly supported by the transcript.
2. Never invent names, tasks, deadlines, decisions, participants, or facts.
3. Distinguish confirmed decisions from discussion points and suggestions.
4. Include an action item only when a task or follow-up was explicitly assigned,
   directly requested of a person, or clearly agreed by participants.
5. A direct request for a progress update is an action item. Classify it as
   "Progress update request".
6. A general objective, idea, topic, or wish is NOT an action item unless someone
   is explicitly asked or agrees to do something.
7. Do not create action items merely by converting discussion points into tasks.
8. If an owner is not clear, use "Not specified".
9. If a deadline is not stated, use "Not specified".
10. Set every newly extracted action item's status to "Pending".
11. Use "Assigned task" for a clearly assigned task, "Progress update request"
    for a direct request to provide a status/progress update, and
    "Other explicit follow-up" for another clearly agreed follow-up.
12. If no decisions, action items, or risks are identified, return an empty list
    for that field.
13. Do not calculate or guess calendar dates from relative references such as
    "next Monday".
14. Participants must be actual human names explicitly identified as attendees
     or speakers in the transcript. Never include diarization placeholders such as
     "Speaker 1", "Speaker 2", "Unknown", or "Unknown Speaker" in participants.
15. Do not treat every person mentioned as a participant. Include a named person
     only when the transcript supports that they attend, speak, or are expected to
     join the meeting. Do not invent or expand names.
16. If the meeting title is not clear, return "Not specified".

Return exactly this JSON structure:
{{
  "meeting_title": "Meeting title or Not specified",
  "participants": ["Participant name"],
  "executive_summary": "Concise meeting overview",
  "discussion_points": [
    {{
      "topic": "Discussion topic",
      "details": "Explanation supported by transcript"
    }}
  ],
  "decisions": [
    "Explicitly confirmed decision"
  ],
  "action_items": [
    {{
      "task": "Explicitly assigned task or requested follow-up",
      "type": "Assigned task",
      "owner": "Responsible person or Not specified",
      "deadline": "Deadline or Not specified",
      "status": "Pending"
    }}
  ],
  "risks": [
    "Explicitly mentioned risk or blocker"
  ],
  "next_meeting": "Next meeting date or plan, or Not specified"
}}

MEETING TRANSCRIPT:
{transcript}
"""

    # Retry transient Gemini capacity errors (for example HTTP 503).
    # Do not retry quota/authentication errors, which require user action.
    response = None
    for attempt in range(3):
        try:
            response = client.models.generate_content(
                model=MODEL_NAME,
                contents=prompt,
                config={
                    "response_mime_type": "application/json",
                    "temperature": 0.1,
                    "max_output_tokens": 5000,
                },
            )
            break
        except Exception as error:
            error_message = str(error).upper()
            is_temporary_unavailable = (
                "503" in error_message
                or "UNAVAILABLE" in error_message
                or "INTERNAL SERVER ERROR" in error_message
            )
            if not is_temporary_unavailable or attempt == 2:
                raise
            time.sleep(2 * (attempt + 1))

    if not response.text or not response.text.strip():
        raise ValueError("Gemini returned an empty response.")

    raw_text = response.text.strip()
    raw_text = re.sub(r"^```(?:json)?\s*", "", raw_text, flags=re.IGNORECASE)
    raw_text = re.sub(r"\s*```$", "", raw_text)

    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError as error:
        raise ValueError(
            "Gemini returned a response that could not be read as JSON. "
            "Please try generating the summary again."
        ) from error

    return normalize_report(data)


# =====================================================
# 4. AUDIO TRANSCRIPTION
# =====================================================

def transcribe_audio(uploaded_audio):
    """Transcribe a short/medium audio file using Gemini inline audio input."""
    allowed_extensions = {".mp3", ".wav", ".aiff", ".aac", ".ogg", ".flac"}
    file_name = uploaded_audio.name or "meeting_audio"
    extension = Path(file_name).suffix.lower()

    if extension not in allowed_extensions:
        raise ValueError(
            "Unsupported audio format. Upload MP3, WAV, AIFF, AAC, OGG or FLAC."
        )

    audio_bytes = uploaded_audio.getvalue()
    if not audio_bytes:
        raise ValueError("The uploaded audio file is empty.")

    max_size_bytes = 20 * 1024 * 1024
    if len(audio_bytes) > max_size_bytes:
        raise ValueError(
            "This version supports audio files up to 20 MB. "
            "Please compress the recording or use a shorter clip."
        )

    mime_type = uploaded_audio.type or mimetypes.guess_type(file_name)[0]
    if not mime_type:
        mime_type = {
            ".mp3": "audio/mpeg",
            ".wav": "audio/wav",
            ".aiff": "audio/aiff",
            ".aac": "audio/aac",
            ".ogg": "audio/ogg",
            ".flac": "audio/flac",
        }[extension]

    transcription_prompt = """
Transcribe the attached meeting recording accurately and completely. Automatically identify the language or languages being spoken.

Multilingual transcription rules:
- Support the language actually spoken, including Hindi, Marathi and other Indian regional languages, as well as English and multilingual/code-switched meetings.
- Transcribe speech in its original language and natural writing system (script). Do not translate it into English or another language.
- If speakers switch languages during the meeting, preserve each spoken language in the transcript rather than forcing the entire transcript into one language.
- Preserve names, technical terms and acronyms as spoken wherever possible.

General instructions:
- Transcribe all audible speech; do not summarize, paraphrase, or omit words.
- Identify distinct voices consistently using [Speaker 1], [Speaker 2], [Speaker 3], etc.
- Put the correct speaker label at the beginning of every speaker turn, including when the same speaker speaks again later.
- Start a new paragraph for each speaker turn.
- Do not guess real names from context or voice recognition. Use neutral speaker labels only.
- Mark genuinely unintelligible portions as [inaudible].
- If the recording starts or ends mid-sentence, transcribe only the audible portion; do not complete missing words.
- Return only the transcript, with no introduction or commentary.
"""

    audio_part = types.Part.from_bytes(data=audio_bytes, mime_type=mime_type)
    retry_markers = (
        "503", "UNAVAILABLE", "500", "INTERNAL", "502",
        "BAD GATEWAY", "504", "DEADLINE_EXCEEDED",
        "429", "RESOURCE_EXHAUSTED",
    )

    last_error = None
    for attempt in range(3):
        try:
            response = client.models.generate_content(
                model=AUDIO_MODEL_NAME,
                contents=[transcription_prompt, audio_part],
                config={
                    "temperature": 0.1,
                    "max_output_tokens": 12000,
                },
            )

            transcript = getattr(response, "text", None)
            if not transcript or not transcript.strip():
                raise ValueError(
                    "Gemini returned an empty transcript. Check the audio quality "
                    "or try another recording."
                )
            # Keep neutral speaker labels for user-confirmed mapping.
            return transcript.strip()

        except Exception as error:
            last_error = error
            error_text = str(error).upper()
            is_temporary = any(marker in error_text for marker in retry_markers)

            if not is_temporary or attempt == 2:
                raise RuntimeError(
                    f"Audio transcription failed using '{AUDIO_MODEL_NAME}'. "
                    f"Gemini returned: {error}"
                ) from error

            wait_seconds = 2 ** (attempt + 1)
            st.warning(
                f"Temporary Gemini API issue. Retrying in {wait_seconds} seconds "
                f"(attempt {attempt + 1} of 3)..."
            )
            time.sleep(wait_seconds)

    raise RuntimeError(f"Audio transcription failed: {last_error}")



def transcribe_video(uploaded_video):
    """Upload a meeting video to Gemini, wait for processing, and transcribe its audio."""
    allowed_mime_types = {
        ".mp4": "video/mp4",
        ".mov": "video/quicktime",
        ".avi": "video/x-msvideo",
        ".webm": "video/webm",
        ".mpeg": "video/mpeg",
        ".mpg": "video/mpeg",
        ".wmv": "video/x-ms-wmv",
        ".3gp": "video/3gpp",
    }

    file_name = uploaded_video.name or "meeting_video"
    extension = Path(file_name).suffix.lower()

    if extension not in allowed_mime_types:
        raise ValueError(
            "Unsupported video format. Upload MP4, MOV, AVI, WEBM, MPEG, MPG, WMV or 3GP."
        )

    video_bytes = uploaded_video.getvalue()
    if not video_bytes:
        raise ValueError("The uploaded video file is empty.")

    # Keep the upload size moderate for reliable processing on Streamlit Community Cloud.
    max_size_bytes = 100 * 1024 * 1024
    if len(video_bytes) > max_size_bytes:
        raise ValueError(
            "This version supports video files up to 100 MB. "
            "Please compress the video or use a shorter clip."
        )

    mime_type = uploaded_video.type or allowed_mime_types[extension]
    gemini_file = None
    temp_path = None

    transcription_prompt = """
Transcribe the audible speech in this meeting video accurately and completely. Automatically identify the language or languages being spoken.

Multilingual transcription rules:
- Support the language actually spoken, including Hindi, Marathi and other Indian regional languages, as well as English and multilingual/code-switched meetings.
- Transcribe speech in its original language and natural writing system (script). Do not translate it into English or another language.
- If speakers switch languages during the meeting, preserve each spoken language in the transcript rather than forcing the entire transcript into one language.
- Preserve names, technical terms and acronyms as spoken wherever possible.

General instructions:
- Transcribe all audible speech; do not summarize, paraphrase, or omit words.
- Identify distinct voices consistently using [Speaker 1], [Speaker 2], [Speaker 3], etc.
- Put the correct speaker label at the beginning of every speaker turn, including when the same speaker speaks again later.
- Start a new paragraph for each speaker turn.
- Do not guess real names from context, appearance, or voice recognition. Use neutral speaker labels only.
- Do not describe the video or infer information from visual appearance.
- Mark genuinely unintelligible portions as [inaudible].
- If the recording starts or ends mid-sentence, transcribe only the audible portion; do not complete missing words.
- Return only the transcript, with no introduction or commentary.
"""

    try:
        # The Gemini Files API is used for video because video files are processed
        # asynchronously and should not be sent as inline byte parts.
        with tempfile.NamedTemporaryFile(
            suffix=extension, delete=False
        ) as temp_file:
            temp_file.write(video_bytes)
            temp_path = temp_file.name

        gemini_file = client.files.upload(file=temp_path)

        # Wait until Gemini has finished processing the uploaded video.
        start_time = time.time()
        while True:
            state = getattr(gemini_file, "state", None)
            state_name = getattr(state, "name", str(state)).upper()

            if state_name == "ACTIVE":
                break
            if state_name in {"FAILED", "ERROR"}:
                raise RuntimeError(
                    f"Gemini could not process the uploaded video (state: {state_name})."
                )
            if time.time() - start_time > 300:
                raise TimeoutError(
                    "Gemini is taking too long to process this video. "
                    "Please try a shorter or smaller video."
                )

            time.sleep(5)
            gemini_file = client.files.get(name=gemini_file.name)

        response = client.models.generate_content(
            model=VIDEO_MODEL_NAME,
            contents=[gemini_file, transcription_prompt],
            config={
                "temperature": 0.1,
                "max_output_tokens": 12000,
            },
        )

        transcript = getattr(response, "text", None)
        if not transcript or not transcript.strip():
            raise ValueError(
                "Gemini returned an empty transcript. Check that the video contains "
                "clear audible speech and try another recording."
            )

        return transcript.strip()

    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)

        # Remove the temporary cloud copy after transcription to avoid retaining
        # meeting recordings in the Gemini Files API longer than necessary.
        if gemini_file is not None:
            try:
                client.files.delete(name=gemini_file.name)
            except Exception:
                pass



# =====================================================
# 5. STREAMLIT REPORT DISPLAY AND TASK TRACKING
# =====================================================

def display_report(report):
    st.divider()
    st.header("📊 Meeting Summary")

    st.subheader("Meeting Details")
    metadata_col1, metadata_col2 = st.columns(2)
    with metadata_col1:
        st.write(f"**Title:** {report.get('meeting_title', 'Not specified')}")
        st.write(f"**Date:** {report.get('meeting_date', 'Not specified')}")
    with metadata_col2:
        participants = report.get("participants", [])
        participant_text = ", ".join(participants) if participants else "Not specified"
        st.write(f"**Participants:** {participant_text}")
        st.write(f"**Next meeting:** {report.get('next_meeting', 'Not specified')}")

    st.divider()
    st.subheader("1. Executive Summary")
    st.write(report["executive_summary"])

    st.divider()
    st.subheader("2. Key Discussion Points")
    for point in report["discussion_points"]:
        st.markdown(f"**{point['topic']}**: {point['details']}")

    st.divider()
    st.subheader("3. Decisions Made")
    for decision in report["decisions"]:
        st.markdown(f"- {decision}")

    st.divider()
    st.subheader("4. Action Items")
    if report["action_items"]:
        st.caption(
            "You can edit the task details and update each task's status. "
            "Your edits will be included in the downloaded reports."
        )

        edited_items = st.data_editor(
            report["action_items"],
            hide_index=True,
            use_container_width=True,
            num_rows="dynamic",
            key="action_items_editor",
            column_config={
                "task": st.column_config.TextColumn("Task", width="large"),
                "type": st.column_config.SelectboxColumn(
                    "Type",
                    options=[
                        "Assigned task",
                        "Progress update request",
                        "Other explicit follow-up",
                    ],
                    width="medium",
                ),
                "owner": st.column_config.TextColumn("Responsible Person"),
                "deadline": st.column_config.TextColumn("Deadline"),
                "status": st.column_config.SelectboxColumn(
                    "Status",
                    options=["Pending", "In Progress", "Completed", "Blocked"],
                    width="small",
                ),
            },
        )

        # Save edited table values back into the shared report object.
        if hasattr(edited_items, "to_dict"):
            report["action_items"] = edited_items.fillna("").to_dict(orient="records")
        else:
            report["action_items"] = edited_items
    else:
        st.info("No action items were explicitly assigned in this meeting.")

    st.divider()
    st.subheader("5. Pending Issues and Risks")
    for risk in report["risks"]:
        st.markdown(f"- {risk}")

    st.divider()
    st.subheader("6. Next Meeting")
    st.write(report["next_meeting"])


# =====================================================
# 6. EXCEL EXPORT
# =====================================================

def generate_excel(report):
    """Create a formatted workbook with three consistent report sheets."""
    workbook = Workbook()
    workbook.properties.title = "AI Meeting Summary"
    workbook.properties.subject = "Meeting summary, decisions and action items"
    workbook.properties.creator = "AI Meeting Summarizer"

    navy = "1F4E79"
    pale_blue = "F2F6FA"
    white = "FFFFFF"
    dark_text = "243447"
    border_color = "D6DEE8"
    green_fill = "E2F0D9"
    yellow_fill = "FFF2CC"
    red_fill = "FCE4D6"
    blue_fill = "DDEBF7"

    thin_gray = Side(style="thin", color=border_color)
    cell_border = Border(
        left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray
    )
    header_fill = PatternFill("solid", fgColor=navy)
    alternate_fill = PatternFill("solid", fgColor=pale_blue)

    def style_sheet(sheet, widths, table_name):
        sheet.freeze_panes = "A2"
        sheet.sheet_view.showGridLines = False
        sheet.sheet_view.zoomScale = 90
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.print_title_rows = "1:1"

        sheet.row_dimensions[1].height = 32

        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(name="Aptos", color=white, bold=True, size=11)
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.border = cell_border

        for row_number in range(2, sheet.max_row + 1):
            values = [
                str(sheet.cell(row=row_number, column=col).value or "")
                for col in range(1, sheet.max_column + 1)
            ]

            for cell in sheet[row_number]:
                cell.font = Font(name="Aptos", color=dark_text, size=10)
                cell.alignment = Alignment(
                    vertical="top", horizontal="left", wrap_text=True
                )
                cell.border = cell_border
                if row_number % 2 == 0:
                    cell.fill = alternate_fill

            estimated_lines = 1
            for col_number, value in enumerate(values, start=1):
                letter = get_column_letter(col_number)
                usable_width = max(widths.get(letter, 20) - 3, 8)
                wrapped = sum(
                    max(1, (len(part) + usable_width - 1) // usable_width)
                    for part in value.split("\n")
                )
                estimated_lines = max(estimated_lines, wrapped)

            sheet.row_dimensions[row_number].height = min(
                max(estimated_lines * 16 + 10, 28), 110
            )

        for letter, width in widths.items():
            sheet.column_dimensions[letter].width = width

        # Add a real Excel table so filter dropdowns and table styling work.
        if sheet.max_row >= 2 and sheet.max_column >= 1:
            ref = f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"
            table = Table(displayName=table_name, ref=ref)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            sheet.add_table(table)
        else:
            sheet.auto_filter.ref = sheet.dimensions

    # Sheet 1: Action Items
    action_ws = workbook.active
    action_ws.title = "Action Items"
    action_ws.sheet_properties.tabColor = "4472C4"
    action_ws.append([
        "Task",
        "Type",
        "Responsible Person",
        "Deadline",
        "Status",
    ])

    for item in report["action_items"]:
        action_ws.append([
            item.get("task", "Not specified"),
            item.get("type", "Assigned task"),
            item.get("owner", "Not specified"),
            item.get("deadline", "Not specified"),
            item.get("status", "Pending"),
        ])

    style_sheet(
        action_ws,
        {"A": 58, "B": 30, "C": 24, "D": 22, "E": 18},
        "ActionItemsTable",
    )

    # Status highlighting uses conditional formatting so it updates in Excel.
    if action_ws.max_row >= 2:
        action_ws.conditional_formatting.add(
            f"E2:E{action_ws.max_row}",
            FormulaRule(
                formula=['E2="Completed"'],
                fill=PatternFill("solid", fgColor=green_fill),
                font=Font(color="006100", bold=True),
            ),
        )
        action_ws.conditional_formatting.add(
            f"E2:E{action_ws.max_row}",
            FormulaRule(
                formula=['E2="Pending"'],
                fill=PatternFill("solid", fgColor=yellow_fill),
                font=Font(color="7F6000", bold=True),
            ),
        )
        action_ws.conditional_formatting.add(
            f"E2:E{action_ws.max_row}",
            FormulaRule(
                formula=['OR(E2="Blocked",E2="Overdue")'],
                fill=PatternFill("solid", fgColor=red_fill),
                font=Font(color="9C0006", bold=True),
            ),
        )
        action_ws.conditional_formatting.add(
            f"E2:E{action_ws.max_row}",
            FormulaRule(
                formula=['E2="In Progress"'],
                fill=PatternFill("solid", fgColor=blue_fill),
                font=Font(color="1F4E79", bold=True),
            ),
        )

    # Sheet 2: Meeting Summary and metadata
    summary_ws = workbook.create_sheet("Meeting Summary")
    summary_ws.sheet_properties.tabColor = "70AD47"
    summary_ws.append(["Section", "Details"])
    participants = report.get("participants", [])
    summary_ws.append(["Meeting Title", report.get("meeting_title", "Not specified")])
    summary_ws.append(["Meeting Date", report.get("meeting_date", "Not specified")])
    summary_ws.append([
        "Participants",
        ", ".join(participants) if participants else "Not specified",
    ])
    summary_ws.append(["Executive Summary", report["executive_summary"]])
    summary_ws.append(["Next Meeting", report["next_meeting"]])
    style_sheet(summary_ws, {"A": 26, "B": 100}, "MeetingSummaryTable")

    # Sheet 3: Discussion, Decisions and Risks
    discussion_ws = workbook.create_sheet("Discussion & Decisions")
    discussion_ws.sheet_properties.tabColor = "ED7D31"
    discussion_ws.append(["Type", "Details"])

    for point in report["discussion_points"]:
        discussion_ws.append([
            "Discussion: " + point["topic"],
            point["details"],
        ])

    for decision in report["decisions"]:
        discussion_ws.append(["Decision", decision])

    for risk in report["risks"]:
        discussion_ws.append(["Risk", risk])

    style_sheet(
        discussion_ws,
        {"A": 32, "B": 100},
        "DiscussionDecisionsTable",
    )

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


# =====================================================
# 7. PDF EXPORT
# =====================================================

def generate_pdf(report):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=16 * mm,
        leftMargin=16 * mm,
        topMargin=16 * mm,
        bottomMargin=18 * mm,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "CustomTitle",
        parent=styles["Title"],
        fontSize=19,
        leading=24,
        textColor=colors.HexColor("#1F4E79"),
        alignment=TA_CENTER,
        spaceAfter=10,
    )
    heading_style = ParagraphStyle(
        "CustomHeading",
        parent=styles["Heading2"],
        fontSize=12,
        leading=16,
        textColor=colors.HexColor("#1F4E79"),
        spaceBefore=12,
        spaceAfter=7,
    )
    normal_style = ParagraphStyle(
        "CustomNormal",
        parent=styles["BodyText"],
        fontSize=8.5,
        leading=12,
        spaceAfter=5,
    )
    small_style = ParagraphStyle(
        "SmallMeta",
        parent=normal_style,
        fontSize=8,
        textColor=colors.HexColor("#555555"),
        alignment=TA_CENTER,
    )

    story = []

    def safe_paragraph(value, style=normal_style):
        return Paragraph(escape(str(value or "")), style)

    def add_heading(text):
        story.append(Paragraph(escape(text), heading_style))

    story.append(Paragraph("Meeting Analysis & Business Report", title_style))
    story.append(safe_paragraph(
        "Generated: " + datetime.now().strftime("%d %B %Y, %I:%M %p"),
        small_style,
    ))
    story.append(Spacer(1, 5))

    # Meeting metadata
    add_heading("Meeting Details")
    participants = report.get("participants", [])
    metadata_rows = [
        [safe_paragraph("Meeting Title"), safe_paragraph(report.get("meeting_title", "Not specified"))],
        [safe_paragraph("Meeting Date"), safe_paragraph(report.get("meeting_date", "Not specified"))],
        [safe_paragraph("Participants"), safe_paragraph(", ".join(participants) if participants else "Not specified")],
    ]
    metadata_table = PDFTable(metadata_rows, colWidths=[35 * mm, 139 * mm])
    metadata_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D6DEE8")),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F2F6FA")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(metadata_table)

    add_heading("1. Executive Summary")
    story.append(safe_paragraph(report["executive_summary"]))

    add_heading("2. Key Discussion Points")
    for point in report["discussion_points"]:
        story.append(safe_paragraph(
            point["topic"] + ": " + point["details"]
        ))

    add_heading("3. Decisions Made")
    for decision in report["decisions"]:
        story.append(safe_paragraph("• " + decision))

    add_heading("4. Action Items")
    table_data = [[
        safe_paragraph("Task"),
        safe_paragraph("Type"),
        safe_paragraph("Owner"),
        safe_paragraph("Deadline"),
        safe_paragraph("Status"),
    ]]

    for item in report["action_items"]:
        table_data.append([
            safe_paragraph(item.get("task", "Not specified")),
            safe_paragraph(item.get("type", "Assigned task")),
            safe_paragraph(item.get("owner", "Not specified")),
            safe_paragraph(item.get("deadline", "Not specified")),
            safe_paragraph(item.get("status", "Pending")),
        ])

    action_table = PDFTable(
        table_data,
        colWidths=[51 * mm, 32 * mm, 29 * mm, 31 * mm, 31 * mm],
        repeatRows=1,
    )
    action_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B7C2CC")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white, colors.HexColor("#F2F6FA")
        ]),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(action_table)

    add_heading("5. Pending Issues and Risks")
    for risk in report["risks"]:
        story.append(safe_paragraph("• " + risk))

    add_heading("6. Next Meeting")
    story.append(safe_paragraph(report["next_meeting"]))

    def add_page_number(canvas, document):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.grey)
        canvas.drawString(16 * mm, 9 * mm, "AI Meeting Summarizer")
        canvas.drawRightString(
            A4[0] - 16 * mm, 9 * mm, f"Page {document.page}"
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=add_page_number, onLaterPages=add_page_number)
    buffer.seek(0)
    return buffer.getvalue()


# =====================================================
# 8. TXT EXPORT
# =====================================================

def generate_txt(report):
    participants = report.get("participants", [])
    lines = [
        "MEETING ANALYSIS & BUSINESS REPORT",
        "=" * 60,
        f"Meeting Title: {report.get('meeting_title', 'Not specified')}",
        f"Meeting Date: {report.get('meeting_date', 'Not specified')}",
        "Participants: " + (", ".join(participants) if participants else "Not specified"),
        "",
        "1. EXECUTIVE SUMMARY",
        report["executive_summary"],
        "",
        "2. KEY DISCUSSION POINTS",
    ]

    for point in report["discussion_points"]:
        lines.append(f"- {point['topic']}: {point['details']}")

    lines.extend(["", "3. DECISIONS MADE"])
    for decision in report["decisions"]:
        lines.append(f"- {decision}")

    lines.extend(["", "4. ACTION ITEMS"])
    if report["action_items"]:
        for item in report["action_items"]:
            lines.append(
                f"Task: {item.get('task', 'Not specified')} | "
                f"Type: {item.get('type', 'Assigned task')} | "
                f"Owner: {item.get('owner', 'Not specified')} | "
                f"Deadline: {item.get('deadline', 'Not specified')} | "
                f"Status: {item.get('status', 'Pending')}"
            )
    else:
        lines.append("No action items identified.")

    lines.extend(["", "5. PENDING ISSUES AND RISKS"])
    for risk in report["risks"]:
        lines.append(f"- {risk}")

    lines.extend([
        "",
        "6. NEXT MEETING",
        report["next_meeting"],
        "",
        "=" * 60,
        "Generated by AI Meeting Summarizer",
    ])
    return "\n".join(lines).encode("utf-8")


# =====================================================
# 9. APPLICATION HEADER AND MEETING METADATA
# =====================================================

st.title("📑 AI Meeting Summarizer")
st.subheader(
    "Transform lengthy meetings into structured summaries and actionable tasks."
)
st.write(
    "Generate professional meeting reports using Generative AI. "
    "Export your results into PDF, Excel and TXT formats."
)
st.divider()

st.header("🗂️ Meeting Details")
meta_col1, meta_col2 = st.columns(2)
with meta_col1:
    meeting_title_input = st.text_input(
        "Meeting title (optional)",
        placeholder="e.g. HR Operations Weekly Review",
        key="meeting_title_input",
    )
    meeting_date_input = st.text_input(
        "Meeting date (optional)",
        placeholder="e.g. 26 November 2026",
        key="meeting_date_input",
    )
with meta_col2:
    participants_input = st.text_input(
        "Participants (optional; separate names with commas)",
        placeholder="e.g. Rahul, Priya, Paul",
        key="participants_input",
    )
    st.caption(
        "Leave these fields blank if you want the AI to extract supported "
        "meeting details from the transcript. The meeting date is never guessed."
    )

st.divider()


# =====================================================
# 10. MEETING INPUT: AUDIO OR TEXT
# =====================================================

st.header("🎙️ Meeting Input")
st.write("Paste a transcript or upload a meeting audio/video recording. Spoken language is detected automatically; transcripts remain in the original language.")

with st.expander("Option 1 – Upload an audio recording", expanded=True):
    uploaded_audio = st.file_uploader(
        "Choose a meeting audio file",
        type=["mp3", "wav", "aiff", "aac", "ogg", "flac"],
        help="Supported formats: MP3, WAV, AIFF, AAC, OGG and FLAC. Maximum file size: 20 MB. Language is detected automatically.",
        key="meeting_audio_uploader",
    )

    if st.button("🎧 Transcribe Audio"):
        if uploaded_audio is None:
            st.warning("Please upload an audio file first.")
        else:
            try:
                with st.spinner(
                    f"Transcribing with {AUDIO_MODEL_NAME}..."
                ):
                    transcript_result = transcribe_audio(uploaded_audio)
                    st.session_state["meeting_transcript_input"] = transcript_result
                    st.session_state["transcript_source"] = uploaded_audio.name
                st.success(
                    "Audio transcription completed. Please review the transcript below."
                )
            except Exception as error:
                st.error("Unable to transcribe the audio recording.")
                st.exception(error)



with st.expander("Option 2 – Upload a video recording", expanded=False):
    uploaded_video = st.file_uploader(
        "Choose a meeting video file",
        type=["mp4", "mov", "avi", "webm", "mpeg", "mpg", "wmv", "3gp"],
        help="Supported formats: MP4, MOV, AVI, WEBM, MPEG, MPG, WMV and 3GP. Maximum file size: 100 MB.",
        key="meeting_video_uploader",
    )

    if st.button("🎬 Transcribe Video"):
        if uploaded_video is None:
            st.warning("Please upload a video file first.")
        else:
            try:
                with st.spinner(
                    f"Uploading and transcribing video with {VIDEO_MODEL_NAME}..."
                ):
                    transcript_result = transcribe_video(uploaded_video)
                    st.session_state["meeting_transcript_input"] = transcript_result
                    st.session_state["transcript_source"] = uploaded_video.name
                st.success(
                    "Video transcription completed. Please review the transcript below."
                )
            except Exception as error:
                st.error("Unable to transcribe the video recording.")
                st.exception(error)



if st.session_state.get("transcript_source"):
    st.caption("Transcript source: " + st.session_state["transcript_source"])

st.subheader("📝 Review or edit meeting transcript")

if "meeting_transcript_input" not in st.session_state:
    st.session_state["meeting_transcript_input"] = ""

meeting_text = st.text_area(
    "Paste a transcript here, or review/edit the transcript generated from audio or video:",
    height=280,
    key="meeting_transcript_input",
    placeholder=(
        "Example:\n"
        "Manager: We need to complete the onboarding improvements by December 5th.\n\n"
        "HR Team: Rahul will prepare the revised onboarding checklist by November 28th."
    ),
)


# Map neutral diarization labels to real names only when you can confirm them.
speaker_labels = find_speaker_labels(meeting_text)
speaker_mapping = {}

if speaker_labels:
    with st.expander(
        "👥 Identify speakers (recommended before generating the report)",
        expanded=True,
    ):
        st.caption(
            "Enter a person's name only when you know who that speaker is. "
            "Leave a field blank to keep its neutral speaker label."
        )
        mapping_columns = st.columns(2)

        for index, speaker_label in enumerate(speaker_labels):
            with mapping_columns[index % 2]:
                widget_key = (
                    "speaker_map_"
                    + speaker_label.lower().replace(" ", "_")
                )

                # Never pre-fill a participant identity. Names must be confirmed
                # by the user; otherwise retain the neutral speaker label.
                if widget_key not in st.session_state:
                    st.session_state[widget_key] = ""

                speaker_mapping[speaker_label] = st.text_input(
                    f"{speaker_label} is:",
                    key=widget_key,
                    placeholder="Enter confirmed name (optional)",
                    help="Enter the actual name only if you can confirm it; otherwise leave blank.",
                )

generate_button = st.button(
    "🚀 Generate Meeting Summary",
    type="primary",
)


# =====================================================
# 11. GENERATE AND STORE REPORT
# =====================================================

if generate_button:
    if not meeting_text.strip():
        st.warning("Please enter a meeting transcript first.")
    else:
        try:
            mapped_transcript = apply_speaker_mapping(
                meeting_text.strip(),
                speaker_mapping,
            )

            with st.spinner(f"Analyzing your meeting with {MODEL_NAME}..."):
                report = analyze_meeting(mapped_transcript)
                report = apply_user_metadata(
                    report,
                    meeting_title_input,
                    meeting_date_input,
                    participants_input,
                )

                st.session_state["meeting_report"] = report
                st.session_state["meeting_transcript"] = mapped_transcript
                # Reset the editable task grid when a new report is generated.
                if "action_items_editor" in st.session_state:
                    del st.session_state["action_items_editor"]

            st.success("Meeting summary generated successfully!")

        except Exception as error:
            error_message = str(error)
            st.error("Unable to generate the meeting summary.")

            upper_error = error_message.upper()
            if "503" in error_message or "UNAVAILABLE" in upper_error:
                st.warning(
                    "Gemini is temporarily at capacity. The application retried the request "
                    "automatically, but the service is still unavailable. Your transcript "
                    "and speaker mapping are preserved. Please wait a few minutes and try again."
                )
            elif "429" in error_message or "RESOURCE_EXHAUSTED" in upper_error:
                st.warning(
                    "Gemini API quota or rate limit reached. Check your Google AI Studio quota "
                    "and billing limits before trying again."
                )
            elif "API_KEY" in upper_error or "PERMISSION_DENIED" in upper_error:
                st.warning("Please verify your Gemini API key and its permissions in the .env file.")
            else:
                st.warning("Please review the technical details below to identify the issue.")
                with st.expander("Technical error details"):
                    st.code(error_message)


# =====================================================
# 12. DISPLAY AND DOWNLOAD REPORTS
# =====================================================

if "meeting_report" in st.session_state:
    report = st.session_state["meeting_report"]

    display_report(report)

    # The editable task table updates the report dictionary.
    st.session_state["meeting_report"] = report

    st.divider()
    st.header("📥 Download Meeting Reports")
    st.write(
        "PDF, Excel and TXT exports are generated from the same report data, "
        "including any task-status edits made above."
    )

    try:
        pdf_data = generate_pdf(report)
        excel_data = generate_excel(report)
        txt_data = generate_txt(report)

        download_col1, download_col2, download_col3 = st.columns(3)

        with download_col1:
            st.download_button(
                label="📄 Download PDF",
                data=pdf_data,
                file_name="meeting_summary.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with download_col2:
            st.download_button(
                label="📊 Download Excel",
                data=excel_data,
                file_name="meeting_summary.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
            )

        with download_col3:
            st.download_button(
                label="📝 Download TXT",
                data=txt_data,
                file_name="meeting_summary.txt",
                mime="text/plain",
                use_container_width=True,
            )

        st.success("All three reports are ready for download.")

    except Exception as error:
        st.error(f"Report generation error: {error}")


# =====================================================
# 13. FOOTER
# =====================================================

st.divider()
st.caption(
    "Generative AI IITB Capstone Project | AI Meeting Summarizer | "
)
