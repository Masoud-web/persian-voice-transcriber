
import argparse
import subprocess
import sys
from pathlib import Path

from faster_whisper import WhisperModel
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def split_audio(audio_path, output_dir):
    """Split audio into sentence-sized clips using SplitVoice."""
    output_dir.mkdir(parents=True, exist_ok=True)

    command = [
        sys.executable,
        "-m",
        "splitvoice",
        str(audio_path),
        "-o",
        str(output_dir),
        "-k",
        "sentences",
    ]

    print("Splitting audio...")
    subprocess.run(command, check=True)


def transcribe_audio(audio_path, model_name="base"):
    """Transcribe a Persian audio file using Faster-Whisper."""
    print(f"Loading Whisper model: {model_name}")

    model = WhisperModel(
        model_name,
        device="cpu",
        compute_type="int8",
    )

    segments, info = model.transcribe(
        str(audio_path),
        language="fa",
        beam_size=5,
        condition_on_previous_text=False,
    )

    text_parts = []

    for segment in segments:
        text_parts.append(segment.text.strip())

    return "\n".join(part for part in text_parts if part)


def save_txt(text, output_path):
    output_path.write_text(text, encoding="utf-8")
    print(f"TXT saved: {output_path}")


def save_docx(text, output_path):
    document = Document()

    title = document.add_heading("متن پیاده‌سازی‌شده فایل صوتی", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    paragraph_properties = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    paragraph_properties.append(bidi)

    for line in text.splitlines():
        paragraph.add_run(line)
        paragraph.add_run().add_break()

    document.save(output_path)
    print(f"Word saved: {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Persian audio splitter and Whisper transcriber"
    )

    parser.add_argument("audio", help="Path to input audio file")
    parser.add_argument("--model", default="base",
                        choices=["tiny", "base", "small"],
                        help="Whisper model size")

    args = parser.parse_args()

    audio_path = Path(args.audio)

    if not audio_path.exists():
        print(f"Audio file not found: {audio_path}")
        return

    project_dir = Path(__file__).resolve().parent
    clips_dir = project_dir / "clips"
    output_dir = project_dir / "output"

    output_dir.mkdir(exist_ok=True)

    try:
        split_audio(audio_path, clips_dir)

        clip_files = sorted(
            path for path in clips_dir.iterdir()
            if path.is_file()
            and path.suffix.lower() in [".wav", ".mp3", ".m4a", ".ogg", ".flac"]
        )

        if not clip_files:
            raise RuntimeError(
                "No audio clips were created. Check SplitVoice and FFmpeg."
            )

        full_text = []

        for index, clip in enumerate(clip_files, start=1):
            print(f"Transcribing clip {index}/{len(clip_files)}: {clip.name}")
            clip_text = transcribe_audio(clip, args.model)

            if clip_text:
                full_text.append(clip_text)

        final_text = "\n\n".join(full_text)

        if not final_text.strip():
            raise RuntimeError("Whisper did not produce any text.")

        save_txt(final_text, output_dir / "transcription.txt")
        save_docx(final_text, output_dir / "transcription.docx")

        print("\nTranscription completed successfully.")

    except Exception as error:
        print(f"\nError: {error}")
        sys.exit(1)


if __name__ == "__main__":
    main()
