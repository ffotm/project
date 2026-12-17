"""
Replaces send_attendance_image_to_gemini() in app.py so the scan calls the
Gemini API directly (no Supabase, no Activepieces), shrinks the photo before
sending it, asks Gemini for low "thinking" (faster), logs timings, and removes
the unused supabase import.

Usage (from the folder that contains app.py):
    python apply_direct_gemini.py
A backup is saved as app.py.before-direct-gemini.
"""
import re
import shutil
import sys

PATH = "app.py"

NEW_FUNC = '''def send_attendance_image_to_gemini(
    image_path,
    original_filename,
    request_id,
    module_name,
    group_name,
    session_date,
    session_type
):
    """
    Send an attendance sheet photo straight to the Gemini API and
    return the handwritten student names it reads.
    """
    import base64
    import time
    import json as json_lib

    api_key = os.environ.get('GEMINI_API_KEY', '').strip()
    model = os.environ.get('GEMINI_MODEL', 'gemini-3.8-flash').strip()

    if not api_key:
        raise RuntimeError('GEMINI_API_KEY manquante.')

    extension = os.path.splitext(original_filename)[1].lower()

    mime_type = {
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.png': 'image/png'
    }.get(extension)

    if not mime_type:
        raise ValueError('Format image non autorisé.')

    started = time.time()

    # Shrink and auto-rotate the photo: far less to upload, same readability.
    try:
        from PIL import Image, ImageOps
        from io import BytesIO as _BytesIO

        with Image.open(image_path) as img:
            img = ImageOps.exif_transpose(img)
            img.thumbnail((1800, 1800))

            if img.mode != 'RGB':
                img = img.convert('RGB')

            buffer = _BytesIO()
            img.save(buffer, format='JPEG', quality=85)
            image_bytes = buffer.getvalue()
            mime_type = 'image/jpeg'

    except Exception:
        with open(image_path, 'rb') as image_file:
            image_bytes = image_file.read()

    image_b64 = base64.b64encode(image_bytes).decode('ascii')
    prepared = time.time()

    prompt = (
        "This is a photo of a handwritten attendance sheet "
        f"(module: {module_name}, group: {group_name}, "
        f"date: {session_date}, type: {session_type}). "
        "List every student name written on it, one entry per student, "
        "exactly as written (first name and last name, keep accents). "
        "Ignore headers, titles, dates, signatures, numbers, table lines "
        "and teacher names. If a name is hard to read, still give your "
        "best reading and set uncertain to true. Never invent names. "
        "Return ONLY JSON in this form: "
        '{"students": [{"name": "Full Name", "uncertain": false}]}'
    )

    url = (
        'https://generativelanguage.googleapis.com/v1beta/models/'
        f'{model}:generateContent'
    )

    def call_gemini(generation_config):
        return requests.post(
            url,
            headers={
                'x-goog-api-key': api_key,
                'Content-Type': 'application/json'
            },
            json={
                'contents': [{
                    'parts': [
                        {'text': prompt},
                        {'inline_data': {
                            'mime_type': mime_type,
                            'data': image_b64
                        }}
                    ]
                }],
                'generationConfig': generation_config
            },
            timeout=120
        )

    # Low thinking = much faster. If the model rejects it, retry without.
    response = call_gemini({
        'responseMimeType': 'application/json',
        'thinkingConfig': {'thinkingLevel': 'low'}
    })

    if response.status_code == 400:
        response = call_gemini({'responseMimeType': 'application/json'})

    finished = time.time()

    app.logger.warning(
        'scan timing: prep %.1fs, gemini %.1fs, sent %d KB, model %s',
        prepared - started,
        finished - prepared,
        len(image_bytes) // 1024,
        model
    )

    response.raise_for_status()

    try:
        data = response.json()
        parts = data['candidates'][0]['content']['parts']
        text = ''.join(part.get('text', '') for part in parts).strip()
    except (ValueError, KeyError, IndexError, TypeError) as error:
        raise RuntimeError(
            'Réponse Gemini invalide ou vide.'
        ) from error

    # Remove ```json fences if the model added them.
    text = re.sub(r'^```(?:json)?\\s*|\\s*```$', '', text).strip()

    try:
        result = json_lib.loads(text)
    except ValueError as error:
        raise RuntimeError(
            'Gemini n’a pas retourné un JSON valide.'
        ) from error

    students = result.get('students') if isinstance(result, dict) else result

    if not isinstance(students, list):
        raise RuntimeError(
            'La réponse Gemini ne contient pas de liste students valide.'
        )

    recognized_students = []

    for student in students:

        if isinstance(student, str):
            student = {'name': student}

        if not isinstance(student, dict):
            continue

        name = str(student.get('name', '')).strip()

        if not name:
            continue

        uncertain = student.get('uncertain', False) in (
            True, 1, 'true', 'True', 'TRUE'
        )

        recognized_students.append({
            'text': name,
            'uncertain': uncertain
        })

    return recognized_students
'''

with open(PATH, "r", encoding="utf-8", newline="") as f:
    src = f.read()

nl = "\r\n" if "\r\n" in src else "\n"

start = src.find("def send_attendance_image_to_gemini(")
if start == -1:
    sys.exit("send_attendance_image_to_gemini not found in app.py")

m = re.compile(r"^    return recognized_students[ \t]*(?=\r?$)", re.M).search(src, start)
if not m:
    sys.exit("could not find the end of the old function")

shutil.copyfile(PATH, PATH + ".before-direct-gemini")

new = NEW_FUNC.rstrip("\n").replace("\n", nl)
out = src[:start] + new + src[m.end():]

# supabase is no longer used: drop the import (faster startup, one less package)
if "create_client(" not in out:
    out = re.sub(r"^from supabase import create_client[ \t]*\r?\n", "", out, flags=re.M)

with open(PATH, "w", encoding="utf-8", newline="") as f:
    f.write(out)

print("OK: app.py patched. Backup: app.py.before-direct-gemini")