#!/usr/bin/env python3
from __future__ import annotations

import os
import uuid
import io
from dataclasses import dataclass
from pathlib import Path

from flask import Flask, jsonify, request, send_file, make_response
from PIL import Image
import imagehash
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "processed"
ALLOWED_PPTX_EXTENSIONS = {"pptx"}
MAX_UPLOAD_SIZE = 120 * 1024 * 1024
GAMMA_BADGE_HASH = imagehash.hex_to_hash("c4c13b186e63bb3c")
GAMMA_BADGE_MAX_DISTANCE = 8

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_SIZE
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)


@dataclass
class RemovalResult:
    removed_count: int
    output_path: Path
    output_name: str


def allowed_extension(filename: str, allowed: set[str]) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in allowed


def shape_text(shape) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""

    text_parts: list[str] = []
    text_frame = shape.text_frame
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            if run.text:
                text_parts.append(run.text)

    return " ".join(text_parts).strip()


def shape_image_hash(shape):
    if getattr(shape, "shape_type", None) != MSO_SHAPE_TYPE.PICTURE:
        return None

    try:
        with Image.open(io.BytesIO(shape.image.blob)) as image:
            return imagehash.phash(image.convert("RGB"))
    except Exception:
        return None


def normalized_text(value: str) -> str:
    return " ".join(value.lower().split())


def is_gamma_branding_text(value: str) -> bool:
    text = normalized_text(value)
    if not text:
        return False
    
    # "Made with GAMMA", "made with gamma", "Gamma", "made with gamma text"
    gamma_patterns = [
        "made with gamma",
        "gamma",
        "made with"
    ]
    
    for pattern in gamma_patterns:
        if pattern in text:
            return True
    return False


def is_gamma_text_shape(shape) -> bool:
    # Check shape text
    text = shape_text(shape)
    if is_gamma_branding_text(text):
        return True
    
    # Check shape name
    shape_name = getattr(shape, "name", "") or ""
    if is_gamma_branding_text(shape_name):
        return True
    
    # Check alt text / alternative text
    alt_text = getattr(shape, "alternative_text", "") or getattr(shape, "alt_text", "") or ""
    if is_gamma_branding_text(alt_text):
        return True
    
    return False


def is_gamma_picture_shape(shape) -> bool:
    # Picture shape - check name, alt text, and also any associated text
    shape_name = normalized_text(getattr(shape, "name", "") or "")
    alt_text = normalized_text(getattr(shape, "alternative_text", "") or getattr(shape, "alt_text", "") or "")
    
    if is_gamma_branding_text(shape_name) or is_gamma_branding_text(alt_text):
        return True
    
    # Also check if picture has any text frame (unlikely but possible)
    picture_text = normalized_text(shape_text(shape))
    if is_gamma_branding_text(picture_text):
        return True
    
    return False


def is_gamma_badge_image(shape) -> bool:
    # Keep existing hash check but also fallback to text if needed
    if is_gamma_text_shape(shape):
        return True
    
    image_hash = shape_image_hash(shape)
    if image_hash is None:
        return False
    
    return image_hash - GAMMA_BADGE_HASH <= GAMMA_BADGE_MAX_DISTANCE


def remove_gamma_shapes(shapes) -> int:
    removed_count = 0
    
    for shape in list(shapes):
        # First check if this shape has "Made with GAMMA" text
        if is_gamma_text_shape(shape):
            shape._element.getparent().remove(shape._element)
            removed_count += 1
            continue
        
        # Check if this is a picture with Gamma branding
        if is_gamma_picture_shape(shape):
            shape._element.getparent().remove(shape._element)
            removed_count += 1
            continue
        
        # Check for Gamma badge by image hash
        if is_gamma_badge_image(shape):
            shape._element.getparent().remove(shape._element)
            removed_count += 1
            continue
        
        # Handle group shapes recursively
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP and hasattr(shape, "shapes"):
            removed_count += remove_gamma_shapes(shape.shapes)
    
    return removed_count


def remove_gamma_text_from_pptx(pptx_path: Path) -> RemovalResult:
    presentation = Presentation(str(pptx_path))
    removed_count = 0

    for master in presentation.slide_masters:
        removed_count += remove_gamma_shapes(master.shapes)

    for layout in presentation.slide_layouts:
        removed_count += remove_gamma_shapes(layout.shapes)

    for slide in presentation.slides:
        removed_count += remove_gamma_shapes(slide.shapes)

    job_id = uuid.uuid4().hex
    output_name = f"cleaned_{secure_filename(pptx_path.stem)}.pptx"
    output_path = OUTPUT_DIR / f"{job_id}.pptx"
    presentation.save(str(output_path))
    return RemovalResult(removed_count=removed_count, output_path=output_path, output_name=output_name)


@app.get("/")
def index() -> str:
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.get("/api/status")
def status():
    return jsonify({"status": "online"}), 200


@app.get("/favicon.ico")
def favicon():
    return make_response("", 204)


@app.post("/api/process")
def process():
    pptx_file = request.files.get("pptx")

    if pptx_file is None or pptx_file.filename == "":
        return jsonify({"success": False, "error": "Please upload a PPTX file."}), 400

    if not allowed_extension(pptx_file.filename, ALLOWED_PPTX_EXTENSIONS):
        return jsonify({"success": False, "error": "Only PPTX files are supported."}), 400

    job_id = uuid.uuid4().hex
    pptx_name = secure_filename(pptx_file.filename)
    pptx_path = UPLOAD_DIR / f"{job_id}_{pptx_name}"

    pptx_file.save(str(pptx_path))

    try:
        result = remove_gamma_text_from_pptx(pptx_path)
    except Exception as exc:
        return jsonify({"success": False, "error": f"Failed to process PPTX: {exc}"}), 500
    finally:
        if pptx_path.exists():
            pptx_path.unlink(missing_ok=True)

    return jsonify(
        {
            "success": True,
            "removed_count": result.removed_count,
            "download_url": f"/download/{result.output_path.stem}",
            "filename": result.output_name,
        }
    ), 200


@app.get("/download/<job_id>")
def download(job_id: str):
    output_path = OUTPUT_DIR / f"{job_id}.pptx"
    if not output_path.exists():
        return jsonify({"success": False, "error": "File not found."}), 404

    return send_file(
        output_path,
        as_attachment=True,
        download_name=output_path.name,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


if __name__ == "__main__":
    import os

    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=False
    )