# Gamma Watermark Remover for PPTX

A Python Flask-based web application that removes “Made with GAMMA” branding and watermark elements from PPTX presentations automatically through text, shape, alt-text, and image hash detection.

---

## Features

- Upload PPTX files directly from browser
- Automatic Gamma watermark detection
- Removes:
  - Made with GAMMA text
  - Gamma branding shapes
  - Badge/logo images
- Fast PPTX processing
- Clean and lightweight interface
- Download cleaned presentation instantly

---

## Technologies Used

- Python
- Flask
- python-pptx
- Pillow (PIL)
- imagehash

---

## Project Structure

```bash
Gamma-Watermark-Remover-PPTX/
│
├── app.py
├── index.html
├── requirements.txt
│
├── uploads/
├── processed/
└── tmp_extract/
```

---

## Installation

### Clone Repository

```bash
git clone https://github.com/mdmuradhasanmedia/Gamma-Watermark-Remover-PPTX.git
cd Gamma-Watermark-Remover-PPTX
```

### Install Requirements

```bash
pip install -r requirements.txt
```

---

## Run Application

```bash
python app.py
```

Open browser:

```text
http://127.0.0.1:5000
```

---

## How It Works

1. Upload a PPTX presentation
2. Slides are scanned automatically
3. Gamma watermark elements are detected
4. Branding components are removed
5. Clean PPTX file becomes available for download

---

## Disclaimer

This project is provided for educational and personal use only.

Users are responsible for ensuring they have the legal right to modify uploaded presentations.

---

## License

Copyright (c) 2026 Murad Hasan

All rights reserved.

This project and its source code may not be copied, modified, redistributed,
reuploaded, resold, or used commercially without explicit permission from
the author.

Removing or changing author credits is strictly prohibited.

Unauthorized use of this project may result in copyright claims.

---

## Author

Murad Hasan

GitHub: https://github.com/mdmuradhasanmedia
