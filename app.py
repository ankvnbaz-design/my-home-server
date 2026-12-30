import os
import mimetypes

from flask import (
    Flask, render_template, abort,
    send_file, url_for, request, redirect,
    flash
)
from werkzeug.utils import secure_filename

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

app = Flask(__name__)
app.secret_key = "my-home-secret-key"
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024

# DATA STORAGE
DATA_DIR = "/mnt/c/MyHomeData"

STORAGE_DIRS = {
    "Documents": os.path.join(DATA_DIR, "Documents"),
    "GameData": os.path.join(DATA_DIR, "GameData"),
    "Projects": os.path.join(DATA_DIR, "Projects"),
    "Images": os.path.join(DATA_DIR, "Images"),
    "Backup": os.path.join(DATA_DIR, "Backup")
}
def get_storage_info():
    storage_info = {}

    for name, path in STORAGE_DIRS.items():
        file_count = 0

        for root, dirs, files in os.walk(path):
            file_count += len(files)

        storage_info[name] = file_count

    return storage_info

PROJECT_DIR = "projects/source"
def get_storage_items(category):
    folder_path = STORAGE_DIRS[category]
    items = []

    with os.scandir(folder_path) as entries:
        for entry in entries:

            # Bỏ qua symbolic link để tránh truy cập ngoài thư mục
            if entry.is_symlink():
                continue

            if entry.is_dir():
                items.append({
                    "name": entry.name,
                    "type": "Folder",
                    "size": "-"
                })

            elif entry.is_file():
                size = entry.stat().st_size

                items.append({
                    "name": entry.name,
                    "type": "File",
                    "size": f"{size / 1024:.2f} KB"
                })

    return sorted(items, key=lambda item: (item["type"] != "Folder", item["name"].lower()))
def format_size(size):
    """Chuyển dung lượng byte thành KB, MB, GB."""
    if size < 1024:
        return f"{size} B"

    size = size / 1024

    if size < 1024:
        return f"{size:.1f} KB"

    size = size / 1024

    if size < 1024:
        return f"{size:.1f} MB"

    size = size / 1024
    return f"{size:.2f} GB"


@app.route("/storage/<category>/", defaults={"subpath": ""})
@app.route("/storage/<category>/<path:subpath>")
def storage_view(category, subpath):
    # Chỉ cho phép các thư mục đã khai báo
    if category not in STORAGE_DIRS:
        abort(404)

    root = os.path.realpath(STORAGE_DIRS[category])
    current_path = os.path.realpath(os.path.join(root, subpath))

    # Không cho phép truy cập ra ngoài thư mục gốc
    if os.path.commonpath([root, current_path]) != root:
        abort(403)

    if not os.path.isdir(current_path):
        abort(404)

    entries = []

    with os.scandir(current_path) as items:
        for item in items:
            # Bỏ qua symbolic link để tránh đi ra ngoài thư mục cho phép
            if item.is_symlink():
                continue

            is_dir = item.is_dir(follow_symlinks=False)

            if is_dir:
                size_display = "Folder"
            else:
                size_display = format_size(item.stat(follow_symlinks=False).st_size)

            entries.append({
                "name": item.name,
                "is_dir": is_dir,
                "size": size_display,
                "path": os.path.join(subpath, item.name).replace(os.sep, "/")
            })

    # Thư mục lên trước, file xuống dưới
    entries.sort(key=lambda item: (not item["is_dir"], item["name"].lower()))

    parent_path = os.path.dirname(subpath.replace("/", os.sep)).replace(os.sep, "/")

    return render_template(
        "storage.html",
        category=category,
        subpath=subpath,
        entries=entries,
        parent_path=parent_path
    )
@app.route("/storage/<category>/download/<path:subpath>")
def download_file(category, subpath):

    # Kiểm tra thư mục được phép
    if category not in STORAGE_DIRS:
        abort(404)

    root = os.path.realpath(STORAGE_DIRS[category])
    file_path = os.path.realpath(os.path.join(root, subpath))

    # Không cho truy cập ra ngoài thư mục gốc
    if os.path.commonpath([root, file_path]) != root:
        abort(403)

    # Chỉ cho tải file, không tải thư mục
    if not os.path.isfile(file_path):
        abort(404)

    return send_file(
        file_path,
        as_attachment=True,
        download_name=os.path.basename(file_path)
    )


def read_excel(file_path):
    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True
    )

    content = []

    try:
        for sheet in workbook.worksheets:
            content.append(f"\n===== SHEET: {sheet.title} =====")

            for row in sheet.iter_rows(
                min_row=1,
                max_row=100,
                max_col=30,
                values_only=True
            ):
                values = [
                    "" if value is None else str(value)
                    for value in row
                ]

                content.append(" | ".join(values))

    finally:
        workbook.close()

    return "\n".join(content)


def read_powerpoint(file_path):
    presentation = Presentation(file_path)
    content = []

    for index, slide in enumerate(presentation.slides, start=1):
        content.append(f"\n===== SLIDE {index} =====")

        for shape in slide.shapes:
            if shape.has_text_frame:
                content.append(shape.text)

            if shape.has_table:
                for row in shape.table.rows:
                    values = [
                        cell.text for cell in row.cells
                    ]

                    content.append(" | ".join(values))

    return "\n".join(content)

@app.route(
    "/storage/<category>/upload/",
    defaults={"subpath": ""},
    methods=["POST"]
)
@app.route(
    "/storage/<category>/upload/<path:subpath>",
    methods=["POST"]
)
def upload_files(category, subpath):

    if category not in STORAGE_DIRS:
        abort(404)

    root = os.path.realpath(STORAGE_DIRS[category])
    folder_path = os.path.realpath(
        os.path.join(root, subpath)
    )

    if os.path.commonpath([root, folder_path]) != root:
        abort(403)

    if not os.path.isdir(folder_path):
        abort(404)

    uploaded_files = request.files.getlist("files")

    for file in uploaded_files:

        if not file or not file.filename:
            continue

        filename = secure_filename(file.filename)

        if not filename:
            continue

        file_path = os.path.join(folder_path, filename)

        # Không ghi đè file đã tồn tại
        name, extension = os.path.splitext(filename)
        counter = 1

        while os.path.exists(file_path):
            new_filename = f"{name}_{counter}{extension}"
            file_path = os.path.join(
                folder_path, new_filename
            )
            counter += 1

        file.save(file_path)

    return redirect(
        url_for(
            "storage_view",
            category=category,
            subpath=subpath
        )
    )

@app.route("/storage/<category>/preview/<path:subpath>")
def preview_file(category, subpath):

    if category not in STORAGE_DIRS:
        abort(404)

    root = os.path.realpath(STORAGE_DIRS[category])
    file_path = os.path.realpath(os.path.join(root, subpath))

    if os.path.commonpath([root, file_path]) != root:
        abort(403)

    if not os.path.isfile(file_path):
        abort(404)

    extension = os.path.splitext(file_path)[1].lower()
    filename = os.path.basename(file_path)
    file_size = os.path.getsize(file_path)

    # Giới hạn dung lượng
    if file_size > 20 * 1024 * 1024:
        abort(413)

    text_extensions = {
        ".txt", ".md", ".py", ".html",
        ".css", ".js", ".json", ".csv",
        ".xml", ".log", ".sql", ".ini",
        ".yaml", ".yml", ".toml", ".sh",
        ".bat", ".ps1", ".cpp", ".c",
        ".h", ".java", ".php"
    }

    image_extensions = {
        ".png", ".jpg", ".jpeg",
        ".gif", ".webp", ".bmp"
    }

    preview_type = "text"
    content = ""
    file_url = None

    # TEXT AND CODE
    if extension in text_extensions:

        if file_size > 1024 * 1024:
            abort(413)

        with open(file_path, "r", encoding="utf-8",
                  errors="replace") as file:
            content = file.read()

    # IMAGE
    elif extension in image_extensions:

        preview_type = "image"
        file_url = url_for(
            "preview_raw_file",
            category=category,
            subpath=subpath
        )

    # PDF
    elif extension == ".pdf":

        preview_type = "pdf"
        file_url = url_for(
            "preview_raw_file",
            category=category,
            subpath=subpath
        )

    # WORD
    elif extension == ".docx":

        from docx import Document

        document = Document(file_path)
        preview_type = "office"

        parts = []

        for paragraph in document.paragraphs:
            if paragraph.text.strip():
                parts.append(paragraph.text)

        for table in document.tables:
            for row in table.rows:
                parts.append(" | ".join(
                    cell.text for cell in row.cells
                ))

        content = "\n".join(parts)

    # EXCEL
    elif extension == ".xlsx":

        from openpyxl import load_workbook

        workbook = load_workbook(
            file_path,
            read_only=True,
            data_only=True
        )

        preview_type = "office"
        parts = []

        for sheet in workbook.worksheets:

            parts.append(f"\n===== {sheet.title} =====")

            for row in sheet.iter_rows(
                max_row=500,
                max_col=30,
                values_only=True
            ):
                values = [
                    str(value) if value is not None else ""
                    for value in row
                ]

                parts.append(" | ".join(values))

        workbook.close()
        content = "\n".join(parts)

    # POWERPOINT
    elif extension == ".pptx":

        from pptx import Presentation

        presentation = Presentation(file_path)
        preview_type = "office"
        parts = []

        for index, slide in enumerate(presentation.slides, 1):

            parts.append(f"\n===== Slide {index} =====")

            for shape in slide.shapes:

                if shape.has_text_frame:
                    parts.append(shape.text)

                if shape.has_table:
                    for row in shape.table.rows:
                        parts.append(" | ".join(
                            cell.text for cell in row.cells
                        ))

        content = "\n".join(parts)

    else:
        abort(415)

    return render_template(
        "preview.html",
        filename=filename,
        content=content,
        category=category,
        subpath=subpath,
        preview_type=preview_type,
        file_url=file_url
    )


# SERVE IMAGE AND PDF FOR PREVIEW
@app.route("/storage/<category>/raw/<path:subpath>")
def preview_raw_file(category, subpath):

    if category not in STORAGE_DIRS:
        abort(404)

    root = os.path.realpath(STORAGE_DIRS[category])
    file_path = os.path.realpath(os.path.join(root, subpath))

    if os.path.commonpath([root, file_path]) != root:
        abort(403)

    if not os.path.isfile(file_path):
        abort(404)

    extension = os.path.splitext(file_path)[1].lower()

    allowed_extensions = {
        ".png", ".jpg", ".jpeg",
        ".gif", ".webp", ".bmp", ".pdf"
    }

    if extension not in allowed_extensions:
        abort(415)

    if os.path.getsize(file_path) > 20 * 1024 * 1024:
        abort(413)

    return send_file(
        file_path,
        as_attachment=False,
        conditional=True
    )

def get_projects():
    projects = []

    for name in os.listdir(PROJECT_DIR):
        path = os.path.join(PROJECT_DIR, name)

        if os.path.isdir(path):
            projects.append(name)

    return projects

@app.route("/projects")
def projects():
    return str(get_projects())
@app.route("/")
def home():
    return render_template(
        "index.html",
        projects=get_projects(),
        storage=get_storage_info()
    )
@app.route("/projects/<project_name>")
def project_detail(project_name):

    if project_name not in get_projects():
        return "Project not found", 404

    source_path = os.path.join(PROJECT_DIR, project_name, "main.py")

    if not os.path.isfile(source_path):
        return "Source code not found", 404

    with open(source_path, "r", encoding="utf-8") as file:
        source_code = file.read()

    return render_template(
        "project.html",
        project_name=project_name,
        source_code=source_code
    )
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000, debug=True)

