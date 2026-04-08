import os
import sys
from pathlib import Path
import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from PIL import Image, ImageOps
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

APP_TITLE = "AFC SME TOOL"
WORD_EXTENSIONS = {".doc", ".docx", ".docm"}
EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}
POWERPOINT_EXTENSIONS = {".ppt", ".pptx", ".pptm"}

def set_console_title():
    """Set console window title on Windows."""
    if os.name == "nt":
        os.system(f"title {APP_TITLE}")

def welcome_message():
    """Display welcome message"""
    print("=" * 60)
    print()
    print(r"   ____ ___  _   ___     _______ ____ _____ ___")
    print(r"  / ___/ _ \| \ | \ \   / / ____|  _ \_   _/ _ \\")
    print(r" | |  | | | |  \| |\ \ / /|  _| | |_) || || | | |")
    print(r" | |__| |_| | |\  | \ V / | |___|  _ < | || |_| |")
    print(r"  \____\___/|_| \_|  \_/  |_____|_| \_\|_| \___/")
    print()
    print(f"Welcome to {APP_TITLE}")
    print("=" * 60)
    print()

def choose_action():
    """Prompt user to choose a tool"""
    print("Choose an action:")
    print("1) Convert PDF(s) to JPG(s)")
    print("2) Merge PDF(s) into one PDF")
    print("3) Merge image file(s) into one PDF")
    print("4) Convert Word / Excel / PowerPoint file(s) to PDF")
    print("5) Add password to PDF file(s)")
    while True:
        choice = input("Enter 1, 2, 3, 4, or 5: ").strip()
        if choice in ("1", "2", "3", "4", "5"):
            return choice
        print("Invalid choice. Please enter 1, 2, 3, 4, or 5.")

def get_pdf_files(action_label):
    """Prompt user for PDF file(s) using file manager"""
    pdf_files = []

    while True:
        # Create hidden root window for file dialog
        root = tk.Tk()
        root.withdraw()

        # Open file dialog to select PDF files
        files = filedialog.askopenfilenames(
            title=f"{APP_TITLE} - Select PDF file(s) to {action_label}",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
            initialdir=os.path.expanduser("~")
        )
        root.destroy()

        if files:
            pdf_files.extend(files)
            print(f"[OK] Selected {len(files)} file(s):")
            for f in files:
                print(f"  - {os.path.basename(f)}")

            # Ask if user wants to add more files
            root = tk.Tk()
            root.withdraw()
            add_more = messagebox.askyesno(
                "Add more files?",
                f"You have selected {len(pdf_files)} file(s).\n\nDo you want to add more files?"
            )
            root.destroy()

            if not add_more:
                break
        else:
            # No files selected
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No files selected",
                "No PDF files were selected.\n\nDo you want to try again?"
            )
            root.destroy()

            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)

    return pdf_files

def get_image_files(action_label):
    """Prompt user for image file(s) using file manager"""
    image_files = []

    while True:
        root = tk.Tk()
        root.withdraw()

        files = filedialog.askopenfilenames(
            title=f"{APP_TITLE} - Select image file(s) to {action_label}",
            filetypes=[
                ("Image files", "*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.webp"),
                ("All files", "*.*")
            ],
            initialdir=os.path.expanduser("~")
        )
        root.destroy()

        if files:
            image_files.extend(files)
            print(f"[OK] Selected {len(files)} file(s):")
            for f in files:
                print(f"  - {os.path.basename(f)}")

            # Ask if user wants to add more files
            root = tk.Tk()
            root.withdraw()
            add_more = messagebox.askyesno(
                "Add more files?",
                f"You have selected {len(image_files)} file(s).\n\nDo you want to add more files?"
            )
            root.destroy()

            if not add_more:
                break
        else:
            # No files selected
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No files selected",
                "No image files were selected.\n\nDo you want to try again?"
            )
            root.destroy()

            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)

    return image_files

def get_office_files(action_label):
    """Prompt user for Word, Excel, or PowerPoint file(s) using file manager"""
    office_files = []

    while True:
        root = tk.Tk()
        root.withdraw()

        files = filedialog.askopenfilenames(
            title=f"{APP_TITLE} - Select Office file(s) to {action_label}",
            filetypes=[
                ("Office files", "*.doc;*.docx;*.docm;*.xls;*.xlsx;*.xlsm;*.xlsb;*.ppt;*.pptx;*.pptm"),
                ("Word files", "*.doc;*.docx;*.docm"),
                ("Excel files", "*.xls;*.xlsx;*.xlsm;*.xlsb"),
                ("PowerPoint files", "*.ppt;*.pptx;*.pptm"),
                ("All files", "*.*")
            ],
            initialdir=os.path.expanduser("~")
        )
        root.destroy()

        if files:
            office_files.extend(files)
            print(f"[OK] Selected {len(files)} file(s):")
            for f in files:
                print(f"  - {os.path.basename(f)}")

            root = tk.Tk()
            root.withdraw()
            add_more = messagebox.askyesno(
                "Add more files?",
                f"You have selected {len(office_files)} file(s).\n\nDo you want to add more files?"
            )
            root.destroy()

            if not add_more:
                break
        else:
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No files selected",
                "No Office files were selected.\n\nDo you want to try again?"
            )
            root.destroy()

            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)

    return office_files

def get_output_folder(purpose_label="output files"):
    """Prompt user for output folder using file manager"""
    while True:
        # Create hidden root window for folder dialog
        root = tk.Tk()
        root.withdraw()

        # Open folder selection dialog
        output_path = filedialog.askdirectory(
            title=f"{APP_TITLE} - Select output folder for {purpose_label}",
            initialdir=os.path.expanduser("~")
        )
        root.destroy()

        if output_path:
            try:
                # Verify folder is accessible
                os.makedirs(output_path, exist_ok=True)
                print(f"[OK] Output folder selected: {output_path}")
                return output_path
            except Exception as e:
                root = tk.Tk()
                root.withdraw()
                messagebox.showerror(
                    "Error",
                    f"Could not access folder:\n{e}"
                )
                root.destroy()
                continue
        else:
            # User cancelled folder selection
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No folder selected",
                "No output folder was selected.\n\nDo you want to try again?"
            )
            root.destroy()

            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)

def get_password_from_user():
    """Prompt user for a password and confirmation."""
    while True:
        root = tk.Tk()
        root.withdraw()
        password = simpledialog.askstring(
            f"{APP_TITLE} - PDF Password",
            "Enter the password to use for the protected PDF file(s):",
            show="*",
            parent=root
        )
        root.destroy()

        if password is None:
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No password entered",
                "No password was entered.\n\nDo you want to try again?"
            )
            root.destroy()
            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)
            continue

        if not password:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Invalid password", "Password cannot be empty.")
            root.destroy()
            continue

        root = tk.Tk()
        root.withdraw()
        confirm_password = simpledialog.askstring(
            f"{APP_TITLE} - Confirm Password",
            "Re-enter the password to confirm:",
            show="*",
            parent=root
        )
        root.destroy()

        if confirm_password is None:
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "Confirmation cancelled",
                "Password confirmation was cancelled.\n\nDo you want to try again?"
            )
            root.destroy()
            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)
            continue

        if password != confirm_password:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Password mismatch", "The passwords did not match. Please try again.")
            root.destroy()
            continue

        return password

def get_output_pdf_file(initialfile="merged.pdf", title="Save merged PDF as"):
    """Prompt user for output PDF file using file manager"""
    while True:
        # Create hidden root window for save dialog
        root = tk.Tk()
        root.withdraw()

        output_path = filedialog.asksaveasfilename(
            title=title,
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
            initialdir=os.path.expanduser("~"),
            initialfile=initialfile
        )
        root.destroy()

        if output_path:
            print(f"[OK] Output file selected: {output_path}")
            return output_path
        else:
            # User cancelled file selection
            root = tk.Tk()
            root.withdraw()
            retry = messagebox.askyesno(
                "No file selected",
                "No output file was selected.\n\nDo you want to try again?"
            )
            root.destroy()

            if not retry:
                print("Operation cancelled by user.")
                sys.exit(0)

def convert_pdf_to_jpg(pdf_files, output_folder):
    """Convert PDF files to JPG"""
    print()
    print("=" * 60)
    print("Converting PDF(s) to JPG(s)...")
    print("=" * 60)
    print()

    total_files = len(pdf_files)
    successful = 0
    failed = 0

    for idx, pdf_file in enumerate(pdf_files, 1):
        try:
            print(f"[{idx}/{total_files}] Converting: {os.path.basename(pdf_file)}")

            # Open PDF with pypdfium2
            pdf_document = pdfium.PdfDocument(pdf_file)

            # Get PDF filename without extension
            pdf_name = Path(pdf_file).stem

            # Save each page as JPG
            page_count = len(pdf_document)
            for page_num in range(page_count):
                page = pdf_document[page_num]

                # Render page at 200 DPI (scale 2.0 approximately equals 200 DPI)
                bitmap = page.render(scale=2.0, rotation=0)

                # Convert bitmap to PIL Image
                pil_image = bitmap.to_pil()

                output_file = os.path.join(
                    output_folder,
                    f"{pdf_name}_page_{page_num + 1}.jpg"
                )
                pil_image.save(output_file, "JPEG", quality=95)
                bitmap.close()

            print(f"  [OK] Successfully converted {page_count} page(s)")
            successful += 1
            pdf_document.close()

        except Exception as e:
            print(f"  [X] Error converting file: {e}")
            failed += 1

        print()

    # Summary
    print("=" * 60)
    print("Conversion Complete!")
    print("=" * 60)
    print(f"Total files processed: {total_files}")
    print(f"Successful: {successful}")
    print(f"Failed: {failed}")
    print(f"Output folder: {output_folder}")
    print()

def merge_pdfs(pdf_files, output_file):
    """Merge multiple PDF files into a single PDF"""
    print()
    print("=" * 60)
    print("Merging PDF(s)...")
    print("=" * 60)
    print()

    if len(pdf_files) < 2:
        print("[WARN] Only one PDF selected. The output will be a copy.")

    writer = PdfWriter()
    try:
        total_files = len(pdf_files)
        for idx, pdf_file in enumerate(pdf_files, 1):
            print(f"[{idx}/{total_files}] Adding: {os.path.basename(pdf_file)}")
            writer.append(pdf_file)

        with open(output_file, "wb") as f:
            writer.write(f)
        print()
        print("=" * 60)
        print("Merge Complete!")
        print("=" * 60)
        print(f"Total files merged: {total_files}")
        print(f"Output file: {output_file}")
        print()
    except Exception as e:
        print(f"  [X] Error merging files: {e}")
        sys.exit(1)
    finally:
        writer.close()

def _build_unique_output_path(output_folder, base_name, suffix):
    """Generate an output path without overwriting an existing file."""
    output_dir = Path(output_folder)
    candidate = output_dir / f"{base_name}{suffix}"
    counter = 1

    while candidate.exists():
        candidate = output_dir / f"{base_name}_{counter}{suffix}"
        counter += 1

    return str(candidate)

def _convert_word_batch(word_files, output_folder, client):
    """Convert Word documents to PDF."""
    word_app = None
    successful = 0
    failed = 0

    try:
        word_app = client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        for input_file in word_files:
            output_file = _build_unique_output_path(output_folder, Path(input_file).stem, ".pdf")
            document = None
            try:
                document = word_app.Documents.Open(str(Path(input_file).resolve()), False, True)
                document.ExportAsFixedFormat(output_file, 17)
                print(f"  [OK] Created: {os.path.basename(output_file)}")
                successful += 1
            except Exception as e:
                print(f"  [X] Error converting {os.path.basename(input_file)}: {e}")
                failed += 1
            finally:
                if document is not None:
                    document.Close(False)
    except Exception as e:
        failed = len(word_files)
        print(f"  [X] Microsoft Word is not available: {e}")
    finally:
        if word_app is not None:
            word_app.Quit()

    return successful, failed

def _convert_excel_batch(excel_files, output_folder, client):
    """Convert Excel workbooks to PDF."""
    excel_app = None
    successful = 0
    failed = 0

    try:
        excel_app = client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_app.DisplayAlerts = False

        for input_file in excel_files:
            output_file = _build_unique_output_path(output_folder, Path(input_file).stem, ".pdf")
            workbook = None
            try:
                workbook = excel_app.Workbooks.Open(str(Path(input_file).resolve()))
                workbook.ExportAsFixedFormat(0, output_file)
                print(f"  [OK] Created: {os.path.basename(output_file)}")
                successful += 1
            except Exception as e:
                print(f"  [X] Error converting {os.path.basename(input_file)}: {e}")
                failed += 1
            finally:
                if workbook is not None:
                    workbook.Close(False)
    except Exception as e:
        failed = len(excel_files)
        print(f"  [X] Microsoft Excel is not available: {e}")
    finally:
        if excel_app is not None:
            excel_app.Quit()

    return successful, failed

def _convert_powerpoint_batch(powerpoint_files, output_folder, client):
    """Convert PowerPoint presentations to PDF."""
    powerpoint_app = None
    successful = 0
    failed = 0

    try:
        powerpoint_app = client.DispatchEx("PowerPoint.Application")

        for input_file in powerpoint_files:
            output_file = _build_unique_output_path(output_folder, Path(input_file).stem, ".pdf")
            presentation = None
            try:
                presentation = powerpoint_app.Presentations.Open(
                    str(Path(input_file).resolve()),
                    True,
                    False,
                    False
                )
                presentation.SaveAs(output_file, 32)
                print(f"  [OK] Created: {os.path.basename(output_file)}")
                successful += 1
            except Exception as e:
                print(f"  [X] Error converting {os.path.basename(input_file)}: {e}")
                failed += 1
            finally:
                if presentation is not None:
                    presentation.Close()
    except Exception as e:
        failed = len(powerpoint_files)
        print(f"  [X] Microsoft PowerPoint is not available: {e}")
    finally:
        if powerpoint_app is not None:
            powerpoint_app.Quit()

    return successful, failed

def convert_office_files_to_pdf(office_files, output_folder):
    """Convert Word, Excel, and PowerPoint files to PDF."""
    print()
    print("=" * 60)
    print("Converting Office file(s) to PDF...")
    print("=" * 60)
    print()

    if os.name != "nt":
        print("[X] Office to PDF conversion is only supported on Windows.")
        sys.exit(1)

    try:
        import pythoncom
        from win32com import client
    except ImportError:
        print("[X] Missing dependency: pywin32. Please install it and try again.")
        sys.exit(1)

    word_files = []
    excel_files = []
    powerpoint_files = []
    unsupported_files = []

    for office_file in office_files:
        suffix = Path(office_file).suffix.lower()
        if suffix in WORD_EXTENSIONS:
            word_files.append(office_file)
        elif suffix in EXCEL_EXTENSIONS:
            excel_files.append(office_file)
        elif suffix in POWERPOINT_EXTENSIONS:
            powerpoint_files.append(office_file)
        else:
            unsupported_files.append(office_file)

    total_files = len(office_files)
    successful = 0
    failed = 0

    pythoncom.CoInitialize()
    try:
        if word_files:
            print(f"Word files: {len(word_files)}")
            ok_count, fail_count = _convert_word_batch(word_files, output_folder, client)
            successful += ok_count
            failed += fail_count
            print()

        if excel_files:
            print(f"Excel files: {len(excel_files)}")
            ok_count, fail_count = _convert_excel_batch(excel_files, output_folder, client)
            successful += ok_count
            failed += fail_count
            print()

        if powerpoint_files:
            print(f"PowerPoint files: {len(powerpoint_files)}")
            ok_count, fail_count = _convert_powerpoint_batch(powerpoint_files, output_folder, client)
            successful += ok_count
            failed += fail_count
            print()
    finally:
        pythoncom.CoUninitialize()

    for office_file in unsupported_files:
        print(f"  [X] Unsupported file type: {os.path.basename(office_file)}")
        failed += 1

    print("=" * 60)
    print("Conversion Complete!")
    print("=" * 60)
    print(f"Total files processed: {total_files}")
    print(f"Successful: {successful}")
    print(f"Failed: {failed}")
    print(f"Output folder: {output_folder}")
    print()

def _load_image_for_pdf(image_path):
    """Load image and convert to RGB for PDF output."""
    with Image.open(image_path) as img:
        img = ImageOps.exif_transpose(img)

        # Preserve transparency by compositing onto white
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            rgba = img.convert("RGBA")
            background = Image.new("RGB", rgba.size, (255, 255, 255))
            background.paste(rgba, mask=rgba.split()[-1])
            return background

        if img.mode != "RGB":
            img = img.convert("RGB")

        return img.copy()

def merge_images_to_pdf(image_files, output_file):
    """Merge multiple image files into a single PDF"""
    print()
    print("=" * 60)
    print("Merging image file(s) into PDF...")
    print("=" * 60)
    print()

    if len(image_files) < 2:
        print("[WARN] Only one image selected. The output will be a single-page PDF.")

    images = []
    try:
        total_files = len(image_files)
        for idx, image_file in enumerate(image_files, 1):
            print(f"[{idx}/{total_files}] Adding: {os.path.basename(image_file)}")
            images.append(_load_image_for_pdf(image_file))

        if not images:
            raise ValueError("No images to merge.")

        first_image = images[0]
        rest_images = images[1:]

        first_image.save(output_file, "PDF", save_all=True, append_images=rest_images)
        print()
        print("=" * 60)
        print("Merge Complete!")
        print("=" * 60)
        print(f"Total images merged: {total_files}")
        print(f"Output file: {output_file}")
        print()
    except Exception as e:
        print(f"  [X] Error merging images: {e}")
        sys.exit(1)
    finally:
        for img in images:
            try:
                img.close()
            except Exception:
                pass

def protect_pdf_files(pdf_files, output_folder, password):
    """Add a password to one or more PDF files."""
    print()
    print("=" * 60)
    print("Adding password to PDF file(s)...")
    print("=" * 60)
    print()

    total_files = len(pdf_files)
    successful = 0
    failed = 0

    for idx, pdf_file in enumerate(pdf_files, 1):
        output_file = _build_unique_output_path(output_folder, f"{Path(pdf_file).stem}_protected", ".pdf")
        try:
            print(f"[{idx}/{total_files}] Protecting: {os.path.basename(pdf_file)}")
            reader = PdfReader(pdf_file)

            if reader.is_encrypted:
                raise ValueError("This PDF is already password-protected.")

            writer = PdfWriter()
            for page in reader.pages:
                writer.add_page(page)

            if reader.metadata:
                writer.add_metadata(
                    {key: str(value) for key, value in reader.metadata.items() if value is not None}
                )

            writer.encrypt(password)

            with open(output_file, "wb") as file_handle:
                writer.write(file_handle)

            print(f"  [OK] Created: {os.path.basename(output_file)}")
            successful += 1
        except Exception as e:
            print(f"  [X] Error protecting file: {e}")
            failed += 1

        print()

    print("=" * 60)
    print("Password Protection Complete!")
    print("=" * 60)
    print(f"Total files processed: {total_files}")
    print(f"Successful: {successful}")
    print(f"Failed: {failed}")
    print(f"Output folder: {output_folder}")
    print()

def main():
    """Main function"""
    try:
        set_console_title()
        welcome_message()
        choice = choose_action()
        if choice == "1":
            pdf_files = get_pdf_files("convert")
            output_folder = get_output_folder("converted JPG files")
            convert_pdf_to_jpg(pdf_files, output_folder)
        elif choice == "2":
            pdf_files = get_pdf_files("merge")
            output_file = get_output_pdf_file()
            merge_pdfs(pdf_files, output_file)
        elif choice == "3":
            image_files = get_image_files("merge")
            output_file = get_output_pdf_file(
                initialfile="merged_images.pdf",
                title="Save merged images PDF as"
            )
            merge_images_to_pdf(image_files, output_file)
        elif choice == "4":
            office_files = get_office_files("convert")
            output_folder = get_output_folder("converted PDF files")
            convert_office_files_to_pdf(office_files, output_folder)
        else:
            pdf_files = get_pdf_files("password-protect")
            output_folder = get_output_folder("password-protected PDF files")
            password = get_password_from_user()
            protect_pdf_files(pdf_files, output_folder, password)

        print(f"Thank you for using {APP_TITLE}!")

    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        sys.exit(0)
    except Exception as e:
        print(f"\nAn unexpected error occurred: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
