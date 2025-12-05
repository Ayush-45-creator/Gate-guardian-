import pytesseract
from PIL import Image
import os
import customtkinter as ctk
from tkinter import filedialog, messagebox, simpledialog, Toplevel
import tempfile
import shutil
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ----------------------------- Global Variables -----------------------------
# Add this line to specify the correct path
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

SAVE_FOLDER = r"Downloads"
BG_COLOR = "#CDC2AE"
BUTTON_COLOR = "#116A7B"
BUTTON_TEXT_COLOR = "white"
TEXT_COLOR = "#424242"
FONT = ("Times New Roman", 18)
TITLE_FONT = ("Times New Roman", 30, "bold")
CORNER_RADIUS = 10

# Global image variables for preview
current_image_original = None
preview_img = None

# ----------------------------- OCR Functions -----------------------------
def preprocess_image(image_path):
    img = Image.open(image_path)
    img = img.convert('L')
    img = img.point(lambda x: 0 if x < 128 else 255)
    return img

def extract_text_from_image(image_path):
    try:
        img = preprocess_image(image_path)
        text = pytesseract.image_to_string(img)
        return text.strip()
    except Exception as e:
        print(f"Error processing image: {str(e)}")
        return None

def open_full_image():
    """Opens a pop-up window to display the full (clear) image."""
    global current_image_original
    if current_image_original:
        full_window = Toplevel()
        full_window.title("Full Image Preview")
        max_size = (1920, 1080)
        display_img = current_image_original.copy()
        try:
            resample_filter = Image.Resampling.LANCZOS
        except AttributeError:
            resample_filter = Image.ANTIALIAS
        display_img.thumbnail(max_size, resample_filter)
        full_img = ctk.CTkImage(light_image=display_img, dark_image=display_img, size=display_img.size)
        img_label = ctk.CTkLabel(full_window, image=full_img, text="")
        img_label.image = full_img
        img_label.pack(padx=10, pady=10)
    else:
        messagebox.showinfo("No Image", "No image available for preview.")

def select_image():
    """Select an image file, update the preview (resizable) and extract text."""
    global preview_img, current_image_original, preview_hint_label
    image_path = filedialog.askopenfilename(
        title="Select an Image File",
        filetypes=[("Image Files", "*.png;*.jpg;*.jpeg;*.bmp;*.gif")]
    )
    if image_path:
        try:
            current_image_original = Image.open(image_path)
            display_img = current_image_original.copy()
            max_preview_size = (400, 350)
            try:
                resample_filter = Image.Resampling.LANCZOS
            except AttributeError:
                resample_filter = Image.ANTIALIAS
            display_img.thumbnail(max_preview_size, resample_filter)
            
            preview_width, preview_height = display_img.size
            
            preview_img = ctk.CTkImage(light_image=display_img, dark_image=display_img, size=display_img.size)
            preview_label.configure(image=preview_img, text="")
            preview_label.configure(width=preview_width, height=preview_height)
            preview_label.image = preview_img
            preview_label.bind("<Button-1>", lambda event: open_full_image())
            preview_hint_label.configure(text="Hint: Click on the image for a full preview")
            extracted_text = extract_text_from_image(image_path)
            if extracted_text:
                text_area.configure(state="normal")
                text_area.delete("1.0", "end")
                text_area.insert("end", extracted_text)
                text_area.configure(state="disabled")
            else:
                messagebox.showerror("Error", "No text found in the image")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to process image: {e}")

def clear_text():
    """Clears both the extracted text and the image preview."""
    global current_image_original, preview_img
    text_area.configure(state="normal")
    text_area.delete("1.0", "end")
    text_area.configure(state="disabled")
    
    preview_label.configure(image=None, text="No image selected", width=400, height=350)
    preview_label.unbind("<Button-1>")
    preview_hint_label.configure(text="")
    
    current_image_original = None
    preview_img = None

def sanitize_filename(filename):
    """Remove invalid characters from filename for Windows."""
    invalid_chars = '<>:"/\\|?*'
    for char in invalid_chars:
        filename = filename.replace(char, "")
    return filename

def save_text():
    """Save the extracted text as a plain text file."""
    text_content = text_area.get("1.0", "end").strip()
    if text_content:
        folder = os.path.normpath(SAVE_FOLDER)
        if not os.path.exists(folder):
            try:
                os.makedirs(folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Error", f"Failed to create directory: {e}")
                return

        file_name = simpledialog.askstring("File Name", "Enter file name (without extension):")
        if file_name:
            file_name = sanitize_filename(file_name)
            save_path = os.path.join(folder, file_name + ".txt")
            try:
                if os.path.exists(save_path):
                    try:
                        os.remove(save_path)
                    except PermissionError as pe:
                        messagebox.showerror(
                            "Error",
                            f"Access Denied when trying to remove the existing file:\n{pe}\n"
                            "Please close any program that might be using this file or try a different folder."
                        )
                        return
                    except Exception as e:
                        messagebox.showerror("Error", f"Error removing file: {e}")
                        return

                temp_fd, temp_path = tempfile.mkstemp(suffix=".txt", dir=folder)
                os.close(temp_fd)
                with open(temp_path, "w", encoding="utf-8") as f:
                    f.write(text_content)
                shutil.move(temp_path, save_path)
                messagebox.showinfo("Success", f"Text saved successfully in:\n{save_path}")
            except PermissionError as pe:
                messagebox.showerror("Error", f"Access Denied:\n{pe}\nPlease check your permissions.")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save text: {e}")
        else:
            messagebox.showwarning("Warning", "No file name provided!")
    else:
        messagebox.showwarning("Warning", "No text to save!")

def add_page_border(document):
    """
    Add a simple border around the entire page by updating the section properties.
    """
    section = document.sections[0]
    sectPr = section._sectPr
    pgBorders = OxmlElement('w:pgBorders')
    # Define borders for top, left, bottom, and right.
    for border in ['top', 'left', 'bottom', 'right']:
        borderElem = OxmlElement(f'w:{border}')
        borderElem.set(qn('w:val'), 'single')    # simple border style
        borderElem.set(qn('w:sz'), '1')            # border size (in eighths of a point)
        borderElem.set(qn('w:space'), '50')        # space (in points)
        borderElem.set(qn('w:color'), 'auto')      # auto color
        pgBorders.append(borderElem)
    sectPr.append(pgBorders)

def save_text_as_word():
    """Save the extracted text as a Word document (.docx) with a header and a page border."""
    text_content = text_area.get("1.0", "end").strip()
    if text_content:
        folder = os.path.normpath(SAVE_FOLDER)
        if not os.path.exists(folder):
            try:
                os.makedirs(folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Error", f"Failed to create directory: {e}")
                return

        file_name = simpledialog.askstring("File Name", "Enter file name (without extension):")
        if file_name:
            file_name = sanitize_filename(file_name)
            save_path = os.path.join(folder, file_name + ".docx")
            try:
                document = Document()
                
                # --- Add a header with "OCR WIZARD" in the top left corner (16pt) ---
                section = document.sections[0]
                header = section.header
                header_paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
                header_paragraph.clear()
                run = header_paragraph.add_run("OCR WIZARD")
                run.font.size = Pt(16)
                header_paragraph.alignment = 0  # left aligned
                
                # --- Add a border to the whole page ---
                add_page_border(document)
                
                # --- Add the extracted text to the document body ---
                document.add_paragraph(text_content)
                
                document.save(save_path)
                messagebox.showinfo("Success", f"Word document saved successfully in:\n{save_path}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save Word document: {e}")
        else:
            messagebox.showwarning("Warning", "No file name provided!")
    else:
        messagebox.showwarning("Warning", "No text to save!")

# ----------------------------- Main GUI Setup -----------------------------
def setup_main_gui(root):
    """Set up the main application GUI in the provided root window."""
    global text_area, preview_label, preview_hint_label, preview_img

    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")

    root.title("OCR Text Extractor")
    root.geometry("900x700")

    try:
        bg_image_path = os.path.join(os.path.dirname(__file__), "background.jpg")
        bg_image = ctk.CTkImage(light_image=Image.open(bg_image_path),
                                dark_image=Image.open(bg_image_path),
                                size=(900, 700))
        bg_label = ctk.CTkLabel(root, image=bg_image, text="")
        bg_label.place(x=0, y=0, relwidth=1, relheight=1)
    except FileNotFoundError:
        print("Background image not found. Using default background color.")
        root.configure(bg=BG_COLOR)

    header_frame = ctk.CTkFrame(root, fg_color=BG_COLOR, corner_radius=CORNER_RADIUS)
    header_frame.pack(fill="x", padx=10, pady=(15, 10))

    title_label = ctk.CTkLabel(header_frame, text="OCR Text Extractor", font=TITLE_FONT, text_color=TEXT_COLOR, fg_color=BG_COLOR)
    title_label.pack(pady=(10, 10))

    button_frame = ctk.CTkFrame(header_frame, fg_color=BG_COLOR)
    button_frame.pack(pady=(0, 10))

    select_button = ctk.CTkButton(
        button_frame,
        text="Select Image",
        command=select_image,
        width=150,
        height=40,
        corner_radius=CORNER_RADIUS,
        fg_color=BUTTON_COLOR,
        text_color=BUTTON_TEXT_COLOR
    )
    select_button.grid(row=0, column=0, padx=10, pady=10)

    clear_button = ctk.CTkButton(
        button_frame,
        text="Clear Text",
        command=clear_text,
        width=150,
        height=40,
        corner_radius=CORNER_RADIUS,
        fg_color=BUTTON_COLOR,
        text_color=BUTTON_TEXT_COLOR
    )
    clear_button.grid(row=0, column=1, padx=10, pady=10)

    save_button = ctk.CTkButton(
        button_frame,
        text="Save Text",
        command=save_text,
        width=150,
        height=40,
        corner_radius=CORNER_RADIUS,
        fg_color=BUTTON_COLOR,
        text_color=BUTTON_TEXT_COLOR
    )
    save_button.grid(row=0, column=2, padx=10, pady=10)

    save_word_button = ctk.CTkButton(
        button_frame,
        text="Save as Word",
        command=save_text_as_word,
        width=150,
        height=40,
        corner_radius=CORNER_RADIUS,
        fg_color=BUTTON_COLOR,
        text_color=BUTTON_TEXT_COLOR
    )
    save_word_button.grid(row=0, column=3, padx=10, pady=10)

    content_frame = ctk.CTkFrame(root, fg_color="transparent")
    content_frame.pack(padx=20, pady=20, fill="both", expand=True)

    left_frame = ctk.CTkFrame(content_frame)
    left_frame.grid(row=0, column=0, padx=(0, 10), sticky="nsew")

    preview_title = ctk.CTkLabel(left_frame, text="Image Preview", font=FONT, text_color=TEXT_COLOR)
    preview_title.pack(pady=(0, 10))

    preview_label = ctk.CTkLabel(
        left_frame,
        text="No image selected",
        fg_color="white",
        text_color=TEXT_COLOR,
        corner_radius=CORNER_RADIUS,
        anchor="center",
        width=400, height=350
    )
    preview_label.pack()

    preview_hint_label = ctk.CTkLabel(left_frame, text="", font=("Times New Roman", 18), text_color=TEXT_COLOR)
    preview_hint_label.pack(pady=(5, 0))

    right_frame = ctk.CTkFrame(content_frame)
    right_frame.grid(row=0, column=1, padx=(10, 0), sticky="nsew")

    text_title = ctk.CTkLabel(right_frame, text="Extracted Text", font=FONT, text_color=TEXT_COLOR)
    text_title.pack(pady=(0, 10))

    text_area = ctk.CTkTextbox(right_frame, width=400, height=350, corner_radius=CORNER_RADIUS, text_color=TEXT_COLOR)
    text_area.pack(fill="both", expand=True)
    text_area.configure(state="disabled")

    content_frame.grid_columnconfigure(0, weight=1)
    content_frame.grid_columnconfigure(1, weight=1)
    content_frame.grid_rowconfigure(0, weight=1)

# ----------------------------- Splash Screen and Main Loop -----------------------------
def main():
    root = ctk.CTk()
    root.withdraw()  # Hide the main window during splash

    splash = ctk.CTkToplevel(root)
    splash.overrideredirect(True)

    splash_width = 800
    splash_height = 600
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    x = (screen_width - splash_width) // 2
    y = (screen_height - splash_height) // 2
    splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
    splash.configure(bg="#F0EAD6")

    # Header label for the splash screen
    splash_header = ctk.CTkLabel(
        splash,
        text="OCR WIZARD",
        font=("Times New Roman", 40, "bold"),
        text_color="Red",
        fg_color="#4F709C",
        corner_radius=20
    )
    splash_header.pack(pady=(150, 20), padx=50, fill="x")

    # Progress bar setup (smooth, non-blocking update)
    progress = ctk.CTkProgressBar(splash, mode="determinate", height=20, corner_radius=10)
    progress.pack(pady=(80, 10), padx=50, fill="x")
    progress.set(0)

    def update_progress(i=0):
        if i <= 100:
            progress.set(i / 100)
            splash.after(20, update_progress, i + 1)
        else:
            # Once progress completes, wait a bit and then destroy the splash screen.
            root.after(500, destroy_splash)

    def destroy_splash():
        splash.destroy()
        root.deiconify()  # Show the main window
        setup_main_gui(root)

    update_progress()  # Start the progress bar update

    root.mainloop()

if __name__ == "__main__":
    main()
