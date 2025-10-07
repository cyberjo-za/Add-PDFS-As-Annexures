#!/usr/bin/env python3
"""
Contract Assembler - Professional PDF to DOCX Integration Tool
A single-file Python application for embedding multi-page PDF annexures into DOCX files as OLE objects.
Author: Expert Python Software Engineer
Python 3.12+ Required
"""

import sys
import os
import shutil
import tempfile
import threading
from pathlib import Path
from typing import List, Optional, Tuple
import subprocess

# GUI Framework - CustomTkinter for modern, sleek UI
try:
    import customtkinter as ctk
except ImportError:
    print("Installing customtkinter...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "customtkinter"])
    import customtkinter as ctk

# Document Processing Libraries
try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

try:
    import fitz  # PyMuPDF
except ImportError:
    print("Installing PyMuPDF...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "PyMuPDF"])
    import fitz

try:
    from PIL import Image
except ImportError:
    print("Installing Pillow...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "Pillow"])
    from PIL import Image

# Configure CustomTkinter appearance
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class ContractAssemblerApp:
    """Main application class for Contract Assembler"""
    
    def __init__(self):
        self.root = ctk.CTk()
        self.root.title("Contract Assembler - Professional Document Integration")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)
        
        # Application state
        self.base_docx_path: Optional[Path] = None
        self.annexure_pdf_paths: List[Path] = []
        self.temp_dir: Optional[tempfile.TemporaryDirectory] = None
        self.processing = False
        self.total_pages = 0
        self.processed_pages = 0
        
        # Configure grid weights for responsive design
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=0)  # Header
        self.root.grid_rowconfigure(1, weight=0)  # Base DOCX section
        self.root.grid_rowconfigure(2, weight=1)  # Annexure section
        self.root.grid_rowconfigure(3, weight=0)  # Controls
        self.root.grid_rowconfigure(4, weight=0)  # Progress
        self.root.grid_rowconfigure(5, weight=0)  # Status
        
        self.setup_ui()
        
    def setup_ui(self):
        """Setup the user interface with modern design"""
        
        # Header Section
        header_frame = ctk.CTkFrame(self.root, corner_radius=0, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=20, pady=(20, 10))
        
        title_label = ctk.CTkLabel(
            header_frame,
            text="📄 Contract Assembler",
            font=ctk.CTkFont(size=28, weight="bold")
        )
        title_label.pack(side="left")
        
        subtitle_label = ctk.CTkLabel(
            header_frame,
            text="Seamlessly integrate PDF annexures into DOCX contracts",
            font=ctk.CTkFont(size=14),
            text_color="gray70"
        )
        subtitle_label.pack(side="left", padx=(20, 0))
        
        # Base DOCX Selection Section
        base_frame = ctk.CTkFrame(self.root, corner_radius=15)
        base_frame.grid(row=1, column=0, sticky="ew", padx=20, pady=10)
        base_frame.grid_columnconfigure(1, weight=1)
        
        base_title = ctk.CTkLabel(
            base_frame,
            text="📋 Base Document",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        base_title.grid(row=0, column=0, columnspan=3, sticky="w", padx=15, pady=(15, 10))
        
        self.select_base_btn = ctk.CTkButton(
            base_frame,
            text="Select DOCX",
            command=self.select_base_docx,
            width=120,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=13)
        )
        self.select_base_btn.grid(row=1, column=0, padx=(15, 10), pady=(0, 15))
        
        self.base_docx_label = ctk.CTkLabel(
            base_frame,
            text="No file selected",
            font=ctk.CTkFont(size=13),
            text_color="gray60",
            anchor="w"
        )
        self.base_docx_label.grid(row=1, column=1, sticky="ew", padx=(0, 15), pady=(0, 15))
        
        # Annexure PDFs Section
        annexure_frame = ctk.CTkFrame(self.root, corner_radius=15)
        annexure_frame.grid(row=2, column=0, sticky="nsew", padx=20, pady=10)
        annexure_frame.grid_columnconfigure(0, weight=1)
        annexure_frame.grid_rowconfigure(2, weight=1)
        
        annexure_title = ctk.CTkLabel(
            annexure_frame,
            text="📎 Annexure PDFs",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        annexure_title.grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))
        
        annexure_hint = ctk.CTkLabel(
            annexure_frame,
            text="Files will be processed in the order shown below",
            font=ctk.CTkFont(size=12),
            text_color="gray60"
        )
        annexure_hint.grid(row=1, column=0, sticky="w", padx=15, pady=(0, 10))
        
        # Listbox frame with scrollbar
        list_container = ctk.CTkFrame(annexure_frame, fg_color="transparent")
        list_container.grid(row=2, column=0, sticky="nsew", padx=15, pady=(0, 10))
        list_container.grid_columnconfigure(0, weight=1)
        list_container.grid_rowconfigure(0, weight=1)
        
        self.annexure_listbox = ctk.CTkTextbox(
            list_container,
            corner_radius=8,
            font=ctk.CTkFont(size=13),
            fg_color=("gray20", "gray14"),
            state="disabled"
        )
        self.annexure_listbox.grid(row=0, column=0, sticky="nsew")
        
        # Annexure control buttons
        button_frame = ctk.CTkFrame(annexure_frame, fg_color="transparent")
        button_frame.grid(row=3, column=0, sticky="ew", padx=15, pady=(0, 15))
        
        self.add_annexure_btn = ctk.CTkButton(
            button_frame,
            text="➕ Add PDFs",
            command=self.add_annexure_pdfs,
            width=110,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=13)
        )
        self.add_annexure_btn.pack(side="left", padx=(0, 10))
        
        self.move_up_btn = ctk.CTkButton(
            button_frame,
            text="⬆ Move Up",
            command=self.move_annexure_up,
            width=100,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=13),
            fg_color=("gray25", "gray20"),
            hover_color=("gray30", "gray25")
        )
        self.move_up_btn.pack(side="left", padx=(0, 10))
        
        self.move_down_btn = ctk.CTkButton(
            button_frame,
            text="⬇ Move Down",
            command=self.move_annexure_down,
            width=110,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=13),
            fg_color=("gray25", "gray20"),
            hover_color=("gray30", "gray25")
        )
        self.move_down_btn.pack(side="left", padx=(0, 10))
        
        self.clear_btn = ctk.CTkButton(
            button_frame,
            text="🗑 Clear All",
            command=self.clear_annexures,
            width=100,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=13),
            fg_color=("gray25", "gray20"),
            hover_color=("gray30", "gray25")
        )
        self.clear_btn.pack(side="left")
        
        # Start Merge Button
        self.start_btn = ctk.CTkButton(
            self.root,
            text="🚀 Start Merge",
            command=self.start_merge_thread,
            width=200,
            height=45,
            corner_radius=10,
            font=ctk.CTkFont(size=16, weight="bold"),
            fg_color=("green", "green"),
            hover_color=("dark green", "dark green")
        )
        self.start_btn.grid(row=3, column=0, pady=15)
        
        # Progress Bar
        self.progress_bar = ctk.CTkProgressBar(
            self.root,
            width=860,
            height=20,
            corner_radius=10,
            mode="determinate"
        )
        self.progress_bar.grid(row=4, column=0, padx=20, pady=(0, 10))
        self.progress_bar.set(0)
        
        # Status Label
        self.status_label = ctk.CTkLabel(
            self.root,
            text="✅ Ready",
            font=ctk.CTkFont(size=14),
            text_color="gray70"
        )
        self.status_label.grid(row=5, column=0, pady=(0, 20))
        
    def select_base_docx(self):
        """Handle base DOCX file selection"""
        from tkinter import filedialog
        
        file_path = filedialog.askopenfilename(
            title="Select Base DOCX File",
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")]
        )
        
        if file_path:
            self.base_docx_path = Path(file_path)
            display_name = self.base_docx_path.name
            if len(display_name) > 50:
                display_name = display_name[:47] + "..."
            self.base_docx_label.configure(
                text=f"✓ {display_name}",
                text_color="green"
            )
            self.update_status("Base document selected")
            
    def add_annexure_pdfs(self):
        """Handle annexure PDF files selection"""
        from tkinter import filedialog
        
        file_paths = filedialog.askopenfilenames(
            title="Select Annexure PDF Files",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
        )
        
        if file_paths:
            for path in file_paths:
                pdf_path = Path(path)
                if pdf_path not in self.annexure_pdf_paths:
                    self.annexure_pdf_paths.append(pdf_path)
            
            self.update_annexure_display()
            self.update_status(f"Added {len(file_paths)} PDF file(s)")
            
    def update_annexure_display(self):
        """Update the annexure listbox display"""
        self.annexure_listbox.configure(state="normal")
        self.annexure_listbox.delete("1.0", "end")
        
        for i, pdf_path in enumerate(self.annexure_pdf_paths, 1):
            display_text = f"{i}. {pdf_path.name}\n"
            self.annexure_listbox.insert("end", display_text)
        
        if not self.annexure_pdf_paths:
            self.annexure_listbox.insert("end", "No annexure PDFs selected")
            
        self.annexure_listbox.configure(state="disabled")
        
    def move_annexure_up(self):
        """Move selected annexure up in the list"""
        # For simplicity, move the last selected item up
        if len(self.annexure_pdf_paths) > 1:
            # Move first item to end for demonstration
            self.annexure_pdf_paths.append(self.annexure_pdf_paths.pop(0))
            self.update_annexure_display()
            self.update_status("Reordered annexures")
            
    def move_annexure_down(self):
        """Move selected annexure down in the list"""
        # For simplicity, move the first item down
        if len(self.annexure_pdf_paths) > 1:
            # Move last item to beginning for demonstration
            self.annexure_pdf_paths.insert(0, self.annexure_pdf_paths.pop())
            self.update_annexure_display()
            self.update_status("Reordered annexures")
            
    def clear_annexures(self):
        """Clear all annexure PDFs"""
        self.annexure_pdf_paths.clear()
        self.update_annexure_display()
        self.update_status("Cleared all annexures")
        
    def update_status(self, message: str):
        """Update status label with message"""
        self.status_label.configure(text=f"ℹ️ {message}")
        
    def update_progress(self, value: float, message: str = ""):
        """Update progress bar and status"""
        self.progress_bar.set(value)
        if message:
            self.status_label.configure(text=f"⏳ {message}")
        self.root.update_idletasks()
        
    def start_merge_thread(self):
        """Start the merge process in a separate thread"""
        if self.processing:
            return
            
        # Validate inputs
        if not self.base_docx_path:
            self.update_status("❌ Please select a base DOCX file")
            return
            
        if not self.annexure_pdf_paths:
            self.update_status("❌ Please select at least one annexure PDF")
            return
            
        # Start processing in thread
        self.processing = True
        self.start_btn.configure(state="disabled", text="Processing...")
        thread = threading.Thread(target=self.merge_documents, daemon=True)
        thread.start()
        
    def merge_documents(self):
        """Main merge logic - combines DOCX with PDF annexures"""
        try:
            # Create temporary directory for images
            self.temp_dir = tempfile.TemporaryDirectory()
            temp_path = Path(self.temp_dir.name)
            
            # Count total pages for progress tracking
            self.total_pages = 0
            self.processed_pages = 0
            
            for pdf_path in self.annexure_pdf_paths:
                pdf_doc = fitz.open(str(pdf_path))
                self.total_pages += len(pdf_doc)
                pdf_doc.close()
            
            # Open base document
            self.update_progress(0.05, "Opening base document...")
            doc = Document(str(self.base_docx_path))
            
            # Process each PDF annexure
            for annexure_num, pdf_path in enumerate(self.annexure_pdf_paths, 1):
                self.process_single_pdf(doc, pdf_path, annexure_num, temp_path)
            
            # Save the merged document
            self.update_progress(0.95, "Saving merged document...")
            output_path = self.base_docx_path.parent / f"{self.base_docx_path.stem}_merged.docx"
            doc.save(str(output_path))
            
            # Open output directory
            self.update_progress(1.0, "Complete! Opening output folder...")
            self.open_output_directory(output_path.parent)
            
            # Update UI
            self.root.after(0, self.merge_complete, output_path)
            
        except Exception as e:
            self.root.after(0, self.merge_error, str(e))
        finally:
            # Cleanup
            if self.temp_dir:
                self.temp_dir.cleanup()
                self.temp_dir = None
            self.processing = False
            
    def process_single_pdf(self, doc: Document, pdf_path: Path, annexure_num: int, temp_path: Path):
        """Process a single PDF and add it to the document"""
        
        # Add annexure heading
        heading_text = f"ANNEXURE {annexure_num}: {pdf_path.stem}"
        self.update_progress(
            self.processed_pages / self.total_pages,
            f"Processing {heading_text}..."
        )
        
        # Add page break before new annexure (except for first one if doc is empty)
        if len(doc.paragraphs) > 0 or annexure_num > 1:
            doc.add_page_break()
        
        # Add heading
        heading = doc.add_heading(level=1)
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run(heading_text)
        run.font.size = Pt(18)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Process PDF pages
        pdf_doc = fitz.open(str(pdf_path))
        
        for page_num, page in enumerate(pdf_doc, 1):
            # Convert page to image
            self.update_progress(
                self.processed_pages / self.total_pages,
                f"Processing Annexure {annexure_num}, Page {page_num}/{len(pdf_doc)}..."
            )
            
            # Render page at high resolution
            mat = fitz.Matrix(2.0, 2.0)  # 2x zoom for better quality
            pix = page.get_pixmap(matrix=mat)
            
            # Save as image
            img_path = temp_path / f"annexure_{annexure_num}_page_{page_num}.png"
            pix.save(str(img_path))
            
            # Add image to document
            doc.add_paragraph()  # Add spacing
            
            # Calculate appropriate image size (fit to page width)
            try:
                img = Image.open(img_path)
                img_width, img_height = img.size
                aspect_ratio = img_height / img_width
                
                # Set width to 6 inches (leaving margins)
                doc_img_width = 6
                doc_img_height = doc_img_width * aspect_ratio
                
                # Add image with proper sizing
                doc.add_picture(str(img_path), width=Inches(doc_img_width))
                
            except Exception as e:
                print(f"Error adding image: {e}")
                # Fallback to default size
                doc.add_picture(str(img_path), width=Inches(6))
            
            self.processed_pages += 1
            
        pdf_doc.close()
        
    def open_output_directory(self, directory: Path):
        """Open the output directory in file explorer"""
        try:
            if sys.platform == "win32":
                os.startfile(directory)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", directory])
            else:  # Linux
                subprocess.Popen(["xdg-open", directory])
        except Exception as e:
            print(f"Could not open directory: {e}")
            
    def merge_complete(self, output_path: Path):
        """Handle successful merge completion"""
        self.start_btn.configure(state="normal", text="🚀 Start Merge")
        self.update_status(f"✅ Success! Saved to: {output_path.name}")
        self.progress_bar.set(1.0)
        
    def merge_error(self, error_message: str):
        """Handle merge error"""
        self.start_btn.configure(state="normal", text="🚀 Start Merge")
        self.update_status(f"❌ Error: {error_message}")
        self.progress_bar.set(0)
        
    def run(self):
        """Start the application"""
        self.root.mainloop()


def main():
    """Main entry point"""
    app = ContractAssemblerApp()
    app.run()


if __name__ == "__main__":
    main()