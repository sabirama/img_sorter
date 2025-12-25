import os
import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import shutil
import re
from PIL import Image, ImageTk
import threading

class ImageSorterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Image Sorting and Renaming Tool")
        self.root.geometry("800x700")
        
        # Variables
        self.source_folder = tk.StringVar()
        self.excel_file = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.progress_var = tk.DoubleVar()
        self.status_var = tk.StringVar(value="Ready")
        
        # Setup UI
        self.setup_ui()
        
    def setup_ui(self):
        # Title
        title_label = tk.Label(self.root, text="Image Sorting and Renaming Tool", 
                              font=("Arial", 16, "bold"))
        title_label.pack(pady=10)
        
        # Source Folder Selection
        frame1 = tk.Frame(self.root)
        frame1.pack(fill="x", padx=20, pady=5)
        
        tk.Label(frame1, text="Source Image Folder:", width=20, anchor="w").pack(side="left")
        tk.Entry(frame1, textvariable=self.source_folder, width=50).pack(side="left", padx=5)
        tk.Button(frame1, text="Browse", command=self.browse_source).pack(side="left")
        
        # Excel File Selection
        frame2 = tk.Frame(self.root)
        frame2.pack(fill="x", padx=20, pady=5)
        
        tk.Label(frame2, text="Excel File:", width=20, anchor="w").pack(side="left")
        tk.Entry(frame2, textvariable=self.excel_file, width=50).pack(side="left", padx=5)
        tk.Button(frame2, text="Browse", command=self.browse_excel).pack(side="left")
        
        # Output Folder Selection
        frame3 = tk.Frame(self.root)
        frame3.pack(fill="x", padx=20, pady=5)
        
        tk.Label(frame3, text="Output Folder:", width=20, anchor="w").pack(side="left")
        tk.Entry(frame3, textvariable=self.output_folder, width=50).pack(side="left", padx=5)
        tk.Button(frame3, text="Browse", command=self.browse_output).pack(side="left")
        
        # Excel Format Information
        info_frame = tk.LabelFrame(self.root, text="Excel File Format Requirements", padx=10, pady=10)
        info_frame.pack(fill="x", padx=20, pady=10)
        
        info_text = """Excel must contain these columns:
1. 'image_name' or similar: Contains reference numbers to match (e.g., '1234' or 'IMG_1234.jpg')
2. 'new_name': The new name for the image (e.g., 'john_doe_portrait')
3. 'group': Folder structure (e.g., 'Grade 12/John Doe' or 'Students/Freshmen')

Note: The app will extract 4-digit numbers from image filenames to match with the Excel data."""
        
        tk.Label(info_frame, text=info_text, justify="left", wraplength=700).pack()
        
        # Preview Area
        preview_frame = tk.LabelFrame(self.root, text="Preview", padx=10, pady=10)
        preview_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        self.preview_text = tk.Text(preview_frame, height=10, width=80)
        self.preview_text.pack(side="left", fill="both", expand=True)
        
        scrollbar = tk.Scrollbar(preview_frame, command=self.preview_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.preview_text.config(yscrollcommand=scrollbar.set)
        
        # Progress Bar
        progress_frame = tk.Frame(self.root)
        progress_frame.pack(fill="x", padx=20, pady=5)
        
        tk.Label(progress_frame, text="Progress:").pack(side="left")
        ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100).pack(side="left", fill="x", expand=True, padx=5)
        
        # Status Label
        tk.Label(self.root, textvariable=self.status_var, relief="sunken", anchor="w").pack(fill="x", padx=20, pady=5)
        
        # Buttons
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)
        
        tk.Button(button_frame, text="Preview Changes", command=self.preview_changes, 
                 bg="lightblue", width=15).pack(side="left", padx=5)
        tk.Button(button_frame, text="Process Images", command=self.process_images, 
                 bg="lightgreen", width=15).pack(side="left", padx=5)
        tk.Button(button_frame, text="Clear", command=self.clear_all, 
                 bg="lightcoral", width=15).pack(side="left", padx=5)
        
    def browse_source(self):
        folder = filedialog.askdirectory(title="Select Source Image Folder")
        if folder:
            self.source_folder.set(folder)
            
    def browse_excel(self):
        file = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file:
            self.excel_file.set(file)
            
    def browse_output(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder.set(folder)
            
    def extract_digits(self, filename):
        """Extract 4-digit numbers from filename"""
        # Find all sequences of 4 digits
        matches = re.findall(r'\d{4}', filename)
        return matches[-1] if matches else None
    
    def get_all_images(self, folder):
        """Recursively get all image files from folder and subfolders"""
        image_extensions = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.webp'}
        image_files = []
        
        for root_dir, _, files in os.walk(folder):
            for file in files:
                if os.path.splitext(file)[1].lower() in image_extensions:
                    image_files.append(os.path.join(root_dir, file))
        return image_files
    
    def preview_changes(self):
        """Preview the changes without actually making them"""
        if not self.validate_inputs():
            return
            
        self.preview_text.delete(1.0, tk.END)
        
        try:
            # Read Excel file
            df = pd.read_excel(self.excel_file.get())
            
            # Auto-detect column names (case insensitive)
            image_col = None
            new_name_col = None
            group_col = None
            
            for col in df.columns:
                col_lower = str(col).lower()
                if 'image' in col_lower or 'file' in col_lower:
                    image_col = col
                elif 'new' in col_lower and 'name' in col_lower:
                    new_name_col = col
                elif 'group' in col_lower or 'folder' in col_lower:
                    group_col = col
            
            if not all([image_col, new_name_col, group_col]):
                messagebox.showerror("Error", 
                    "Could not find required columns in Excel file.\n"
                    "Please ensure columns for image reference, new name, and group exist.")
                return
            
            # Get all images
            all_images = self.get_all_images(self.source_folder.get())
            
            # Create mapping from extracted digits to DataFrame rows
            digit_to_row = {}
            for idx, row in df.iterrows():
                ref_value = str(row[image_col])
                digits = self.extract_digits(ref_value)
                if digits:
                    digit_to_row[digits] = row
            
            # Preview matches
            self.preview_text.insert(tk.END, f"Found {len(all_images)} images in source folder\n")
            self.preview_text.insert(tk.END, f"Found {len(df)} records in Excel file\n")
            self.preview_text.insert(tk.END, "="*50 + "\n\n")
            
            matched = 0
            preview_list = []
            
            for img_path in all_images[:50]:  # Preview first 50 matches
                filename = os.path.basename(img_path)
                digits = self.extract_digits(filename)
                
                if digits and digits in digit_to_row:
                    matched += 1
                    row = digit_to_row[digits]
                    
                    # Get new name and group
                    new_name = str(row[new_name_col])
                    group = str(row[group_col])
                    
                    # Create output path
                    output_dir = os.path.join(self.output_folder.get(), group)
                    new_filename = f"{new_name}{os.path.splitext(filename)[1]}"
                    output_path = os.path.join(output_dir, new_filename)
                    
                    preview_list.append(f"✓ {filename} → {group}/{new_filename}")
            
            self.preview_text.insert(tk.END, f"\nMatched {matched} images\n")
            self.preview_text.insert(tk.END, f"Showing first {min(50, len(preview_list))} matches:\n\n")
            
            for item in preview_list:
                self.preview_text.insert(tk.END, item + "\n")
                
            if len(all_images) > 50:
                self.preview_text.insert(tk.END, f"\n... and {len(all_images) - 50} more images\n")
                
            self.status_var.set(f"Preview ready. Found {matched} matches out of {len(all_images)} images.")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to preview: {str(e)}")
            
    def process_images(self):
        """Process and rename images in a separate thread"""
        if not self.validate_inputs():
            return
            
        # Disable buttons during processing
        self.root.update()
        
        # Run in separate thread to keep UI responsive
        thread = threading.Thread(target=self._process_images_thread)
        thread.daemon = True
        thread.start()
        
    def _process_images_thread(self):
        """Thread function for processing images"""
        try:
            # Read Excel file
            df = pd.read_excel(self.excel_file.get())
            
            # Auto-detect column names
            image_col = None
            new_name_col = None
            group_col = None
            
            for col in df.columns:
                col_lower = str(col).lower()
                if 'image' in col_lower or 'file' in col_lower:
                    image_col = col
                elif 'new' in col_lower and 'name' in col_lower:
                    new_name_col = col
                elif 'group' in col_lower or 'folder' in col_lower:
                    group_col = col
            
            # Get all images
            all_images = self.get_all_images(self.source_folder.get())
            
            # Create mapping from extracted digits to DataFrame rows
            digit_to_row = {}
            for idx, row in df.iterrows():
                ref_value = str(row[image_col])
                digits = self.extract_digits(ref_value)
                if digits:
                    digit_to_row[digits] = row
            
            # Process images
            processed = 0
            skipped = 0
            errors = []
            
            self.progress_var.set(0)
            
            for i, img_path in enumerate(all_images):
                # Update progress
                progress = (i + 1) / len(all_images) * 100
                self.progress_var.set(progress)
                self.status_var.set(f"Processing {i+1}/{len(all_images)}: {os.path.basename(img_path)}")
                self.root.update_idletasks()
                
                filename = os.path.basename(img_path)
                digits = self.extract_digits(filename)
                
                if digits and digits in digit_to_row:
                    row = digit_to_row[digits]
                    
                    try:
                        # Get new name and group
                        new_name = str(row[new_name_col]).strip()
                        group = str(row[group_col]).strip()
                        
                        # Clean group path (replace invalid characters)
                        group = group.replace('\\', '/').replace(':', '')
                        
                        # Create output directory
                        output_dir = os.path.join(self.output_folder.get(), group)
                        os.makedirs(output_dir, exist_ok=True)
                        
                        # Create new filename with original extension
                        name_part = os.path.splitext(new_name)[0]
                        ext = os.path.splitext(filename)[1].lower()
                        new_filename = f"{name_part}{ext}"
                        
                        # Handle duplicate filenames
                        counter = 1
                        base_new_filename = new_filename
                        while os.path.exists(os.path.join(output_dir, new_filename)):
                            name, ext = os.path.splitext(base_new_filename)
                            new_filename = f"{name}_{counter}{ext}"
                            counter += 1
                        
                        # Copy and rename file
                        output_path = os.path.join(output_dir, new_filename)
                        shutil.copy2(img_path, output_path)
                        
                        processed += 1
                        
                    except Exception as e:
                        errors.append(f"{filename}: {str(e)}")
                        skipped += 1
                else:
                    skipped += 1
            
            # Update status
            self.progress_var.set(100)
            self.status_var.set(f"Completed! Processed: {processed}, Skipped: {skipped}")
            
            # Show summary
            summary = f"Processing Complete!\n\n"
            summary += f"Total images found: {len(all_images)}\n"
            summary += f"Successfully processed: {processed}\n"
            summary += f"Skipped (no match): {skipped}\n"
            
            if errors:
                summary += f"\nErrors ({len(errors)}):\n"
                for error in errors[:5]:  # Show first 5 errors
                    summary += f"• {error}\n"
                if len(errors) > 5:
                    summary += f"... and {len(errors) - 5} more errors\n"
                
                # Save errors to log file
                log_file = os.path.join(self.output_folder.get(), "processing_errors.log")
                with open(log_file, 'w') as f:
                    f.write("\n".join(errors))
                summary += f"\nFull error log saved to: {log_file}"
            
            messagebox.showinfo("Processing Complete", summary)
            
        except Exception as e:
            messagebox.showerror("Error", f"Processing failed: {str(e)}")
        finally:
            self.progress_var.set(0)
            
    def validate_inputs(self):
        """Validate all inputs"""
        if not self.source_folder.get():
            messagebox.showerror("Error", "Please select source image folder")
            return False
            
        if not self.excel_file.get():
            messagebox.showerror("Error", "Please select Excel file")
            return False
            
        if not self.output_folder.get():
            messagebox.showerror("Error", "Please select output folder")
            return False
            
        if not os.path.exists(self.source_folder.get()):
            messagebox.showerror("Error", "Source folder does not exist")
            return False
            
        if not os.path.exists(self.excel_file.get()):
            messagebox.showerror("Error", "Excel file does not exist")
            return False
            
        return True
        
    def clear_all(self):
        """Clear all inputs"""
        self.source_folder.set("")
        self.excel_file.set("")
        self.output_folder.set("")
        self.preview_text.delete(1.0, tk.END)
        self.progress_var.set(0)
        self.status_var.set("Ready")

def main():
    root = tk.Tk()
    app = ImageSorterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()