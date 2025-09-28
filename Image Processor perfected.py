import sys
import subprocess
import importlib
import os
import math
from pathlib import Path

# Auto-install required packages
def install_packages():
    """Auto-install required packages if not present"""
    required_packages = {
        'opencv-python': 'cv2',
        'numpy': 'numpy',
        'pandas': 'pandas',
        'openpyxl': 'openpyxl',
        'requests': 'requests',
        'pillow': 'PIL',
        'google-cloud-vision': 'google.cloud.vision',
        'tqdm': 'tqdm',
        'tkinter': 'tkinter'
    }
    
    print("Checking and installing required packages...")
    for package, import_name in required_packages.items():
        try:
            if import_name == 'tkinter':
                import tkinter
            else:
                importlib.import_module(import_name.split('.')[0])
            print(f"✓ {package} already installed")
        except ImportError:
            print(f"Installing {package}...")
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", package])
                print(f"✓ {package} installed successfully")
            except Exception as e:
                print(f"✗ Failed to install {package}: {e}")
                if package == 'google-cloud-vision':
                    print("Please install manually: pip install google-cloud-vision")
                    sys.exit(1)

# Install packages before importing
install_packages()

import cv2
import numpy as np
import pandas as pd
import requests
from io import BytesIO
from PIL import Image
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
import json
import traceback
from tqdm import tqdm
import time
import re
import warnings
warnings.filterwarnings('ignore')

# Google Cloud Vision imports
try:
    from google.cloud import vision
    from google.oauth2 import service_account
except ImportError:
    print("Google Cloud Vision API not installed. Installing...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "google-cloud-vision"])
    from google.cloud import vision
    from google.oauth2 import service_account


class BengaliOCRProcessor:
    def __init__(self):
        self.vision_client = None
        self.output_dir = None
        self.excel_path = None
        self.api_key_path = None
        self.df = None
        self.progress_callback = None
        self.log_callback = None
        self.total_rows = 0
        self.processed_rows = 0
        self.stop_processing = False
        
    def initialize_vision_client(self, api_key_path):
        """Initialize Google Cloud Vision API client"""
        try:
            credentials = service_account.Credentials.from_service_account_file(api_key_path)
            self.vision_client = vision.ImageAnnotatorClient(credentials=credentials)
            return True, "Vision API initialized successfully"
        except Exception as e:
            return False, f"Failed to initialize Vision API: {str(e)}"
    
    def download_image(self, url):
        """Download image from URL"""
        try:
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            }
            response = requests.get(url, headers=headers, timeout=30)
            response.raise_for_status()
            
            # Load image using PIL first to validate
            img_pil = Image.open(BytesIO(response.content))
            # Convert to OpenCV format
            img_np = np.array(img_pil)
            
            # Handle different image formats
            if len(img_np.shape) == 2:  # Grayscale
                img_cv = cv2.cvtColor(img_np, cv2.COLOR_GRAY2BGR)
            elif len(img_np.shape) == 3:
                if img_np.shape[2] == 4:  # RGBA
                    img_cv = cv2.cvtColor(img_np, cv2.COLOR_RGBA2BGR)
                elif img_np.shape[2] == 3:  # RGB
                    img_cv = cv2.cvtColor(img_np, cv2.COLOR_RGB2BGR)
                else:
                    img_cv = img_np
            else:
                return None, "Invalid image format"
            
            return img_cv, None
        except requests.exceptions.Timeout:
            return None, "Download timeout"
        except requests.exceptions.RequestException as e:
            return None, f"Download failed: {str(e)}"
        except Exception as e:
            return None, f"Image processing error: {str(e)}"
    
    def find_white_separator(self, image):
        """
        Find white separator by scanning vertical columns and horizontal lines
        """
        height, width = image.shape[:2]
        start_row = int(height * 0.4)  # Start from 40% of image height
        
        # Step 1: Scan first 4 and last 4 vertical columns
        first_columns = list(range(4))  # columns 0, 1, 2, 3
        last_columns = list(range(width-4, width))  # last 4 columns
        all_columns = first_columns + last_columns
        
        column_heights = {}
        
        # Find bottom white columns for each column
        for col in all_columns:
                column_height = -1
                
                # Scan from bottom up to find continuous white column
                for y in range(height-1, start_row-1, -1):  # bottom to 40% height
                        pixel = image[y, col]
                        
                        # Check if pixel is 98% white (250/255 ≈ 98%)
                        white_threshold = 250
                        is_white = np.all(pixel >= white_threshold)
                        
                        if is_white:
                                if column_height == -1:  # First white pixel from bottom
                                        column_height = y
                        else:
                                # Found non-white pixel, this is the top of white column
                                if column_height != -1:
                                        column_heights[col] = height - 1 - y  # height of white column from bottom
                                break
                
                # If entire column from bottom to 40% is white
                if column_height != -1 and col not in column_heights:
                        column_heights[col] = height - 1 - start_row
        
        if not column_heights:
                return -1
        
        # Step 2: Find the top of the bottom white columns
        min_white_top = height
        for col, col_height in column_heights.items():
                white_top_row = height - col_height
                min_white_top = min(min_white_top, white_top_row)
        
        # Step 3: Scan horizontal lines between first and last columns
        # Scan 4+3+2+1=10 lines from each first column to each last column
        valid_lines = []
        
        for first_col in first_columns:
                for last_col in last_columns:
                        # Check if columns have similar heights (difference <= 4 pixels)
                        if first_col in column_heights and last_col in column_heights:
                                height_diff = abs(column_heights[first_col] - column_heights[last_col])
                                if height_diff > 4:
                                        continue  # Discard this line pair
                                
                                # Find the row to scan (top of white columns)
                                first_white_top = height - column_heights[first_col]
                                last_white_top = height - column_heights[last_col]
                                scan_row = max(first_white_top, last_white_top)  # Higher position
                                
                                # Check if this horizontal line is 95% white
                                if scan_row >= start_row and scan_row < height:
                                        row_pixels = image[scan_row, first_col:last_col+1]
                                        white_threshold = 250
                                        white_pixels = np.all(row_pixels >= white_threshold, axis=1)
                                        white_percentage = np.sum(white_pixels) / len(row_pixels)
                                        
                                        if white_percentage >= 0.95:
                                                valid_lines.append(scan_row)
        
        # Step 4: Find the topmost white line
        if valid_lines:
                cutoff_row = min(valid_lines)  # Topmost line
        elif column_heights:
                # Fallback to minimum white top if no valid horizontal lines
                cutoff_row = min_white_top
        else:
                return -1
        
        # Step 5: Calculate dynamic offset and return separator_row above cutoff_row
        offset = round(2 + 3/math.log(3100/670) * math.log(height/670))
        if offset < 2:
                offset = 2
        
        separator_row = cutoff_row - offset
        
        height_38_percent = int(height * 0.38)
        height_42_percent = int(height * 0.42)
        if (height_38_percent <= cutoff_row <= height_42_percent) or not valid_lines:
                fallback_consecutive_white_lines = 0
                fallback_separator_row = -1
                
                # Dynamic threshold based on equation
                fallback_required_lines = round((4 / math.log(3100 / 670)) * math.log(height / 670) + 5)
                if fallback_required_lines <= 1:
                        fallback_required_lines = 2  # enforce minimum
                
                for y_fallback in range(start_row, height):
                        row_fallback = image[y_fallback]
                        
                        # White pixel: all RGB values >= 250
                        fallback_white_threshold = 250
                        fallback_white_pixels = np.all(row_fallback >= fallback_white_threshold, axis=1)
                        fallback_white_percentage = np.sum(fallback_white_pixels) / width
                        
                        if fallback_white_percentage >= 0.95:
                                fallback_consecutive_white_lines += 1
                                if fallback_consecutive_white_lines >= fallback_required_lines:
                                        # Dynamic separator offset
                                        if fallback_consecutive_white_lines >= 10:
                                                fallback_separator_row_y_offset = fallback_consecutive_white_lines + 5
                                        elif fallback_consecutive_white_lines in (1, 2, 3):
                                                fallback_separator_row_y_offset = 2
                                        else:  # 4-9
                                                fallback_separator_row_y_offset = fallback_consecutive_white_lines + 5
                                        
                                        fallback_separator_row = y_fallback - fallback_separator_row_y_offset
                                        break
                        else:
                                fallback_consecutive_white_lines = 0
                
                if fallback_separator_row != -1:
                        separator_row = fallback_separator_row        
        
        return separator_row
    
    def crop_image_sections(self, image, separator_row):
        """Split image into photo section and text section"""
        if separator_row == -1:
            return None, image  # No separator found, treat whole image as text section
        
        photo_section = image[:separator_row, :]
        text_section = image[separator_row:, :]
        
        return photo_section, text_section
    
    def perform_ocr(self, image):
        """Perform OCR on the text section using Google Cloud Vision API"""
        try:
                # Convert OpenCV image to bytes
                _, buffer = cv2.imencode('.png', image)
                image_bytes = buffer.tobytes()
                
                # Create Vision API image object
                vision_image = vision.Image(content=image_bytes)
                
                # Set language hints for Bengali and English
                image_context = vision.ImageContext(language_hints=['bn', 'en'])
                
                # Perform text detection
                response = self.vision_client.text_detection(
                        image=vision_image,
                        image_context=image_context
                )
                
                # Extract text
                if response.text_annotations:
                        # First annotation contains the entire detected text
                        raw_text = response.text_annotations[0].description
                        
                        # Normalize whitespace: replace any sequence of whitespace (newlines, tabs, multiple spaces)
                        # with a single space. This prevents line-joins like "abc" + "def" -> "abcdef".
                        normalized = re.sub(r'\s+', ' ', raw_text).strip()
                        
                        return normalized
                else:
                        return ""
                        
        except Exception as e:
                return f"OCR Error: {str(e)}"
    
    def save_image(self, image, filename, row_index):
        """Save image with unique filename"""
        try:
            # Create output directory if it doesn't exist
            os.makedirs(self.output_dir, exist_ok=True)
            
            # Clean filename (remove invalid characters)
            clean_name = "".join(c for c in filename if c.isalnum() or c in (' ', '-', '_', '.')).strip()
            if not clean_name:
                clean_name = f"image_{row_index}"
            
            # Determine file extension from original URL or default to jpg
            base_name = clean_name.rsplit('.', 1)[0] if '.' in clean_name else clean_name
            extension = clean_name.rsplit('.', 1)[1] if '.' in clean_name and len(clean_name.rsplit('.', 1)) > 1 else 'jpg'
            
            # Ensure unique filename
            file_path = os.path.join(self.output_dir, f"{base_name}.{extension}")
            counter = 1
            while os.path.exists(file_path):
                file_path = os.path.join(self.output_dir, f"{base_name}_{counter}.{extension}")
                counter += 1
            
            # Save image
            success = cv2.imwrite(file_path, image)
            if success:
                return file_path, None
            else:
                return None, "Failed to save image"
                
        except Exception as e:
            return None, f"Save error: {str(e)}"
    
    def process_single_row(self, row_index, row_data):
        """Process a single row from the Excel file"""
        result = {
            'index': row_index,
            'file_path': '',
            'ocr_text': '',
            'status': ''
        }
        
        try:
            # Get data from row
            custom_filename = str(row_data.iloc[0]) if pd.notna(row_data.iloc[0]) else f"image_{row_index}"
            image_url = str(row_data.iloc[2]) if pd.notna(row_data.iloc[2]) else None
            
            # Check if URL exists
            if not image_url or image_url == 'nan':
                result['status'] = 'No URL provided'
                return result
            
            # Download image
            self.log_callback(f"Row {row_index}: Downloading image...")
            image, error = self.download_image(image_url)
            if error:
                result['status'] = f"Failed to download: {error}"
                return result
            
            # Find white separator
            self.log_callback(f"Row {row_index}: Finding separator...")
            separator_row = self.find_white_separator(image)
            
            # Crop image sections
            photo_section, text_section = self.crop_image_sections(image, separator_row)
            
            if separator_row == -1:
                result['status'] = 'No separator found - saved full image'
                # Save the full image
                file_path, save_error = self.save_image(image, custom_filename, row_index)
            else:
                # Save only the photo section
                file_path, save_error = self.save_image(photo_section, custom_filename, row_index)
            
            if save_error:
                result['status'] = f"Failed to save: {save_error}"
                return result
            
            result['file_path'] = file_path
            
            # Perform OCR on text section
            if separator_row != -1:
                self.log_callback(f"Row {row_index}: Performing OCR...")
                ocr_text = self.perform_ocr(text_section)
                result['ocr_text'] = ocr_text
                
                if ocr_text.startswith("OCR Error"):
                    result['status'] = 'OCR failed'
                elif not ocr_text:
                    result['status'] = 'No text detected'
                else:
                    result['status'] = 'Success'
            else:
                result['status'] = 'No text section'
            
            self.log_callback(f"Row {row_index}: Completed successfully")
            
        except Exception as e:
            result['status'] = f"Error: {str(e)}"
            self.log_callback(f"Row {row_index}: Error - {str(e)}")
        
        return result
    
    def process_excel_parallel(self, num_rows=None, max_workers=5):
        """Process Excel file with parallel execution"""
        try:
            # Load Excel file
            self.df = pd.read_excel(self.excel_path, header=None)
            total_rows = len(self.df)
            
            # Determine number of rows to process
            if num_rows and num_rows < total_rows:
                rows_to_process = num_rows
            else:
                rows_to_process = total_rows
            
            self.total_rows = rows_to_process
            self.processed_rows = 0
            
            self.log_callback(f"Processing {rows_to_process} rows with {max_workers} workers...")
            
            # Prepare results DataFrame
            results_dict = {}
            
            # Process rows in parallel
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                # Submit all tasks
                futures = {}
                for idx in range(rows_to_process):
                    if self.stop_processing:
                        break
                    future = executor.submit(self.process_single_row, idx, self.df.iloc[idx])
                    futures[future] = idx
                
                # Process completed tasks
                for future in as_completed(futures):
                    if self.stop_processing:
                        executor.shutdown(wait=False)
                        break
                    
                    result = future.result()
                    row_idx = result['index']
                    
                    # Update DataFrame
                    results_dict[row_idx] = result
                    
                    # Update progress
                    self.processed_rows += 1
                    if self.progress_callback:
                        progress = (self.processed_rows / self.total_rows) * 100
                        self.progress_callback(progress, f"Processed {self.processed_rows}/{self.total_rows} rows")
            
            # Update DataFrame with results
            for idx, result in results_dict.items():
                self.df.loc[idx, 3] = result['file_path']  # Column D
                self.df.loc[idx, 4] = result['ocr_text']   # Column E
                self.df.loc[idx, 5] = result['status']     # Column F
            
            # Save updated Excel file
            output_path = self.excel_path.replace('.xlsx', '_updated.xlsx')
            self.df.to_excel(output_path, index=False, header=False)
            
            return True, f"Processing complete! Saved to {output_path}"
            
        except Exception as e:
            return False, f"Processing error: {str(e)}"


class OCRProcessorGUI:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Bengali OCR Image Processor")
        self.root.geometry("800x600")
        
        self.processor = BengaliOCRProcessor()
        self.setup_gui()
        
    def setup_gui(self):
        """Setup the GUI interface"""
        # Main container
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # Excel file selection
        ttk.Label(main_frame, text="Excel File:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.excel_path_var = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.excel_path_var, width=50).grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_excel).grid(row=0, column=2, padx=5, pady=5)
        
        # Output directory selection
        ttk.Label(main_frame, text="Output Directory:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.output_dir_var = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.output_dir_var, width=50).grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_output_dir).grid(row=1, column=2, padx=5, pady=5)
        
        # API Key file selection
        ttk.Label(main_frame, text="Google API Key JSON:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.api_key_var = tk.StringVar()
        ttk.Entry(main_frame, textvariable=self.api_key_var, width=50).grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_api_key).grid(row=2, column=2, padx=5, pady=5)
        
        # Processing options frame
        options_frame = ttk.LabelFrame(main_frame, text="Processing Options", padding="10")
        options_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        # Number of rows
        ttk.Label(options_frame, text="Rows to process:").grid(row=0, column=0, sticky=tk.W)
        self.process_all_var = tk.BooleanVar(value=True)
        ttk.Radiobutton(options_frame, text="All rows", variable=self.process_all_var, value=True, 
                       command=self.toggle_row_input).grid(row=0, column=1, sticky=tk.W)
        ttk.Radiobutton(options_frame, text="Specific number:", variable=self.process_all_var, value=False,
                       command=self.toggle_row_input).grid(row=0, column=2, sticky=tk.W)
        self.num_rows_var = tk.StringVar(value="10")
        self.num_rows_entry = ttk.Entry(options_frame, textvariable=self.num_rows_var, width=10, state="disabled")
        self.num_rows_entry.grid(row=0, column=3, sticky=tk.W, padx=5)
        
        # Parallel workers
        ttk.Label(options_frame, text="Parallel workers:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.workers_var = tk.StringVar(value="5")
        workers_spinbox = ttk.Spinbox(options_frame, from_=1, to=20, textvariable=self.workers_var, width=10)
        workers_spinbox.grid(row=1, column=1, sticky=tk.W, pady=5)
        
        # Progress bar
        ttk.Label(main_frame, text="Progress:").grid(row=4, column=0, sticky=tk.W, pady=5)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=4, column=1, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        
        # Progress label
        self.progress_label = ttk.Label(main_frame, text="Ready to process")
        self.progress_label.grid(row=5, column=1, sticky=tk.W)
        
        # Log output
        log_frame = ttk.LabelFrame(main_frame, text="Processing Log", padding="5")
        log_frame.grid(row=6, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        main_frame.rowconfigure(6, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10, width=70)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Control buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=7, column=0, columnspan=3, pady=10)
        
        self.start_button = ttk.Button(button_frame, text="Start Processing", command=self.start_processing)
        self.start_button.pack(side=tk.LEFT, padx=5)
        
        self.stop_button = ttk.Button(button_frame, text="Stop", command=self.stop_processing, state="disabled")
        self.stop_button.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(button_frame, text="Clear Log", command=self.clear_log).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Exit", command=self.root.quit).pack(side=tk.LEFT, padx=5)
    
    def toggle_row_input(self):
        """Enable/disable row number input based on radio button selection"""
        if self.process_all_var.get():
            self.num_rows_entry.config(state="disabled")
        else:
            self.num_rows_entry.config(state="normal")
    
    def browse_excel(self):
        """Browse for Excel file"""
        filename = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.excel_path_var.set(filename)
            self.log_message(f"Selected Excel file: {filename}")
    
    def browse_output_dir(self):
        """Browse for output directory"""
        directory = filedialog.askdirectory(title="Select output directory")
        if directory:
            self.output_dir_var.set(directory)
            self.log_message(f"Selected output directory: {directory}")
    
    def browse_api_key(self):
        """Browse for API key JSON file"""
        filename = filedialog.askopenfilename(
            title="Select Google API Key JSON file",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if filename:
            self.api_key_var.set(filename)
            self.log_message(f"Selected API key file: {filename}")
    
    def log_message(self, message):
        """Add message to log"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def update_progress(self, value, message):
        """Update progress bar and label"""
        self.progress_var.set(value)
        self.progress_label.config(text=message)
        self.root.update_idletasks()
    
    def clear_log(self):
        """Clear the log text"""
        self.log_text.delete(1.0, tk.END)
    
    def validate_inputs(self):
        """Validate all inputs before processing"""
        if not self.excel_path_var.get():
            messagebox.showerror("Error", "Please select an Excel file")
            return False
        
        if not os.path.exists(self.excel_path_var.get()):
            messagebox.showerror("Error", "Excel file does not exist")
            return False
        
        if not self.output_dir_var.get():
            messagebox.showerror("Error", "Please select an output directory")
            return False
        
        if not self.api_key_var.get():
            messagebox.showerror("Error", "Please select Google API Key JSON file")
            return False
        
        if not os.path.exists(self.api_key_var.get()):
            messagebox.showerror("Error", "API Key file does not exist")
            return False
        
        if not self.process_all_var.get():
            try:
                num_rows = int(self.num_rows_var.get())
                if num_rows <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Error", "Please enter a valid number of rows")
                return False
        
        return True
    
    def start_processing(self):
        """Start the processing in a separate thread"""
        if not self.validate_inputs():
            return
        
        # Initialize processor
        self.processor.excel_path = self.excel_path_var.get()
        self.processor.output_dir = self.output_dir_var.get()
        self.processor.api_key_path = self.api_key_var.get()
        self.processor.progress_callback = self.update_progress
        self.processor.log_callback = self.log_message
        self.processor.stop_processing = False
        
        # Initialize Vision API
        self.log_message("Initializing Google Vision API...")
        success, message = self.processor.initialize_vision_client(self.api_key_var.get())
        if not success:
            messagebox.showerror("Error", message)
            return
        self.log_message(message)
        
        # Disable start button, enable stop button
        self.start_button.config(state="disabled")
        self.stop_button.config(state="normal")
        
        # Get processing parameters
        num_rows = None if self.process_all_var.get() else int(self.num_rows_var.get())
        max_workers = int(self.workers_var.get())
        
        # Start processing in separate thread
        processing_thread = threading.Thread(
            target=self.process_thread,
            args=(num_rows, max_workers),
            daemon=True
        )
        processing_thread.start()
    
    def process_thread(self, num_rows, max_workers):
        """Processing thread function"""
        try:
            success, message = self.processor.process_excel_parallel(num_rows, max_workers)
            
            # Update GUI in main thread
            self.root.after(0, self.processing_complete, success, message)
            
        except Exception as e:
            error_message = f"Processing failed: {str(e)}\n{traceback.format_exc()}"
            self.root.after(0, self.processing_complete, False, error_message)
    
    def processing_complete(self, success, message):
        """Handle processing completion"""
        self.log_message(message)
        
        if success:
            messagebox.showinfo("Success", message)
        else:
            messagebox.showerror("Error", message)
        
        # Reset buttons
        self.start_button.config(state="normal")
        self.stop_button.config(state="disabled")
        
        # Reset progress
        self.progress_var.set(0)
        self.progress_label.config(text="Ready to process")
    
    def stop_processing(self):
        """Stop the processing"""
        self.processor.stop_processing = True
        self.log_message("Stopping processing...")
        self.stop_button.config(state="disabled")
    
    def run(self):
        """Start the GUI"""
        self.root.mainloop()


def main():
    """Main entry point"""
    print("=" * 60)
    print("Bengali OCR Image Processor")
    print("=" * 60)
    
    # Check if running with GUI support
    try:
        app = OCRProcessorGUI()
        app.run()
    except Exception as e:
        print(f"Error starting GUI: {e}")
        print("Please ensure you have a display environment available")
        sys.exit(1)


if __name__ == "__main__":
    main()