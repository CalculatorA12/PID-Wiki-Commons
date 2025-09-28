import os
import sys
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import pandas as pd
import pywikibot
from pywikibot import FilePage
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
import random
import logging
from datetime import datetime
from pywikibot.exceptions import UploadError

class WikimediaCommonsUploader:
    def __init__(self, root):
        self.root = root
        self.root.title("Wikimedia Commons Batch Uploader")
        self.root.geometry("800x600")
        
        # Variables
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar(value="upload_results.xlsx")
        self.num_workers = tk.IntVar(value=3)
        self.username = tk.StringVar()
        self.is_running = False
        self.is_paused = False
        self.total_files = 0
        self.processed_files = 0
        self.successful_uploads = 0
        self.failed_uploads = 0
        self.start_time = None
        self.executor = None
        self.site = None
        
        # Results storage
        self.results = []
        
        # Setup logging
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('upload_log.txt'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        self.setup_ui()
        
    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configuration section
        config_frame = ttk.LabelFrame(main_frame, text="Configuration", padding="10")
        config_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Username
        ttk.Label(config_frame, text="Username:").grid(row=0, column=0, sticky=tk.W, padx=(0, 5))
        username_entry = ttk.Entry(config_frame, textvariable=self.username, width=30)
        username_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=(0, 10))
        
        # Input file selection
        ttk.Label(config_frame, text="Input Excel File:").grid(row=1, column=0, sticky=tk.W, padx=(0, 5))
        ttk.Entry(config_frame, textvariable=self.input_file, width=50).grid(row=1, column=1, sticky=(tk.W, tk.E), padx=(0, 5))
        ttk.Button(config_frame, text="Browse", command=self.browse_input_file).grid(row=1, column=2)
        
        # Output file
        ttk.Label(config_frame, text="Output Excel File:").grid(row=2, column=0, sticky=tk.W, padx=(0, 5))
        ttk.Entry(config_frame, textvariable=self.output_file, width=30).grid(row=2, column=1, sticky=(tk.W, tk.E), padx=(0, 10))
        
        # Number of workers
        ttk.Label(config_frame, text="Parallel Workers:").grid(row=3, column=0, sticky=tk.W, padx=(0, 5))
        workers_spinbox = ttk.Spinbox(config_frame, from_=1, to=10, textvariable=self.num_workers, width=10)
        workers_spinbox.grid(row=3, column=1, sticky=tk.W, padx=(0, 10))
        
        config_frame.columnconfigure(1, weight=1)
        
        # Control buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        self.start_btn = ttk.Button(button_frame, text="Start Upload", command=self.start_upload)
        self.start_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.pause_btn = ttk.Button(button_frame, text="Pause", command=self.pause_upload, state=tk.DISABLED)
        self.pause_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.stop_btn = ttk.Button(button_frame, text="Stop", command=self.stop_upload, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.test_connection_btn = ttk.Button(button_frame, text="Test Connection", command=lambda: self.test_internet_connection(show_success=True))
        self.test_connection_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        # Progress section
        progress_frame = ttk.LabelFrame(main_frame, text="Progress", padding="10")
        progress_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Progress bar
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 5))
        
        # Status labels
        self.status_label = ttk.Label(progress_frame, text="Ready")
        self.status_label.grid(row=1, column=0, sticky=tk.W)
        
        self.stats_label = ttk.Label(progress_frame, text="Files: 0/0 | Success: 0 | Failed: 0")
        self.stats_label.grid(row=2, column=0, sticky=tk.W)
        
        self.time_label = ttk.Label(progress_frame, text="Time: 00:00:00 | ETA: --:--:--")
        self.time_label.grid(row=3, column=0, sticky=tk.W)
        
        progress_frame.columnconfigure(0, weight=1)
        
        # Log section
        log_frame = ttk.LabelFrame(main_frame, text="Log", padding="10")
        log_frame.grid(row=3, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        
        self.log_text = tk.Text(log_frame, height=15, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        
        # Configure main grid
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
    def browse_input_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            
    def log_message(self, message, level="INFO"):
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted_message = f"[{timestamp}] {level}: {message}\n"
        
        self.log_text.insert(tk.END, formatted_message)
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
        if level == "ERROR":
            self.logger.error(message)
        elif level == "WARNING":
            self.logger.warning(message)
        else:
            self.logger.info(message)
            
    def test_internet_connection(self, show_success=False):
        """Test internet connectivity using multiple reliable endpoints"""
        test_urls = [
            "https://www.google.com",
            "https://commons.wikimedia.org",
            "https://www.cloudflare.com",
            "https://8.8.8.8"  # Google DNS
        ]
        
        for url in test_urls:
            try:
                response = requests.get(url, timeout=10)
                if response.status_code == 200:
                    if show_success:
                        self.log_message("Internet connection is working")
                        messagebox.showinfo("Connection Test", "Internet connection is working!")
                    return True
            except:
                continue
                
        # If all URLs fail, try a simple DNS lookup
        try:
            import socket
            socket.gethostbyname("google.com")
            return True
        except:
            pass
            
        if show_success:
            self.log_message("Internet connection failed", "ERROR")
        return False
            
    def wait_for_internet(self):
        """Wait for internet connection to be restored"""
        retry_count = 0
        while self.is_running and not self.test_internet_connection():
            retry_count += 1
            if retry_count == 1:  # Only log on first attempt
                self.log_message("Waiting for internet connection...")
            time.sleep(10)
        
        if self.is_running and retry_count > 0:
            self.log_message("Internet connection restored")
        return self.is_running
        
    def exponential_backoff(self, attempt, max_attempts=10):
        """Implement exponential backoff"""
        if attempt >= max_attempts:
            return False
        delay = min(2 ** attempt + random.uniform(0, 1), 300)  # Max 5 minutes
        self.log_message(f"Retrying in {delay:.2f} seconds (attempt {attempt + 1}/{max_attempts})")
        time.sleep(delay)
        return True
        
    def initialize_pywikibot(self):
        """Initialize Pywikibot with proper configuration"""
        try:
            # Check if username is provided
            if not self.username.get().strip():
                raise ValueError("Username is required")
            
            # Initialize site
            self.site = pywikibot.Site('commons', 'commons')
            self.site.login(user=self.username.get().strip())
            
            self.log_message(f"Successfully logged in as {self.username.get()}")
            return True
            
        except Exception as e:
            self.log_message(f"Failed to initialize Pywikibot: {str(e)}", "ERROR")
            return False
            
    def upload_single_file(self, row_data, row_index):
        """Upload a single file with exponential backoff"""
        file_path, target_filename, description = row_data
        
        # Add extension if not present
        if not any(target_filename.lower().endswith(ext) for ext in ['.jpg', '.jpeg', '.png', '.gif', '.svg', '.tiff', '.webp']):
            # Try to detect extension from file path
            _, ext = os.path.splitext(file_path)
            if ext:
                target_filename += ext.lower()
            else:
                target_filename += '.jpg'  # Default extension
                
        result = {
            'row': row_index + 1,
            'file_path': file_path,
            'target_filename': target_filename,
            'status': 'Failed',
            'error': '',
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
        for attempt in range(10):  # 10 exponential backoff attempts
            try:
                # Check if paused
                while self.is_paused and self.is_running:
                    time.sleep(0.5)
                    
                if not self.is_running:
                    result['error'] = 'Upload stopped by user'
                    return result
                
                # Check internet connection only if previous attempt failed
                if attempt > 0 and not self.test_internet_connection():
                    if not self.wait_for_internet():
                        result['error'] = 'No internet connection'
                        return result
                
                # Check if file exists
                if not os.path.exists(file_path):
                    result['error'] = f'File not found: {file_path}'
                    return result
                
                # Create FilePage
                file_page = FilePage(self.site, f'File:{target_filename}')
                
                # Check if file already exists
                if file_page.exists():
                    result['status'] = 'Skipped'
                    result['error'] = 'File already exists'
                    return result
                
                # Upload file
                self.log_message(f"Uploading {target_filename} (attempt {attempt + 1})")
                
                success = file_page.upload(
                    source=file_path,
                    comment=f"Batch upload via Pywikibot",
                    text=description,
                    ignore_warnings=True
                )
                
                if success:
                    result['status'] = 'Success'
                    result['error'] = ''
                    self.log_message(f"Successfully uploaded {target_filename}")
                    
                    # Wait 0.2 seconds after successful upload
                    time.sleep(0.2)
                    return result
                else:
                    result['error'] = 'Upload failed - server response'
                    
            except UploadError as e:
                result['error'] = f'Upload warning: {str(e)}'
                self.log_message(f"Upload warning for {target_filename}: {str(e)}", "WARNING")
                
            except Exception as e:
                result['error'] = f'Exception: {str(e)}'
                self.log_message(f"Error uploading {target_filename}: {str(e)}", "ERROR")
            
            # Apply exponential backoff
            if not self.exponential_backoff(attempt):
                break
                
        return result
        
    def update_progress(self):
        """Update progress indicators"""
        if self.total_files > 0:
            progress = (self.processed_files / self.total_files) * 100
            self.progress_var.set(progress)
            
            # Update stats
            self.stats_label.config(
                text=f"Files: {self.processed_files}/{self.total_files} | "
                     f"Success: {self.successful_uploads} | "
                     f"Failed: {self.failed_uploads}"
            )
            
            # Calculate time and ETA
            if self.start_time:
                elapsed = time.time() - self.start_time
                elapsed_str = time.strftime("%H:%M:%S", time.gmtime(elapsed))
                
                if self.processed_files > 0:
                    avg_time_per_file = elapsed / self.processed_files
                    remaining_files = self.total_files - self.processed_files
                    eta_seconds = avg_time_per_file * remaining_files
                    eta_str = time.strftime("%H:%M:%S", time.gmtime(eta_seconds))
                else:
                    eta_str = "--:--:--"
                    
                self.time_label.config(text=f"Time: {elapsed_str} | ETA: {eta_str}")
                
    def save_results(self):
        """Save results to Excel file"""
        try:
            df = pd.DataFrame(self.results)
            df.to_excel(self.output_file.get(), index=False)
            self.log_message(f"Results saved to {self.output_file.get()}")
        except Exception as e:
            self.log_message(f"Error saving results: {str(e)}", "ERROR")
            
    def upload_worker_thread(self):
        """Main upload worker thread"""
        try:
            # Read input file
            df = pd.read_excel(self.input_file.get(), header=None)
            self.total_files = len(df)
            
            if self.total_files == 0:
                self.log_message("No files found in Excel file", "ERROR")
                return
                
            self.log_message(f"Found {self.total_files} files to upload")
            
            # Initialize Pywikibot
            if not self.initialize_pywikibot():
                return
                
            # Process files with thread pool
            with ThreadPoolExecutor(max_workers=self.num_workers.get()) as executor:
                self.executor = executor
                
                # Submit all tasks
                future_to_row = {}
                for index, row in df.iterrows():
                    if not self.is_running:
                        break
                        
                    file_path = str(row[0]) if pd.notna(row[0]) else ""
                    target_filename = str(row[1]) if pd.notna(row[1]) else ""
                    description = str(row[2]) if pd.notna(row[2]) else ""
                    
                    if file_path and target_filename:
                        future = executor.submit(
                            self.upload_single_file, 
                            (file_path, target_filename, description),
                            index
                        )
                        future_to_row[future] = index
                        
                # Process completed tasks
                for future in as_completed(future_to_row):
                    if not self.is_running:
                        break
                        
                    try:
                        result = future.result()
                        self.results.append(result)
                        
                        self.processed_files += 1
                        
                        if result['status'] == 'Success':
                            self.successful_uploads += 1
                        else:
                            self.failed_uploads += 1
                            
                        self.update_progress()
                        
                    except Exception as e:
                        self.log_message(f"Error processing result: {str(e)}", "ERROR")
                        self.failed_uploads += 1
                        
            # Save results
            self.save_results()
            
        except Exception as e:
            self.log_message(f"Upload thread error: {str(e)}", "ERROR")
        finally:
            self.upload_finished()
            
    def upload_finished(self):
        """Called when upload process is finished"""
        self.is_running = False
        self.is_paused = False
        
        # Update UI
        self.start_btn.config(state=tk.NORMAL)
        self.pause_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.DISABLED)
        
        self.status_label.config(text="Upload completed")
        
        self.log_message("Upload process completed")
        self.log_message(f"Total: {self.total_files}, Success: {self.successful_uploads}, Failed: {self.failed_uploads}")
        
    def start_upload(self):
        """Start the upload process"""
        if not self.input_file.get():
            messagebox.showerror("Error", "Please select an input file")
            return
            
        if not self.username.get().strip():
            messagebox.showerror("Error", "Please enter your username")
            return
            
        if not os.path.exists(self.input_file.get()):
            messagebox.showerror("Error", "Input file does not exist")
            return
            
        # Reset counters
        self.processed_files = 0
        self.successful_uploads = 0
        self.failed_uploads = 0
        self.results = []
        self.start_time = time.time()
        
        # Update UI
        self.is_running = True
        self.is_paused = False
        self.start_btn.config(state=tk.DISABLED)
        self.pause_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.NORMAL)
        
        self.status_label.config(text="Starting upload...")
        self.log_message("Starting upload process")
        
        # Start worker thread
        threading.Thread(target=self.upload_worker_thread, daemon=True).start()
        
    def pause_upload(self):
        """Pause/resume the upload process"""
        if self.is_paused:
            self.is_paused = False
            self.pause_btn.config(text="Pause")
            self.status_label.config(text="Resuming upload...")
            self.log_message("Upload resumed")
        else:
            self.is_paused = True
            self.pause_btn.config(text="Resume")
            self.status_label.config(text="Upload paused")
            self.log_message("Upload paused")
            
    def stop_upload(self):
        """Stop the upload process"""
        self.is_running = False
        self.is_paused = False
        
        if self.executor:
            self.executor.shutdown(wait=False)
            
        self.status_label.config(text="Stopping upload...")
        self.log_message("Upload stopped by user")

def main():
    # Check if required configuration files exist
    config_files = ['user-config.py', 'user-password.py']
    missing_files = [f for f in config_files if not os.path.exists(f)]
    
    if missing_files:
        print("Missing configuration files:")
        for file in missing_files:
            print(f"  - {file}")
        print("\nPlease create the required configuration files before running the uploader.")
        print("See the documentation for details on how to create these files.")
        return
        
    root = tk.Tk()
    app = WikimediaCommonsUploader(root)
    root.mainloop()

if __name__ == "__main__":
    main()