"""
Vertex AI Excel Translator — fixed temp-file saving
"""
import os, time, threading, queue, random, requests, pandas as pd, tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from google import genai

VERTEX_LOCATION = "us-central1"
WORKER_MODELS = [
    "gemini-2.0-flash-lite-001",
    "gemini-2.5-flash-lite",
    "gemini-2.0-flash-001",
]
FALLBACK_MODEL = "gemini-2.5-flash"
INTRA_MODEL_PAUSE = 0.5
INTERNET_CHECK_INTERVAL = 10
MAX_RETRIES = 5
INITIAL_BACKOFF = 1.0
BACKOFF_MULTIPLIER = 2.0
MAX_BACKOFF = 60.0

PROMPT_TEMPLATE = (
    'Convert this image description (below) into a single Wikimedia Commons–compliant filename (do NOT add the "File:" prefix, or wikitext, or Title:, do not add filename extention). Follow Wikimedia Commons file naming guidelines: be descriptive, specific, precise, concise and neutral; include date as YYYY-MM-DD if present; avoid photographer/source-only names. Remove any political bias or references to previous governments and strip flattering/propagandistic/honorific language. Output ONLY the filename (no explanation), Title Case, remove illegal filesystem characters but KEEP spaces, keep ≤240 bytes, and do not add filename extention. '
    'Text: "{text}"'
)

class TranslatorApp:
    def __init__(self, root):
        self.root = root
        root.title("Vertex Excel Bengali→English (Gemini)")
        frm = ttk.Frame(root, padding=10)
        frm.grid(sticky="nsew")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)

        ttk.Label(frm, text="Excel file:").grid(row=0, column=0, sticky="w")
        self.excel_path_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.excel_path_var, width=60).grid(row=0, column=1, sticky="we")
        ttk.Button(frm, text="Browse", command=self.browse_excel).grid(row=0, column=2, padx=6)

        ttk.Label(frm, text="Service JSON:").grid(row=1, column=0, sticky="w", pady=(6,0))
        self.json_path_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.json_path_var, width=60).grid(row=1, column=1, sticky="we", pady=(6,0))
        ttk.Button(frm, text="Browse", command=self.browse_json).grid(row=1, column=2, padx=6, pady=(6,0))

        ttk.Label(frm, text="GCP Project ID:").grid(row=2, column=0, sticky="w", pady=(6,0))
        self.project_id_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.project_id_var, width=60).grid(row=2, column=1, sticky="we", pady=(6,0))

        ttk.Label(frm, text="Rows to process:").grid(row=3, column=0, sticky="w", pady=(6,0))
        self.row_count_var = tk.StringVar(value="All")
        ttk.Combobox(frm, textvariable=self.row_count_var, values=["All"]+[str(i) for i in range(1,10001)], width=12).grid(row=3, column=1, sticky="w", pady=(6,0))
        ttk.Button(frm, text="Start", command=self.start).grid(row=3, column=2, pady=(6,0))

        self.progress = ttk.Progressbar(frm, length=520, mode="determinate")
        self.progress.grid(row=4, column=0, columnspan=3, pady=(10,0))
        self.log = scrolledtext.ScrolledText(frm, width=100, height=18, state="disabled")
        self.log.grid(row=5, column=0, columnspan=3, pady=(8,0))
        self.status_var = tk.StringVar(value="Idle")
        ttk.Label(frm, textvariable=self.status_var).grid(row=6, column=0, columnspan=3, sticky="w", pady=(6,0))

        self.stop_event = threading.Event()
        self.internet_available = True
        self.save_lock = threading.Lock()
        self.queues = [queue.Queue() for _ in WORKER_MODELS]

    def browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files","*.xlsx;*.xls")])
        if path: self.excel_path_var.set(path)
    def browse_json(self):
        path = filedialog.askopenfilename(filetypes=[("JSON files","*.json")])
        if path: self.json_path_var.set(path)

    def log_msg(self, msg):
        ts = time.strftime("%Y-%m-%d %H:%M:%S")
        self.log.configure(state="normal")
        self.log.insert("end",f"[{ts}] {msg}\n")
        self.log.see("end"); self.log.configure(state="disabled")
    def set_status(self,s): self.status_var.set(s)

    def start(self):
        if not self.excel_path_var.get(): messagebox.showerror("Error","Select Excel file"); return
        if not self.json_path_var.get(): messagebox.showerror("Error","Select Service JSON"); return
        if not self.project_id_var.get(): messagebox.showerror("Error","Enter GCP Project ID"); return
        os.environ["GOOGLE_APPLICATION_CREDENTIALS"]=self.json_path_var.get()
        os.environ["GOOGLE_CLOUD_PROJECT"]=self.project_id_var.get()
        os.environ["GOOGLE_CLOUD_LOCATION"]=VERTEX_LOCATION
        os.environ["GOOGLE_GENAI_USE_VERTEXAI"]="true"
        try:
            self.client=genai.Client(vertexai=True,project=self.project_id_var.get(),location=VERTEX_LOCATION)
        except Exception as e:
            messagebox.showerror("Auth Error",f"Failed init Google GenAI client: {e}");return
        try:
            df=pd.read_excel(self.excel_path_var.get(),engine="openpyxl",header=None)
        except Exception as e: messagebox.showerror("Error",f"Read Excel: {e}");return
        total_rows=len(df)
        rows_choice=self.row_count_var.get()
        if rows_choice=="All": end_idx=total_rows
        else:
            try: n=int(rows_choice); end_idx=min(n,total_rows)
            except: messagebox.showerror("Error","Invalid rows");return
        self.df=df; self.input_path=self.excel_path_var.get()
        base,ext=os.path.splitext(self.input_path)
        self.output_path=base+"_titled_progress.xlsx"
        self.end_idx=end_idx
        self.to_process_indices=[i for i in range(end_idx) if self._should_process_row(i)]
        if not self.to_process_indices: messagebox.showinfo("Nothing","No rows marked 'Success' in column F.");return
        for q in self.queues:
            while not q.empty():
                try:q.get_nowait()
                except:break
        for i,idx in enumerate(self.to_process_indices):
            qidx=i%len(self.queues)
            self.queues[qidx].put(idx)
        self.progress["maximum"]=len(self.to_process_indices);self.progress["value"]=0
        self.internet_available=self._check_internet()
        self.stop_event.clear()
        threading.Thread(target=self._internet_monitor,daemon=True).start()
        self.workers=[]
        for widx,model in enumerate(WORKER_MODELS):
            t=threading.Thread(target=self._model_worker,args=(widx,model),daemon=True);t.start();self.workers.append(t)
        threading.Thread(target=self._auto_save_loop,daemon=True).start()
        threading.Thread(target=self._monitor_done,daemon=True).start()
        self.set_status("Running");self.log_msg(f"Started. Output: {self.output_path}")

    def _should_process_row(self,idx):
        try: return str(self.df.iat[idx,7]).strip().lower()=="success"
        except: return False
    def _internet_monitor(self):
        while not self.stop_event.is_set():
            ok=self._check_internet()
            if ok and not self.internet_available:
                self.internet_available=True;self.log_msg("Internet restored");self.set_status("Running")
            elif not ok and self.internet_available:
                self.internet_available=False;self.log_msg("Internet lost — pausing");self.set_status("Waiting for internet...")
            time.sleep(INTERNET_CHECK_INTERVAL)
    def _check_internet(self):
        try:requests.get("https://www.google.com",timeout=5);return True
        except:return False

    def _model_worker(self,worker_idx,model_primary):
        q=self.queues[worker_idx];client=self.client
        while not q.empty() and not self.stop_event.is_set():
            if not self.internet_available: time.sleep(1);continue
            try:row_idx=q.get_nowait()
            except queue.Empty:break
            try:
                col_g = str(self.df.iat[row_idx,6])
                col_b = str(self.df.iat[row_idx,1])
                text = f"{col_g} {col_b}".strip()
            except Exception as e:self._write_status(row_idx,"",f"ReadError:{e}");self._progress_increment();q.task_done();continue
            if not text.strip():
                self._write_status(row_idx,"","EmptyText");self._progress_increment();q.task_done();continue
            prompt=PROMPT_TEMPLATE.format(text=text.replace('"',"'"))
            success=False;last_exception=None
            models_to_try=(model_primary,FALLBACK_MODEL) if model_primary!=FALLBACK_MODEL else (model_primary,)
            for attempt_model in models_to_try:
                backoff=INITIAL_BACKOFF
                for attempt in range(1,MAX_RETRIES+1):
                    if not self.internet_available:
                        self.log_msg(f"Row {row_idx+1}: internet down waiting.")
                        while not self.internet_available and not self.stop_event.is_set():time.sleep(1)
                        if self.stop_event.is_set():break
                    try:
                        resp=client.models.generate_content(model=attempt_model,contents=prompt)
                        if hasattr(resp, "text"):
                            translated = resp.text.strip()
                        else:
                            translated = resp.candidates[0].content.parts[0].text.strip()
                        translated=(translated or "").strip()
                        if not translated: raise RuntimeError("Empty response")
                        self._write_status(row_idx,translated,f"Success")
                        self.log_msg(f"Row {row_idx+1}: titles with {attempt_model}")
                        success=True;break
                    except Exception as e:
                        last_exception=e;msg=str(e).lower()
                        is_429=("429" in msg)or("resource exhausted" in msg)
                        is_transient=is_429 or("timeout" in msg)or("connection" in msg)or("temporar" in msg)or("503" in msg)or("500" in msg)
                        if is_transient and attempt<MAX_RETRIES:
                            wait=min(backoff,MAX_BACKOFF)+random.uniform(0,backoff*0.5)
                            self.log_msg(f"Row {row_idx+1}: transient error on {attempt_model} (attempt {attempt}):{e}, retry {wait:.1f}s")
                            time.sleep(wait);backoff=min(backoff*BACKOFF_MULTIPLIER,MAX_BACKOFF);continue
                        else:
                            self.log_msg(f"Row {row_idx+1}: model {attempt_model} error (no more retries):{e}")
                            break
                if success:break
            if not success:
                self._write_status(row_idx,"",f"Error:{repr(last_exception)}")
                self.log_msg(f"Row {row_idx+1}: failed all models: {last_exception}")
            time.sleep(INTRA_MODEL_PAUSE)
            self._progress_increment();q.task_done()

    def _write_status(self,idx,translation,status):
        while self.df.shape[1]<=9: self.df[self.df.shape[1]]=""
        self.df.iat[idx,8]=translation;self.df.iat[idx,9]=status
        self._save_progress_atomic()
    def _save_progress_atomic(self):
        with self.save_lock:
            tmp_path=self.output_path.replace(".xlsx","_tmp.xlsx")
            tries=0
            while tries<5:
                try:
                    self.df.to_excel(tmp_path,index=False,header=False,engine="openpyxl")
                    os.replace(tmp_path,self.output_path)
                    break
                except Exception as e:
                    tries+=1;self.log_msg(f"Auto-save attempt {tries} failed: {e}");time.sleep(1+tries)
            else:self.log_msg("Failed to auto-save after multiple attempts.")

    def _progress_increment(self): self.root.after(0,lambda:self._inc_progress_ui())
    def _inc_progress_ui(self): self.progress["value"]+=1
    def _auto_save_loop(self):
        while not self.stop_event.is_set():
            time.sleep(15)
            try:self._save_progress_atomic()
            except Exception as e:self.log_msg(f"Periodic save failed: {e}")
    def _monitor_done(self):
        for q in self.queues:q.join()
        self.stop_event.set();self._save_progress_atomic();self.set_status("Done")
        self.log_msg("All work complete. Output saved to: "+self.output_path)
        try:messagebox.showinfo("Done","Processing complete.\nSaved: "+self.output_path)
        except:pass

def main():
    root=tk.Tk();app=TranslatorApp(root);root.mainloop()
if __name__=="__main__":main()
