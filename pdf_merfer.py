import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctxt
from pypdf import PdfWriter
import os
import html
import win32com.client

# PDF生成用のライブラリ
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import CIDFont

# --- デザインの基本設定 ---
ctxt.set_appearance_mode("System")
ctxt.set_default_color_theme("blue")

class PDFMergerApp(ctxt.CTk):
    def __init__(self):
        super().__init__()
        self.title("PDF & Document Merger")
        self.geometry("600x500")  # ★エラーの原因だったタイポを修正しました

        self.filepaths = []
        self.create_widgets()

    def create_widgets(self):
        label = ctxt.CTkLabel(
            self, 
            text="結合したいファイル(PDF / TXT / Word / パワポ)を追加してください", 
            font=("Segoe UI", 13)
        )
        label.pack(pady=15)

        self.listbox = tk.Listbox(
            self, 
            selectmode=tk.SINGLE, 
            width=60,
            font=("Segoe UI", 11),
            bg="#2b2b2b" if ctxt.get_appearance_mode() == "Dark" else "#f0f0f0",
            fg="#ffffff" if ctxt.get_appearance_mode() == "Dark" else "#000000",
            selectbackground="#1f6aa5",
            selectforeground="white",
            borderwidth=0,
            highlightthickness=1,
            highlightcolor="#1f6aa5"
        )
        self.listbox.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)

        button_frame = ctxt.CTkFrame(self, fg_color="transparent")
        button_frame.pack(pady=10)

        add_btn = ctxt.CTkButton(
            button_frame, 
            text="ファイルを追加", 
            command=self.add_files,
            font=("Segoe UI", 12, "bold")
        )
        add_btn.grid(row=0, column=0, padx=10)

        remove_btn = ctxt.CTkButton(
            button_frame, 
            text="選択を削除", 
            command=self.remove_file,
            fg_color="#707070",
            hover_color="#555555",
            font=("Segoe UI", 12)
        )
        remove_btn.grid(row=0, column=1, padx=10)

        clear_btn = ctxt.CTkButton(
            button_frame, 
            text="すべてクリア", 
            command=self.clear_files,
            fg_color="transparent",
            border_width=2,
            text_color=("#000000", "#ffffff"),
            hover_color=("#e0e0e0", "#333333"),
            font=("Segoe UI", 12)
        )
        clear_btn.grid(row=0, column=2, padx=10)

        merge_btn = ctxt.CTkButton(
            self, 
            text="まとめてPDFに結合して保存", 
            command=self.merge_pdfs, 
            fg_color="#228b22", 
            hover_color="#006400",
            font=("Segoe UI", 14, "bold"),
            height=45
        )
        merge_btn.pack(pady=20, fill=tk.X, padx=60)

    def convert_text_to_pdf(self, txt_path, pdf_path):
        """テキストファイルを日本語対応のPDFに変換する関数"""
        pdfmetrics.registerFont(CIDFont('HeiseiKakuGo-W5'))
        margin = 56.7
        doc = SimpleDocTemplate(pdf_path, pagesize=A4, leftMargin=margin, rightMargin=margin, topMargin=margin, bottomMargin=margin)
        story = []
        
        style = ParagraphStyle(
            name='TxtStyle',
            fontName='HeiseiKakuGo-W5',
            fontSize=10,
            leading=16
        )
        
        with open(txt_path, 'r', encoding='utf-8', errors='ignore') as f:
            for line in f:
                line = line.rstrip('\r\n')
                if not line:
                    story.append(Spacer(1, 10))
                else:
                    escaped_line = html.escape(line)
                    story.append(Paragraph(escaped_line, style))
                    
        doc.build(story)

    def convert_docx_to_pdf(self, docx_path, pdf_path):
        """Wordファイルを裏でPDFに変換する関数"""
        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)
        
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(abs_docx)
            doc.SaveAs(abs_pdf, FileFormat=17)  # 17 = PDFフォーマット
            doc.Close()
        finally:
            word.Quit()

    def convert_pptx_to_pdf(self, pptx_path, pdf_path):
        """PowerPointファイルを裏でPDFに変換する関数"""
        abs_pptx = os.path.abspath(pptx_path)
        abs_pdf = os.path.abspath(pdf_path)
        
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        try:
            pres = powerpoint.Presentations.Open(abs_pptx, WithWindow=0)
            pres.SaveAs(abs_pdf, FileFormat=32)  # 32 = PDFフォーマット
            pres.Close()
        finally:
            powerpoint.Quit()

    def add_files(self):
        files = filedialog.askopenfilenames(
            title="ファイルを選択",
            filetypes=[
                ("対象ファイル", "*.pdf;*.txt;*.docx;*.pptx"),
                ("PDF Files", "*.pdf"),
                ("Text Files", "*.txt"),
                ("Word Files", "*.docx"),
                ("PowerPoint Files", "*.pptx")
            ]
        )
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            
            if ext == '.txt':
                pdf_path = os.path.splitext(f)[0] + "_txt_converted.pdf"
                try:
                    self.convert_text_to_pdf(f, pdf_path)
                    f = pdf_path  
                except Exception as e:
                    messagebox.showerror("変換エラー", f"テキストのPDF変換に失敗しました:\n{os.path.basename(f)}\n{str(e)}")
                    continue
            
            elif ext == '.docx':
                pdf_path = os.path.splitext(f)[0] + "_docx_converted.pdf"
                try:
                    self.convert_docx_to_pdf(f, pdf_path)
                    f = pdf_path
                except Exception as e:
                    messagebox.showerror("変換エラー", f"WordのPDF変換に失敗しました:\n{os.path.basename(f)}\n※Officeがインストールされているか確認してください。\n{str(e)}")
                    continue
            
            elif ext == '.pptx':
                pdf_path = os.path.splitext(f)[0] + "_pptx_converted.pdf"
                try:
                    self.convert_pptx_to_pdf(f, pdf_path)
                    f = pdf_path
                except Exception as e:
                    messagebox.showerror("変換エラー", f"パワポのPDF変換に失敗しました:\n{os.path.basename(f)}\n※Officeがインストールされているか確認してください。\n{str(e)}")
                    continue
            
            if f not in self.filepaths:
                self.filepaths.append(f)
                filename = os.path.basename(f)
                self.listbox.insert(tk.END, filename)

    def remove_file(self):
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("警告", "削除するファイルを選択してください。")
            return
        index = selected_indices[0]
        self.listbox.delete(index)
        self.filepaths.pop(index)

    def clear_files(self):
        self.listbox.delete(0, tk.END)
        self.filepaths.clear()

    def merge_pdfs(self):
        if len(self.filepaths) < 2:
            messagebox.showwarning("警告", "結合するには2つ以上のファイルが必要です。")
            return

        save_path = filedialog.asksaveasfilename(
            title="保存先を選択",
            defaultextension=".pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not save_path:
            return

        merger = PdfWriter()
        for pdf_path in self.filepaths:
            try:
                merger.append(pdf_path)
            except Exception as e:
                filename = os.path.basename(pdf_path)
                messagebox.showerror("エラー", f"ファイルの読み込みに失敗しました:\n{filename}\n\n{str(e)}")
                merger.close()
                return

        try:
            merger.write(save_path)
            merger.close()
            messagebox.showinfo("成功", f"結合が完了しました！\n保存先: {save_path}")
        except Exception as e:
            messagebox.showerror("エラー", f"保存中にエラーが発生しました:\n{str(e)}")

if __name__ == "__main__":
    app = PDFMergerApp()
    app.mainloop()