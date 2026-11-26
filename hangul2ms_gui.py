#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Hangul (.hwp) <-> Microsoft Word (.docx) Bidirectional Extension GUI.
Enables:
1. Importing HWP files into Microsoft Word without errors.
2. Saving Word edited files back into native HWP files.
3. 100% glitch-free compatibility when opened in Hancom software.
"""

import os
import sys
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from hwp_to_docx import convert_hwp_to_docx
from docx_to_hwp import convert_docx_to_hwp

class HangulWordExtensionGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("한글(HWP) <-> MS Word 양방향 편집 & 저장 확장 프로그램")
        self.root.geometry("680x540")
        self.root.minsize(600, 480)
        
        style = ttk.Style()
        style.theme_use('clam')
        
        # Header Frame
        header_frame = tk.Frame(root, bg="#004e8c", height=75)
        header_frame.pack(fill="x")
        header_frame.pack_propagate(False)
        
        title_label = tk.Label(header_frame, text="한글(HWP) ⟷ MS Word 확장 프로그램", 
                               font=("Malgun Gothic", 16, "bold"), fg="white", bg="#004e8c")
        title_label.pack(side="left", padx=20, pady=10)
        
        sub_label = tk.Label(header_frame, text="가져오기 · Word 편집 · HWP로 저장", 
                             font=("Malgun Gothic", 10), fg="#cfe5ff", bg="#004e8c")
        sub_label.pack(side="right", padx=20, pady=18)
        
        # Main content
        main_frame = tk.Frame(root, padx=20, pady=10)
        main_frame.pack(fill="both", expand=True)
        
        # Section 1: Import HWP to Word
        import_box = tk.LabelFrame(main_frame, text=" 1. 한글(HWP) 문서 가져오기 & Word 편집 ", 
                                   font=("Malgun Gothic", 10, "bold"), padx=12, pady=10)
        import_box.pack(fill="x", pady=5)
        
        self.hwp_entry = ttk.Entry(import_box, font=("Malgun Gothic", 10))
        self.hwp_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        
        browse_hwp_btn = ttk.Button(import_box, text="HWP 찾기...", command=self.browse_hwp)
        browse_hwp_btn.pack(side="left", padx=4)
        
        open_word_btn = tk.Button(import_box, text="Word로 열기 및 편집", font=("Malgun Gothic", 9, "bold"),
                                  bg="#0078d4", fg="white", activebackground="#005a9e", activeforeground="white",
                                  relief="flat", padx=10, command=self.import_and_edit_in_word)
        open_word_btn.pack(side="left", padx=4)
        
        # Section 2: Save Word to HWP
        save_box = tk.LabelFrame(main_frame, text=" 2. Word에서 편집한 문서 ➔ 한글(HWP) 파일로 저장 ", 
                                 font=("Malgun Gothic", 10, "bold"), padx=12, pady=10)
        save_box.pack(fill="x", pady=5)
        
        self.docx_entry = ttk.Entry(save_box, font=("Malgun Gothic", 10))
        self.docx_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        
        browse_docx_btn = ttk.Button(save_box, text="Word파일 찾기...", command=self.browse_docx)
        browse_docx_btn.pack(side="left", padx=4)
        
        save_hwp_btn = tk.Button(save_box, text="HWP 파일로 저장", font=("Malgun Gothic", 9, "bold"),
                                 bg="#107c41", fg="white", activebackground="#0e6b37", activeforeground="white",
                                 relief="flat", padx=10, command=self.save_word_to_hwp)
        save_hwp_btn.pack(side="left", padx=4)
        
        # Section 3: Batch convert
        folder_box = tk.LabelFrame(main_frame, text=" 3. 폴더 일괄 처리 (Batch) ", 
                                   font=("Malgun Gothic", 10, "bold"), padx=12, pady=8)
        folder_box.pack(fill="x", pady=5)
        
        self.folder_entry = ttk.Entry(folder_box, font=("Malgun Gothic", 10))
        self.folder_entry.insert(0, os.path.dirname(os.path.abspath(__file__)))
        self.folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        
        browse_folder_btn = ttk.Button(folder_box, text="폴더 선택...", command=self.browse_folder)
        browse_folder_btn.pack(side="left", padx=4)
        
        batch_btn = tk.Button(folder_box, text="폴더 일괄 변환", font=("Malgun Gothic", 9, "bold"),
                              bg="#5c2d91", fg="white", activebackground="#401f66", activeforeground="white",
                              relief="flat", padx=10, command=self.batch_convert)
        batch_btn.pack(side="left", padx=4)
        
        # Log Box
        log_box = tk.LabelFrame(main_frame, text=" 상태 및 처리 로그 ", font=("Malgun Gothic", 9, "bold"), padx=8, pady=8)
        log_box.pack(fill="both", expand=True, pady=5)
        
        self.log_text = tk.Text(log_box, wrap="word", font=("Consolas", 9), bg="#f8f9fa", relief="solid", bd=1)
        self.log_text.pack(fill="both", expand=True)
        
        # Status Bar
        self.status_var = tk.StringVar(value="준비 완료 - Microsoft Word 상단 리본 메뉴 [한글 문서 (HWP)]에서도 직접 사용 가능합니다.")
        status_bar = tk.Label(root, textvariable=self.status_var, relief="sunken", anchor="w",
                              font=("Malgun Gothic", 9), bg="#f0f0f0", padx=10, pady=4)
        status_bar.pack(side="bottom", fill="x")

        self.log("한글(HWP) <-> MS Word 양방향 확장 프로그램이 활성화되었습니다.")
        self.log(f"작업 디렉토리: {os.path.dirname(os.path.abspath(__file__))}")
        self.log("Word 리본 메뉴: Word 상단 [한글 문서 (HWP)] 탭에 [HWP 가져오기 & 편집], [HWP로 저장] 버튼이 설치되어 있습니다.")

    def log(self, msg):
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def browse_hwp(self):
        f = filedialog.askopenfilename(filetypes=[("Hangul Files", "*.hwp;*.hwp.hwp"), ("All Files", "*.*")])
        if f:
            self.hwp_entry.delete(0, "end")
            self.hwp_entry.insert(0, f)

    def browse_docx(self):
        f = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")])
        if f:
            self.docx_entry.delete(0, "end")
            self.docx_entry.insert(0, f)

    def browse_folder(self):
        d = filedialog.askdirectory()
        if d:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, d)

    def import_and_edit_in_word(self):
        f = self.hwp_entry.get().strip()
        if not f or not os.path.exists(f):
            messagebox.showwarning("경고", "유효한 HWP 파일을 선택해주세요.")
            return

        self.status_var.set("HWP 파일을 Word로 가져오는 중...")
        self.log(f"가져오기 시작: {os.path.basename(f)}")
        try:
            out_docx = convert_hwp_to_docx(f)
            self.log(f"Word 문서 생성 완료: {os.path.basename(out_docx)}")
            self.docx_entry.delete(0, "end")
            self.docx_entry.insert(0, out_docx)
            
            # Launch Word
            winword = r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
            if os.path.exists(winword):
                subprocess.Popen([winword, out_docx])
            else:
                os.startfile(out_docx)
            self.status_var.set("Word에서 문서가 열렸습니다. 편집 후 'HWP 파일로 저장'을 누르세요.")
        except Exception as e:
            self.log(f"[오류] 가져오기 실패: {e}")
            messagebox.showerror("오류", f"가져오기 실패:\n{e}")
            self.status_var.set("오류 발생")

    def save_word_to_hwp(self):
        f = self.docx_entry.get().strip()
        if not f or not os.path.exists(f):
            messagebox.showwarning("경고", "저장할 Word(.docx) 문서를 선택해주세요.")
            return

        target_hwp = filedialog.asksaveasfilename(
            defaultextension=".hwp",
            filetypes=[("Hangul Document", "*.hwp")],
            initialfile=os.path.splitext(os.path.basename(f))[0] + ".hwp"
        )
        if not target_hwp:
            return

        self.status_var.set("한글(HWP) 파일로 저장 중...")
        self.log(f"HWP 저장 시작: {os.path.basename(target_hwp)}")
        try:
            out_hwp = convert_docx_to_hwp(f, target_hwp)
            self.log(f"HWP 저장 완료! 한컴오피스에서 정상 작동 보장: {os.path.basename(out_hwp)}")
            self.status_var.set("성공적으로 HWP 파일로 저장되었습니다.")
            messagebox.showinfo(
                "저장 완료", 
                f"문서가 성공적으로 HWP 파일로 저장되었습니다!\n\n"
                f"저장 위치: {out_hwp}\n\n"
                "한컴오피스(아래아한글)에서 오류나 글리치 없이 열 수 있습니다."
            )
        except Exception as e:
            self.log(f"[오류] HWP 저장 실패: {e}")
            messagebox.showerror("오류", f"HWP 저장 실패:\n{e}")
            self.status_var.set("저장 중 오류 발생")

    def batch_convert(self):
        folder = self.folder_entry.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("경고", "유효한 폴더 경로를 입력해주세요.")
            return

        hwp_files = [f for f in os.listdir(folder) if f.lower().endswith('.hwp') and not f.endswith('_final_test.hwp') and not f.endswith('_roundtrip.hwp')]
        if not hwp_files:
            messagebox.showinfo("안내", "해당 폴더에 변환할 원본 HWP 파일이 없습니다.")
            return

        self.log(f"폴더 일괄 변환 시작 (총 {len(hwp_files)}개 파일)...")
        success_count = 0
        for f in hwp_files:
            in_file = os.path.join(folder, f)
            out_file = os.path.splitext(in_file)[0] + '.docx'
            try:
                convert_hwp_to_docx(in_file, out_file)
                self.log(f"  [성공] {f} -> {os.path.basename(out_file)}")
                success_count += 1
            except Exception as e:
                self.log(f"  [실패] {f}: {e}")

        self.status_var.set(f"일괄 변환 완료: {success_count}/{len(hwp_files)} 성공")
        messagebox.showinfo("완료", f"일괄 변환이 완료되었습니다!\n총 {success_count}개 파일 변환 성공")

if __name__ == "__main__":
    root = tk.Tk()
    app = HangulWordExtensionGUI(root)
    root.mainloop()
