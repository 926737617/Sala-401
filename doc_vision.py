# Doc Vision - Detecção de adulteração em documentos PDF
# Requisitos: pip install customtkinter opencv-python numpy pillow pytesseract difflib reportlab pdf2image PyMuPDF python-docx

import customtkinter as ctk
from tkinter import filedialog, messagebox
import cv2
import numpy as np
from PIL import Image, ImageTk
import pytesseract
import difflib
import os
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
import threading
import fitz  # PyMuPDF
from pdf2image import convert_from_path
from docx import Document
import tempfile

class DocVisionApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Doc Vision - Detecção de Adulteração em Documentos")
        self.geometry("1400x900")
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # Variáveis para documentos
        self.original_img = None
        self.suspect_img = None
        self.aligned_suspect = None
        self.diff_img = None
        self.report_data = {}
        self.highlighted_img = None
        self.original_path = ""
        self.suspect_path = ""
        self.temp_files = []

        self.setup_ui()

    def setup_ui(self):
        # Frame principal superior com título
        self.header_frame = ctk.CTkFrame(self, height=80, corner_radius=0)
        self.header_frame.pack(fill="x", padx=0, pady=0)
        
        title_label = ctk.CTkLabel(
            self.header_frame, 
            text="🔍 Doc Vision - Detecção de Adulteração",
            font=ctk.CTkFont(size=28, weight="bold")
        )
        title_label.pack(pady=20)

        # Container principal
        self.main_container = ctk.CTkFrame(self)
        self.main_container.pack(fill="both", expand=True, padx=10, pady=10)

        # Frame esquerdo para controles
        self.left_frame = ctk.CTkFrame(self.main_container, width=300)
        self.left_frame.pack(side="left", fill="y", padx=(0, 10), pady=0)
        self.left_frame.pack_propagate(False)

        # Seção de Upload
        upload_section = ctk.CTkLabel(
            self.left_frame, 
            text="📁 Upload de Documentos",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        upload_section.pack(pady=(20, 10), padx=10)

        # Botão Original com status
        self.upload_original_btn = ctk.CTkButton(
            self.left_frame, 
            text="📄 Documento 1",
            command=self.upload_original,
            height=40,
            font=ctk.CTkFont(size=14)
        )
        self.upload_original_btn.pack(pady=10, padx=20, fill="x")

        self.original_status = ctk.CTkLabel(
            self.left_frame,
            text="⚪ Não carregado",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        self.original_status.pack(pady=(0, 10))

        # Botão Suspeito com status
        self.upload_suspect_btn = ctk.CTkButton(
            self.left_frame,
            text="📄 Documento 2",
            command=self.upload_suspect,
            height=40,
            font=ctk.CTkFont(size=14)
        )
        self.upload_suspect_btn.pack(pady=10, padx=20, fill="x")

        self.suspect_status = ctk.CTkLabel(
            self.left_frame,
            text="⚪ Não carregado",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        self.suspect_status.pack(pady=(0, 20))

        # Separador
        separator = ctk.CTkFrame(self.left_frame, height=2, fg_color="gray30")
        separator.pack(fill="x", padx=20, pady=10)

        # Seção de Análise
        analysis_section = ctk.CTkLabel(
            self.left_frame,
            text="🔬 Análise",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        analysis_section.pack(pady=(10, 10), padx=10)

        # Barra de progresso
        self.progress_bar = ctk.CTkProgressBar(self.left_frame)
        self.progress_bar.pack(pady=10, padx=20, fill="x")
        self.progress_bar.set(0)

        self.progress_label = ctk.CTkLabel(
            self.left_frame,
            text="Aguardando análise...",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        self.progress_label.pack(pady=(0, 10))

        # Botão Analisar
        self.analyze_btn = ctk.CTkButton(
            self.left_frame,
            text="🔍 Iniciar Análise",
            command=self.analyze,
            height=45,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#1f6aa5",
            hover_color="#144870"
        )
        self.analyze_btn.pack(pady=10, padx=20, fill="x")

        # Botão Exportar
        self.export_btn = ctk.CTkButton(
            self.left_frame,
            text="📥 Exportar Relatório PDF",
            command=self.export_pdf,
            height=40,
            font=ctk.CTkFont(size=14),
            fg_color="#2d7a2d",
            hover_color="#1f5c1f",
            state="disabled"
        )
        self.export_btn.pack(pady=10, padx=20, fill="x")

        # Botão Limpar
        self.clear_btn = ctk.CTkButton(
            self.left_frame,
            text="🗑️ Limpar Tudo",
            command=self.clear_all,
            height=35,
            font=ctk.CTkFont(size=13),
            fg_color="gray30",
            hover_color="gray20"
        )
        self.clear_btn.pack(pady=(20, 10), padx=20, fill="x")

        # Frame direito para visualização
        self.right_frame = ctk.CTkFrame(self.main_container)
        self.right_frame.pack(side="right", fill="both", expand=True)

        # Notebook para abas
        self.tabview = ctk.CTkTabview(self.right_frame)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=10)

        # Aba de Visualização
        self.tabview.add("Visualização")
        images_frame = self.tabview.tab("Visualização")

        # Grid de imagens
        self.images_container = ctk.CTkFrame(images_frame)
        self.images_container.pack(fill="both", expand=True, padx=5, pady=5)

        # Labels para as três imagens
        self.original_label = ctk.CTkLabel(
            self.images_container,
            text="Documento 1\n(Aguardando upload)",
            font=ctk.CTkFont(size=12),
            fg_color="gray20",
            corner_radius=10
        )
        self.original_label.grid(row=0, column=0, padx=5, pady=5, sticky="nsew")

        self.suspect_label = ctk.CTkLabel(
            self.images_container,
            text="Documento 2\n(Aguardando upload)",
            font=ctk.CTkFont(size=12),
            fg_color="gray20",
            corner_radius=10
        )
        self.suspect_label.grid(row=0, column=1, padx=5, pady=5, sticky="nsew")

        self.diff_label = ctk.CTkLabel(
            self.images_container,
            text="Diferenças Detectadas\n(Aguardando análise)",
            font=ctk.CTkFont(size=12),
            fg_color="gray20",
            corner_radius=10
        )
        self.diff_label.grid(row=0, column=2, padx=5, pady=5, sticky="nsew")

        # Configurar grid
        self.images_container.grid_columnconfigure(0, weight=1)
        self.images_container.grid_columnconfigure(1, weight=1)
        self.images_container.grid_columnconfigure(2, weight=1)
        self.images_container.grid_rowconfigure(0, weight=1)

        # Aba de Relatório Visual
        self.tabview.add("Relatório")
        self.report_frame = self.tabview.tab("Relatório")
        
        # Criar frame scrollável para o relatório
        self.report_scroll = ctk.CTkScrollableFrame(self.report_frame)
        self.report_scroll.pack(fill="both", expand=True, padx=10, pady=10)

    def convert_document_to_image(self, file_path):
        """Converte PDF ou DOCX para imagem"""
        try:
            ext = os.path.splitext(file_path)[1].lower()
            
            if ext == '.pdf':
                # Converter PDF para imagem usando PyMuPDF (mais rápido)
                doc = fitz.open(file_path)
                page = doc[0]  # Primeira página
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))  # 2x zoom para melhor qualidade
                img_data = pix.tobytes("png")
                
                # Converter para numpy array
                nparr = np.frombuffer(img_data, np.uint8)
                img = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
                doc.close()
                return img
                
            elif ext == '.docx':
                # Para DOCX, precisamos converter para PDF primeiro
                from docx2pdf import convert
                temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
                temp_pdf.close()
                self.temp_files.append(temp_pdf.name)
                
                convert(file_path, temp_pdf.name)
                return self.convert_document_to_image(temp_pdf.name)
                
            elif ext in ['.txt', '.rtf']:
                # Para arquivos de texto, criar uma imagem com o texto
                with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                    text = f.read()
                
                # Criar imagem branca
                img = np.ones((1200, 850, 3), dtype=np.uint8) * 255
                
                # Adicionar texto linha por linha
                y_pos = 50
                for line in text.split('\n')[:40]:  # Primeiras 40 linhas
                    cv2.putText(img, line[:100], (50, y_pos), 
                               cv2.FONT_HERSHEY_SIMPLEX, 0.5, (0, 0, 0), 1)
                    y_pos += 25
                
                return img
            else:
                raise ValueError(f"Formato não suportado: {ext}")
                
        except Exception as e:
            raise Exception(f"Erro ao converter documento: {str(e)}")

    def upload_original(self):
        path = filedialog.askopenfilename(
            title="Selecione o documento 1",
            filetypes=[
                ("Documentos", "*.pdf *.docx *.txt *.rtf"),
                ("PDF", "*.pdf"),
                ("Word", "*.docx"),
                ("Texto", "*.txt *.rtf")
            ]
        )
        if path:
            try:
                self.update_progress(0.1, "Convertendo documento 1...")
                self.original_img = self.convert_document_to_image(path)
                if self.original_img is None:
                    raise ValueError("Não foi possível converter o documento")
                self.original_path = path
                self.display_image(self.original_img, self.original_label, "Documento 1")
                self.original_status.configure(text="✅ Carregado", text_color="green")
                self.update_progress(0, "Aguardando análise...")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao carregar documento: {str(e)}")

    def upload_suspect(self):
        path = filedialog.askopenfilename(
            title="Selecione o documento 2",
            filetypes=[
                ("Documentos", "*.pdf *.docx *.txt *.rtf"),
                ("PDF", "*.pdf"),
                ("Word", "*.docx"),
                ("Texto", "*.txt *.rtf")
            ]
        )
        if path:
            try:
                self.update_progress(0.1, "Convertendo documento 2...")
                self.suspect_img = self.convert_document_to_image(path)
                if self.suspect_img is None:
                    raise ValueError("Não foi possível converter o documento")
                self.suspect_path = path
                self.display_image(self.suspect_img, self.suspect_label, "Documento 2")
                self.suspect_status.configure(text="✅ Carregado", text_color="green")
                self.update_progress(0, "Aguardando análise...")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao carregar documento: {str(e)}")

    def display_image(self, img, label, title):
        if img is not None:
            img_rgb = cv2.cvtColor(img, cv2.COLOR_BGR2RGB)
            pil_img = Image.fromarray(img_rgb)
            
            # Redimensionar mantendo aspect ratio
            max_width, max_height = 400, 500
            pil_img.thumbnail((max_width, max_height), Image.Resampling.LANCZOS)
            
            ctk_img = ctk.CTkImage(
                light_image=pil_img,
                dark_image=pil_img,
                size=pil_img.size
            )
            label.configure(image=ctk_img, text=title, compound="top")
            label.image = ctk_img

    def align_images(self, image, template):
        """Alinha a imagem suspeita com o template original usando ORB"""
        try:
            imageGray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
            templateGray = cv2.cvtColor(template, cv2.COLOR_BGR2GRAY)
            
            orb = cv2.ORB_create(1000)
            kpsA, descsA = orb.detectAndCompute(imageGray, None)
            kpsB, descsB = orb.detectAndCompute(templateGray, None)
            
            if descsA is None or descsB is None:
                return cv2.resize(image, (template.shape[1], template.shape[0]))
            
            matcher = cv2.DescriptorMatcher_create(cv2.DESCRIPTOR_MATCHER_BRUTEFORCE_HAMMING)
            matches = matcher.match(descsA, descsB, None)
            matches = sorted(matches, key=lambda x: x.distance)
            
            keep = max(int(len(matches) * 0.15), 10)
            matches = matches[:keep]
            
            if len(matches) < 4:
                return cv2.resize(image, (template.shape[1], template.shape[0]))
            
            ptsA = np.zeros((len(matches), 2), dtype="float")
            ptsB = np.zeros((len(matches), 2), dtype="float")
            
            for (i, m) in enumerate(matches):
                ptsA[i] = kpsA[m.queryIdx].pt
                ptsB[i] = kpsB[m.trainIdx].pt
            
            (H, mask) = cv2.findHomography(ptsA, ptsB, method=cv2.RANSAC)
            (h, w) = template.shape[:2]
            aligned = cv2.warpPerspective(image, H, (w, h))
            return aligned
        except Exception as e:
            return cv2.resize(image, (template.shape[1], template.shape[0]))

    def analyze(self):
        if self.original_img is None or self.suspect_img is None:
            messagebox.showwarning("Atenção", "Por favor, carregue ambos os documentos antes de analisar.")
            return

        # Executar análise em thread separada
        self.analyze_btn.configure(state="disabled", text="⏳ Analisando...")
        self.progress_label.configure(text="Iniciando análise...")
        
        thread = threading.Thread(target=self._perform_analysis)
        thread.daemon = True
        thread.start()

    def _perform_analysis(self):
        try:
            # Etapa 1: Alinhamento
            self.update_progress(0.1, "Alinhando documentos...")
            self.aligned_suspect = self.align_images(self.suspect_img, self.original_img)

            # Etapa 2: Análise de resolução
            self.update_progress(0.2, "Analisando resolução...")
            res_original = self.original_img.shape
            res_suspect = self.suspect_img.shape
            resolution_match = res_original == res_suspect

            # Etapa 3: Análise de bordas
            self.update_progress(0.3, "Analisando bordas...")
            edges_original = cv2.Canny(cv2.cvtColor(self.original_img, cv2.COLOR_BGR2GRAY), 100, 200)
            edges_suspect = cv2.Canny(cv2.cvtColor(self.aligned_suspect, cv2.COLOR_BGR2GRAY), 100, 200)
            
            contours_orig, _ = cv2.findContours(edges_original, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            contours_susp, _ = cv2.findContours(edges_suspect, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            
            border_similarity = 0
            if len(contours_orig) > 0 and len(contours_susp) > 0:
                border_similarity = cv2.matchShapes(contours_orig[0], contours_susp[0], cv2.CONTOURS_MATCH_I1, 0)

            # Etapa 4: Análise de texturas
            self.update_progress(0.4, "Analisando texturas...")
            hist_original = cv2.calcHist([self.original_img], [0, 1, 2], None, [8, 8, 8], [0, 256, 0, 256, 0, 256])
            hist_suspect = cv2.calcHist([self.aligned_suspect], [0, 1, 2], None, [8, 8, 8], [0, 256, 0, 256, 0, 256])
            cv2.normalize(hist_original, hist_original)
            cv2.normalize(hist_suspect, hist_suspect)
            texture_similarity = cv2.compareHist(hist_original, hist_suspect, cv2.HISTCMP_CORREL)

            # Etapa 5: Detecção de diferenças visuais
            self.update_progress(0.6, "Detectando alterações visuais...")
            diff = cv2.absdiff(self.original_img, self.aligned_suspect)
            gray_diff = cv2.cvtColor(diff, cv2.COLOR_BGR2GRAY)
            _, thresh = cv2.threshold(gray_diff, 30, 255, cv2.THRESH_BINARY)
            
            kernel = np.ones((5, 5), np.uint8)
            thresh = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, kernel)
            thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, kernel)
            
            self.diff_img = cv2.cvtColor(thresh, cv2.COLOR_GRAY2BGR)
            self.highlighted_img = self.aligned_suspect.copy()
            
            contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            alterations_count = 0
            total_altered_area = 0
            
            for cnt in contours:
                area = cv2.contourArea(cnt)
                if area > 100:
                    alterations_count += 1
                    total_altered_area += area
                    cv2.drawContours(self.highlighted_img, [cnt], -1, (0, 0, 255), 3)
                    x, y, w, h = cv2.boundingRect(cnt)
                    cv2.rectangle(self.highlighted_img, (x-5, y-5), (x+w+5, y+h+5), (255, 0, 0), 2)

            # Etapa 6: Análise de texto com OCR
            self.update_progress(0.8, "Analisando texto (OCR)...")
            try:
                text_original = pytesseract.image_to_string(self.original_img, lang='por')
                text_suspect = pytesseract.image_to_string(self.aligned_suspect, lang='por')
                
                diff_lines = list(difflib.unified_diff(
                    text_original.splitlines(),
                    text_suspect.splitlines(),
                    lineterm='',
                    n=0
                ))
                
                text_changes = len([line for line in diff_lines if line.startswith('+') or line.startswith('-')])
                text_match_ratio = difflib.SequenceMatcher(None, text_original, text_suspect).ratio()
            except Exception as e:
                text_changes = -1
                text_match_ratio = 0
                diff_lines = [f"Erro no OCR: {str(e)}"]

            # Etapa 7: Compilar resultados
            self.update_progress(0.9, "Compilando relatório...")
            self.report_data = {
                'timestamp': datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                'original_file': os.path.basename(self.original_path),
                'suspect_file': os.path.basename(self.suspect_path),
                'resolution_original': f"{res_original[1]}x{res_original[0]}",
                'resolution_suspect': f"{res_suspect[1]}x{res_suspect[0]}",
                'resolution_match': resolution_match,
                'border_similarity': border_similarity,
                'texture_similarity': texture_similarity,
                'alterations_count': alterations_count,
                'altered_area': total_altered_area,
                'text_match_ratio': text_match_ratio,
                'text_changes': text_changes,
                'diff_lines': diff_lines[:50]
            }

            # Atualizar UI
            self.after(0, self._update_ui_after_analysis)

        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Erro", f"Erro durante análise: {str(e)}"))
            self.after(0, lambda: self.analyze_btn.configure(state="normal", text="🔍 Iniciar Análise"))

    def update_progress(self, value, text):
        self.after(0, lambda: self.progress_bar.set(value))
        self.after(0, lambda: self.progress_label.configure(text=text))

    def create_visual_report(self):
        """Cria um relatório visual na interface"""
        # Limpar relatório anterior
        for widget in self.report_scroll.winfo_children():
            widget.destroy()
        
        # Título
        title = ctk.CTkLabel(
            self.report_scroll,
            text="RELATÓRIO DE ANÁLISE DE ADULTERAÇÃO",
            font=ctk.CTkFont(size=24, weight="bold"),
            text_color="#1f6aa5"
        )
        title.pack(pady=(10, 20))
        
        # Informações gerais
        info_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray25")
        info_frame.pack(fill="x", padx=20, pady=10)
        
        ctk.CTkLabel(
            info_frame,
            text=f"📅 Data/Hora: {self.report_data['timestamp']}",
            font=ctk.CTkFont(size=13)
        ).pack(anchor="w", padx=20, pady=5)
        
        ctk.CTkLabel(
            info_frame,
            text=f"📄 Documento 1: {self.report_data['original_file']}",
            font=ctk.CTkFont(size=13)
        ).pack(anchor="w", padx=20, pady=5)
        
        ctk.CTkLabel(
            info_frame,
            text=f"📄 Documento 2: {self.report_data['suspect_file']}",
            font=ctk.CTkFont(size=13)
        ).pack(anchor="w", padx=20, pady=(5, 15))
        
        # Seção: Resolução
        self.add_section_header("📏 ANÁLISE DE RESOLUÇÃO")
        res_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        res_frame.pack(fill="x", padx=20, pady=10)
        
        self.add_metric_row(res_frame, "Resolução do documeto 1:", self.report_data['resolution_original'])
        self.add_metric_row(res_frame, "Resolução do documeto 2:", self.report_data['resolution_suspect'])
        
        res_status = '✅ Compatível' if self.report_data['resolution_match'] else '⚠️ Diferente'
        res_color = "green" if self.report_data['resolution_match'] else "orange"
        self.add_status_row(res_frame, "Status:", res_status, res_color)
        
        # Seção: Bordas
        self.add_section_header("🔲 ANÁLISE DE BORDAS E ESTRUTURA")
        border_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        border_frame.pack(fill="x", padx=20, pady=10)
        
        self.add_metric_row(border_frame, "Similaridade:", f"{self.report_data['border_similarity']:.4f}")
        
        if self.report_data['border_similarity'] < 0.1:
            border_status = '✅ Alta similaridade'
            border_color = "green"
        elif self.report_data['border_similarity'] < 0.5:
            border_status = '⚠️ Diferenças detectadas'
            border_color = "orange"
        else:
            border_status = '❌ Diferenças significativas'
            border_color = "red"
        
        self.add_status_row(border_frame, "Avaliação:", border_status, border_color)
        
        # Seção: Textura
        self.add_section_header("🎨 ANÁLISE DE TEXTURA E CORES")
        texture_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        texture_frame.pack(fill="x", padx=20, pady=10)
        
        self.add_metric_row(texture_frame, "Similaridade:", f"{self.report_data['texture_similarity']:.4f}")
        
        if self.report_data['texture_similarity'] > 0.95:
            texture_status = '✅ Texturas idênticas'
            texture_color = "green"
        elif self.report_data['texture_similarity'] > 0.85:
            texture_status = '⚠️ Pequenas diferenças'
            texture_color = "orange"
        else:
            texture_status = '❌ Diferenças significativas'
            texture_color = "red"
        
        self.add_status_row(texture_frame, "Avaliação:", texture_status, texture_color)
        
        # Seção: Alterações Visuais
        self.add_section_header("✂️ DETECÇÃO DE ALTERAÇÕES VISUAIS")
        alt_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        alt_frame.pack(fill="x", padx=20, pady=10)
        
        self.add_metric_row(alt_frame, "Regiões Alteradas:", str(self.report_data['alterations_count']))
        self.add_metric_row(alt_frame, "Área Total Alterada:", f"{self.report_data['altered_area']:.0f} pixels²")
        
        if self.report_data['alterations_count'] == 0:
            alt_status = '✅ Sem alterações detectadas'
            alt_color = "green"
        else:
            alt_status = f"⚠️ {self.report_data['alterations_count']} região(ões) alterada(s)"
            alt_color = "orange"
        
        self.add_status_row(alt_frame, "Avaliação:", alt_status, alt_color)
        
        # Seção: Texto OCR
        self.add_section_header("📝 ANÁLISE DE TEXTO (OCR)")
        text_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        text_frame.pack(fill="x", padx=20, pady=10)
        
        self.add_metric_row(text_frame, "Correspondência:", f"{self.report_data['text_match_ratio']:.2%}")
        
        if self.report_data['text_changes'] == -1:
            text_status = '⚠️ Erro na leitura OCR'
            text_color = "orange"
        elif self.report_data['text_changes'] == 0:
            text_status = '✅ Textos idênticos'
            text_color = "green"
        elif self.report_data['text_changes'] <= 3:
            text_status = f'⚠️ {self.report_data["text_changes"]} alteração(ões) detectada(s)'
            text_color = "orange"
        else:
            text_status = f'❌ {self.report_data["text_changes"]} alterações detectadas'
            text_color = "red"
        
        self.add_status_row(text_frame, "Avaliação:", text_status, text_color)
        
        # Mostrar diferenças de texto (se houver)
        if self.report_data['text_changes'] > 0 and self.report_data['diff_lines']:
            diff_label = ctk.CTkLabel(
                text_frame,
                text="Principais diferenças encontradas no texto:",
                font=ctk.CTkFont(size=13, weight="bold"),
                anchor="w"
            )
            diff_label.pack(anchor="w", padx=20, pady=(15, 5))
            
            diff_text = "\n".join(self.report_data['diff_lines'][:15])  # limita para não ficar gigante
            diff_box = ctk.CTkTextbox(
                text_frame,
                height=180,
                wrap="word",
                font=ctk.CTkFont(family="Consolas", size=12)
            )
            diff_box.pack(fill="x", padx=20, pady=(0, 10))
            diff_box.insert("0.0", diff_text)
            diff_box.configure(state="disabled")
        
        # Resumo final / Conclusão
        self.add_section_header("📊 CONCLUSÃO GERAL")
        conclusion_frame = ctk.CTkFrame(self.report_scroll, fg_color="gray20")
        conclusion_frame.pack(fill="x", padx=20, pady=10)
        
        score = 0
        if self.report_data['resolution_match']: score += 20
        if self.report_data['border_similarity'] < 0.2: score += 20
        if self.report_data['texture_similarity'] > 0.92: score += 20
        if self.report_data['alterations_count'] == 0: score += 25
        if self.report_data['text_changes'] <= 0: score += 15
        
        conclusion_text = f"Nível de confiança de autenticidade: {score}%"
        
        if score >= 90:
            conclusion = "✅ Documento com alta probabilidade de autenticidade"
            color = "green"
        elif score >= 70:
            conclusion = "⚠️ Algumas inconsistências detectadas – análise mais detalhada recomendada"
            color = "orange"
        else:
            conclusion = "❌ Fortes indícios de adulteração / manipulação"
            color = "red"
        
        ctk.CTkLabel(
            conclusion_frame,
            text=conclusion_text,
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color=color
        ).pack(pady=10)
        
        ctk.CTkLabel(
            conclusion_frame,
            text=conclusion,
            font=ctk.CTkFont(size=15),
            text_color=color
        ).pack(pady=5)
        
        # Botão de exportar relatório PDF agora habilitado
        self.after(0, lambda: self.export_btn.configure(state="normal"))
        
    def add_section_header(self, text):
        header = ctk.CTkLabel(
            self.report_scroll,
            text=text,
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="#1f6aa5"
        )
        header.pack(anchor="w", padx=20, pady=(20, 5))
    
    def add_metric_row(self, parent, label_text, value_text):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=20, pady=4)
        
        ctk.CTkLabel(row, text=label_text, width=180, anchor="w").pack(side="left")
        ctk.CTkLabel(row, text=value_text, font=ctk.CTkFont(weight="bold")).pack(side="left")
    
    def add_status_row(self, parent, label_text, status_text, color):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=20, pady=4)
        
        ctk.CTkLabel(row, text=label_text, width=180, anchor="w").pack(side="left")
        ctk.CTkLabel(row, text=status_text, text_color=color, font=ctk.CTkFont(weight="bold")).pack(side="left")
    
    def _update_ui_after_analysis(self):
        # Atualizar imagens
        if self.aligned_suspect is not None:
            self.display_image(self.aligned_suspect, self.suspect_label, "Documento Suspeito (alinhado)")
        
        if self.diff_img is not None:
            self.display_image(self.diff_img, self.diff_label, "Diferenças Detectadas")
        
        if self.highlighted_img is not None:
            # Podemos mostrar a versão destacada em outra aba ou substituir uma das imagens
            # Por enquanto mostramos na aba de diferenças
            highlighted_small = cv2.resize(self.highlighted_img, (0,0), fx=0.5, fy=0.5)
            self.display_image(highlighted_small, self.diff_label, "Alterações Destacadas")
        
        # Gerar relatório visual
        self.create_visual_report()
        
        # Restaurar botão
        self.analyze_btn.configure(state="normal", text="🔍 Iniciar Análise")
        self.progress_bar.set(1)
        self.progress_label.configure(text="Análise concluída!")
    
    def export_pdf(self):
        if not self.report_data:
            messagebox.showwarning("Atenção", "Nenhum relatório disponível para exportar.")
            return
            
        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            title="Salvar Relatório PDF"
        )
        
        if not file_path:
            return
            
        try:
            self.update_progress(0.5, "Gerando relatório PDF...")
            
            doc = SimpleDocTemplate(
                file_path,
                pagesize=A4,
                rightMargin=inch,
                leftMargin=inch,
                topMargin=inch,
                bottomMargin=inch
            )
            
            styles = getSampleStyleSheet()
            styles.add(ParagraphStyle(name='TitleBold', fontSize=18, leading=22, spaceAfter=12))
            styles.add(ParagraphStyle(name='SectionHeader', fontSize=14, leading=18, spaceBefore=18, spaceAfter=8, textColor=colors.darkblue))
            styles.add(ParagraphStyle(name='Metric', fontSize=11, spaceAfter=4))
            
            story = []
            
            # Cabeçalho
            story.append(Paragraph("RELATÓRIO DE ANÁLISE DE INTEGRIDADE DOCUMENTAL", styles['Title']))
            story.append(Paragraph(f"Gerado em: {self.report_data['timestamp']}", styles['Normal']))
            story.append(Spacer(1, 0.3*inch))
            
            # Arquivos analisados
            story.append(Paragraph("Documentos Analisados", styles['SectionHeader']))
            data = [
                ["Documento 1:", self.report_data['original_file']],
                ["Documento 2:", self.report_data['suspect_file']]
            ]
            table = Table(data, colWidths=[2.5*inch, 4*inch])
            table.setStyle(TableStyle([
                ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
                ('BACKGROUND', (0,0), (0,-1), colors.lightgrey),
                ('ALIGN', (0,0), (-1,-1), 'LEFT'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('FONTSIZE', (0,0), (-1,-1), 11),
            ]))
            story.append(table)
            story.append(Spacer(1, 0.4*inch))
            
            # Resumo das métricas principais
            story.append(Paragraph("Resultados Principais", styles['SectionHeader']))
            
            metrics = [
                ["Resolução compatível:", "Sim" if self.report_data['resolution_match'] else "Não"],
                ["Similaridade de bordas:", f"{self.report_data['border_similarity']:.4f}"],
                ["Similaridade de textura:", f"{self.report_data['texture_similarity']:.4f}"],
                ["Regiões alteradas detectadas:", str(self.report_data['alterations_count'])],
                ["Correspondência textual (aprox.):", f"{self.report_data['text_match_ratio']:.2%}"],
            ]
            
            metric_table = Table(metrics, colWidths=[3*inch, 3.5*inch])
            metric_table.setStyle(TableStyle([
                ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
                ('BACKGROUND', (0,0), (0,-1), colors.lightblue),
                ('ALIGN', (0,0), (-1,-1), 'LEFT'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ]))
            story.append(metric_table)
            story.append(Spacer(1, 0.5*inch))
            
            # Conclusão
            score = 0
            if self.report_data['resolution_match']: score += 20
            if self.report_data['border_similarity'] < 0.2: score += 20
            if self.report_data['texture_similarity'] > 0.92: score += 20
            if self.report_data['alterations_count'] == 0: score += 25
            if self.report_data['text_changes'] <= 0: score += 15
            
            conclusion = f"Índice de confiança de autenticidade: {score}%"
            story.append(Paragraph("Conclusão", styles['SectionHeader']))
            story.append(Paragraph(conclusion, styles['Heading2']))
            
            if score >= 90:
                msg = "O documento apresenta alta probabilidade de ser autêntico e sem alterações significativas."
            elif score >= 70:
                msg = "Foram detectadas algumas inconsistências. Recomenda-se análise pericial mais detalhada."
            else:
                msg = "Existem fortes indícios de adulteração ou manipulação do documento."
                
            story.append(Paragraph(msg, styles['Normal']))
            story.append(Spacer(1, 0.6*inch))
            
            # Rodapé / assinatura
            story.append(Paragraph(
                "Relatório gerado por Doc Vision – Sistema de Detecção de Adulteração Documental",
                styles['Italic']
            ))
            
            doc.build(story)
            
            self.update_progress(1, "Relatório PDF gerado com sucesso!")
            messagebox.showinfo("Sucesso", f"Relatório salvo em:\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível gerar o PDF:\n{str(e)}")
        finally:
            self.update_progress(0, "Pronto")
    
    def clear_all(self):
        if messagebox.askyesno("Confirmação", "Deseja limpar todos os dados e começar novamente?"):
            self.original_img = None
            self.suspect_img = None
            self.aligned_suspect = None
            self.diff_img = None
            self.highlighted_img = None
            self.report_data = {}
            self.original_path = ""
            self.suspect_path = ""
            
            # Limpar imagens
            self.original_label.configure(image=None, text="Documento 1\n(Aguardando upload)")
            self.suspect_label.configure(image=None, text="Documento 2\n(Aguardando upload)")
            self.diff_label.configure(image=None, text="Diferenças Detectadas\n(Aguardando análise)")
            
            # Limpar relatório
            for widget in self.report_scroll.winfo_children():
                widget.destroy()
            
            self.original_status.configure(text="⚪ Não carregado", text_color="gray")
            self.suspect_status.configure(text="⚪ Não carregado", text_color="gray")
            self.export_btn.configure(state="disabled")
            self.progress_bar.set(0)
            self.progress_label.configure(text="Aguardando análise...")
            
            # Limpar arquivos temporários
            for temp_file in self.temp_files:
                try:
                    os.unlink(temp_file)
                except:
                    pass
            self.temp_files = []

if __name__ == "__main__":
    app = DocVisionApp()
    app.mainloop()