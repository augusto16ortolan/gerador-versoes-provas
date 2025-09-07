import re
import os
import random
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.shared import qn
import tempfile
import shutil
from io import BytesIO


def extrair_imagens_paragrafo(paragrafo, pasta_temp):
    imagens = []
    for run in paragrafo.runs:
        for inline_shape in run.element.xpath('.//a:blip'):
            try:
                rId = inline_shape.get(qn('r:embed'))
                if rId:
                    image_part = paragrafo.part.related_parts[rId]
                    image_filename = f"img_{len(imagens)}_{rId}.{image_part.content_type.split('/')[-1]}"
                    image_path = os.path.join(pasta_temp, image_filename)
                    
                    with open(image_path, 'wb') as img_file:
                        img_file.write(image_part.blob)
                    
                    imagens.append(image_path)
            except Exception as e:
                print(f"Erro ao extrair imagem: {e}")
                continue
    
    return imagens


def carregar_questoes(caminho_docx):
    doc = Document(caminho_docx)
    questoes = []
    questao = {
        "enunciado": "", 
        "enunciado_paragrafos": [],
        "alternativas": [], 
        "correta_texto": "",
        "imagens_enunciado": []
    }
    
    pasta_temp = tempfile.mkdtemp()

    for p in doc.paragraphs:
        texto = p.text.strip()
        
        imagens_paragrafo = extrair_imagens_paragrafo(p, pasta_temp)
        
        if re.match(r'^\d+\)\s*', texto):
            if questao["enunciado"] or questao["imagens_enunciado"]:
                questoes.append(questao)
                questao = {
                    "enunciado": "", 
                    "enunciado_paragrafos": [],
                    "alternativas": [], 
                    "correta_texto": "",
                    "imagens_enunciado": []
                }
            enun = re.sub(r'^\d+\)\s*', '', texto)
            questao["enunciado"] = enun
            questao["enunciado_paragrafos"] = [p]
            questao["imagens_enunciado"].extend(imagens_paragrafo)
            continue

        m_alt = re.match(r'^[a-eA-E]\)\s*(.*)', texto)
        if m_alt:
            alt_raw = m_alt.group(1)
            is_correct = ('*' in alt_raw) or ('(CORRETA)' in alt_raw.upper())
            alt_text = alt_raw.replace('*', '').replace('(CORRETA)', '').strip()
            
            alternativa = {
                "texto": alt_text,
                "imagens": imagens_paragrafo,
                "paragrafo_original": p
            }
            questao["alternativas"].append(alternativa)
            
            if is_correct:
                questao["correta_texto"] = alt_text
            continue

        if questao["enunciado"] or questao["imagens_enunciado"]:
            if texto:  
                questao["enunciado"] += "\n" + texto
            questao["enunciado_paragrafos"].append(p)
            questao["imagens_enunciado"].extend(imagens_paragrafo)
        elif texto: 
            questao["enunciado"] = texto
            questao["enunciado_paragrafos"] = [p]
            questao["imagens_enunciado"].extend(imagens_paragrafo)

    if questao["enunciado"] or questao["imagens_enunciado"]:
        questoes.append(questao)

    return questoes, pasta_temp


def inserir_imagem_no_documento(doc, caminho_imagem, largura_maxima=Cm(12)):
    try:
        if os.path.exists(caminho_imagem):
            paragraph = doc.add_paragraph()
            run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
            run.add_picture(caminho_imagem, width=largura_maxima)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            return True
    except Exception as e:
        print(f"Erro ao inserir imagem {caminho_imagem}: {e}")
    return False


def gerar_prova(questoes, caminho_saida, gabarito_posicoes):
    doc = Document()
    letras = ["a", "b", "c", "d", "e"] 

    titulo = doc.add_paragraph("PROVA")
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo.runs[0].bold = True
    titulo.runs[0].font.size = Pt(14)
    doc.add_paragraph("") 

    for i, q in enumerate(questoes, 1):
        p = doc.add_paragraph()
        run_num = p.add_run(f"{i}) ")
        run_num.bold = True
        run_num.font.size = Pt(12)
        run_texto = p.add_run(q['enunciado'])
        run_texto.font.size = Pt(12)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(6)

        if q.get("imagens_enunciado"):
            for img_path in q["imagens_enunciado"]:
                inserir_imagem_no_documento(doc, img_path)

        alternativas_completas = []
        for alt in q["alternativas"]:
            if isinstance(alt, dict):
                alternativas_completas.append(alt)
            else:
                alternativas_completas.append({"texto": alt, "imagens": []})

        random.shuffle(alternativas_completas)

        if i-1 < len(gabarito_posicoes):
            target_letter = gabarito_posicoes[i-1].upper()
        else:
            target_letter = "A"

        correta_pos = ord(target_letter) - ord("A")

        if q.get("correta_texto"):
            correta_text = q["correta_texto"]
            alternativa_correta = None
            
            for idx, alt in enumerate(alternativas_completas):
                if alt["texto"] == correta_text:
                    alternativa_correta = alternativas_completas.pop(idx)
                    break
            
            if alternativa_correta:
                insert_pos = min(correta_pos, len(alternativas_completas))
                alternativas_completas.insert(insert_pos, alternativa_correta)

        for j, alt in enumerate(alternativas_completas):
            alt_paragraph = doc.add_paragraph(f"{letras[j]}) {alt['texto']}")
            alt_paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            alt_paragraph.paragraph_format.left_indent = Cm(1)
            alt_paragraph.paragraph_format.space_after = Pt(4)
            
            if alt.get("imagens"):
                for img_path in alt["imagens"]:
                    inserir_imagem_no_documento(doc, img_path, largura_maxima=Cm(8))

        doc.add_paragraph("")

    doc.save(caminho_saida)


def gerar_gabarito(gabarito, caminho_saida):
    doc = Document()
    doc.add_paragraph("GABARITO FIXO", style='Title')
    for i, letra in enumerate(gabarito, 1):
        doc.add_paragraph(f"{i}) {letra}")
    doc.save(caminho_saida)


class GeradorProvaApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Gerador de Provas")
        self.root.geometry("700x740")

        self.arquivo_docx = tk.StringVar()
        self.num_questoes = tk.IntVar(value=1)
        self.num_versoes = tk.IntVar(value=1)
        self.pasta_destino = tk.StringVar()
        self.gabarito = []

        tk.Label(root, text="Arquivo da prova (.docx):").pack(pady=5, anchor="w")
        frame_file = tk.Frame(root)
        frame_file.pack(fill="x", padx=8)
        tk.Entry(frame_file, textvariable=self.arquivo_docx, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_file, text="Selecionar", command=self.selecionar_arquivo).pack(side=tk.LEFT)

        tk.Label(root, text="Número de questões na prova:").pack(pady=8, anchor="w")
        tk.Spinbox(root, from_=1, to=200, textvariable=self.num_questoes, width=6, command=self.criar_gabarito).pack()

        self.frame_gabarito = tk.Frame(root)
        self.frame_gabarito.pack(pady=10, fill="both", padx=8, expand=False)

        tk.Label(root, text="Número de versões da prova:").pack(pady=8, anchor="w")
        tk.Spinbox(root, from_=1, to=100, textvariable=self.num_versoes, width=6).pack()

        tk.Label(root, text="Pasta de destino:").pack(pady=8, anchor="w")
        frame_pasta = tk.Frame(root)
        frame_pasta.pack(fill="x", padx=8)
        tk.Entry(frame_pasta, textvariable=self.pasta_destino, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_pasta, text="Selecionar", command=self.selecionar_pasta).pack(side=tk.LEFT)

        tk.Button(root, text="Gerar Provas", command=self.gerar_provas, bg="green", fg="white", font=("Arial", 12)).pack(pady=18)

        self.criar_gabarito()

    def selecionar_arquivo(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Word Document", "*.docx")])
        if arquivo:
            self.arquivo_docx.set(arquivo)

    def selecionar_pasta(self):
        pasta = filedialog.askdirectory()
        if pasta:
            self.pasta_destino.set(pasta)

    def criar_gabarito(self):
        for widget in self.frame_gabarito.winfo_children():
            widget.destroy()
        self.gabarito = []

        letras = ["A", "B", "C", "D", "E"]
        for i in range(self.num_questoes.get()):
            tk.Label(self.frame_gabarito, text=f"Questão {i+1}:").grid(row=i, column=0, sticky="w", padx=6, pady=2)
            var = tk.StringVar(value="A")
            self.gabarito.append(var)
            for j, letra in enumerate(letras):
                tk.Radiobutton(self.frame_gabarito, text=letra, variable=var, value=letra).grid(row=i, column=j+1, padx=4)

    def gerar_provas(self):
        if not self.arquivo_docx.get():
            messagebox.showerror("Erro", "Selecione o arquivo .docx da prova")
            return
        if not self.pasta_destino.get():
            messagebox.showerror("Erro", "Selecione a pasta de destino")
            return

        gabarito_selecionado = [var.get().upper() for var in self.gabarito]
        num_versoes = int(self.num_versoes.get())
        arquivo = self.arquivo_docx.get()
        pasta = self.pasta_destino.get()

        try:
            questoes, pasta_temp = carregar_questoes(arquivo)

            if len(questoes) != len(gabarito_selecionado):
                messagebox.showerror(
                    "Erro",
                    f"Número inconsistente de questões.\nArquivo: {len(questoes)} questões detectadas.\n"
                    f"Gabarito informado: {len(gabarito_selecionado)}."
                )
                return

            for v in range(1, num_versoes + 1):
                questoes_embaralhadas = questoes[:]
                random.shuffle(questoes_embaralhadas)

                out_path = os.path.join(pasta, f"prova_{v}.docx")
                gerar_prova(questoes_embaralhadas, out_path, gabarito_selecionado)

            gerar_gabarito(gabarito_selecionado, os.path.join(pasta, "gabarito.docx"))

            messagebox.showinfo("Sucesso", f"{num_versoes} provas geradas com sucesso!\nGabarito salvo em 'gabarito.docx'.")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar arquivo: {str(e)}")
        
        finally:
            try:
                if 'pasta_temp' in locals():
                    shutil.rmtree(pasta_temp)
            except:
                pass

if __name__ == "__main__":
    root = tk.Tk()
    app = GeradorProvaApp(root)
    root.mainloop()
