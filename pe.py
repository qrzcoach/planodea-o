import tkinter as tk
from tkinter import messagebox
from datetime import datetime
import os

# Tentativa de importação segura da biblioteca externa
try:
    import openpyxl
except ImportError:
    openpyxl = None

class PontoEletronicoApp:
    def _init_(self, root):
        self.root = root
        self.root.title("Registro de Ponto Eletrônico")
        self.root.geometry("400x350")
        self.root.resizable(False, False)
        
        # Verificação crítica de dependência
        if openpyxl is None:
            messagebox.showerror("Erro de Dependência", "A biblioteca 'openpyxl' não foi encontrada.\n\nPor favor, instale-a usando:\npip install openpyxl")
            self.root.destroy()
            return

        # Configurações de Cores
        self.bg_color = "#f0f0f0"
        self.root.configure(bg=self.bg_color)
        
        # Nome do arquivo de registro
        self.arquivo_db = "registro_ponto.xlsx"
        
        # Inicializa a interface
        self.criar_interface()
        
        # Inicializa o relógio
        self.atualizar_relogio()
        
        # Garante que o arquivo existe
        self.verificar_arquivo()

    def criar_interface(self):
        # Frame Principal
        main_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=20)
        main_frame.pack(expand=True, fill="both")

        # Título
        lbl_titulo = tk.Label(main_frame, text="Ponto Eletrônico", 
                              font=("Helvetica", 16, "bold"), bg=self.bg_color, fg="#333")
        lbl_titulo.pack(pady=(0, 20))

        # Display da Data
        self.lbl_data = tk.Label(main_frame, text="--/--/----", 
                                 font=("Helvetica", 14), bg=self.bg_color, fg="#555")
        self.lbl_data.pack()

        # Display da Hora (Relógio Grande)
        self.lbl_hora = tk.Label(main_frame, text="00:00:00", 
                                 font=("Courier New", 40, "bold"), bg="#fff", fg="#000",
                                 relief="sunken", bd=2, padx=10, pady=5)
        self.lbl_hora.pack(pady=20)

        # Botão de Ação Dupla (Bater e Salvar)
        self.btn_registrar = tk.Button(main_frame, text="REGISTRAR PONTO", 
                                       font=("Helvetica", 12, "bold"), 
                                       bg="#4CAF50", fg="white", 
                                       activebackground="#45a049",
                                       height=2, width=20,
                                       command=self.registrar_ponto)
        self.btn_registrar.pack(pady=20)

        # Rodapé
        lbl_footer = tk.Label(main_frame, text="Sistema de Registro Local", 
                              font=("Arial", 8), bg=self.bg_color, fg="#999")
        lbl_footer.pack(side="bottom")

    def verificar_arquivo(self):
        """Verifica se a planilha existe, senão cria com cabeçalhos."""
        if not os.path.exists(self.arquivo_db):
            try:
                # Usa namespace explícito para evitar NameError
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Registros"
                # Cabeçalhos conforme solicitado + extras para organização
                headers = ["Data Completa", "Dia", "Mês", "Ano", "Hora", "Dia da Semana"]
                ws.append(headers)
                wb.save(self.arquivo_db)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível criar o arquivo de registro:\n{e}")

    def atualizar_relogio(self):
        """Atualiza os labels de data e hora a cada segundo."""
        agora = datetime.now()
        data_formatada = agora.strftime("%d/%m/%Y")
        hora_formatada = agora.strftime("%H:%M:%S")
        
        try:
            self.lbl_data.config(text=data_formatada)
            self.lbl_hora.config(text=hora_formatada)
            # Chama esta função novamente em 1000ms (1 segundo)
            self.root.after(1000, self.atualizar_relogio)
        except Exception:
            # Evita erros se a janela for fechada abruptamente
            pass

    def registrar_ponto(self):
        """Captura o momento atual e salva na planilha."""
        agora = datetime.now()
        
        # Dados para salvar
        data_completa = agora.strftime("%d/%m/%Y")
        dia = agora.day
        mes = agora.month
        ano = agora.year
        hora = agora.strftime("%H:%M:%S")
        
        # Dia da semana (0=Segunda, 6=Domingo)
        dias_semana = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
        dia_semana_str = dias_semana[agora.weekday()]

        dados_registro = [data_completa, dia, mes, ano, hora, dia_semana_str]

        try:
            # Tenta carregar e salvar usando nomes explícitos
            wb = openpyxl.load_workbook(self.arquivo_db)
            ws = wb.active
            ws.append(dados_registro)
            wb.save(self.arquivo_db)
            
            # Feedback visual
            messagebox.showinfo("Sucesso", f"Ponto registrado com sucesso!\nHorário: {hora}")
            
        except OSError:
            # OSError captura PermissionError e outros erros de acesso ao arquivo
            messagebox.showerror("Erro de Acesso", "O arquivo Excel parece estar aberto ou protegido.\nFeche-o e tente novamente.")
        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Falha ao salvar o registro:\n{e}")

if _name_ == "_main_":
    root = tk.Tk()
    app = PontoEletronicoApp(root)
    root.mainloop()