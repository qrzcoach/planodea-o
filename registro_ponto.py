import tkinter as tk
from tkinter import messagebox, simpledialog
from datetime import datetime
import os
import re
import glob
import calendar # Necessário para calcular o último dia do mês

# Imports para envio de e-mail
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import threading 

# Tentativa de importação segura da biblioteca externa
try:
    import openpyxl
    from openpyxl.styles import Protection, PatternFill, Font, Color
except ImportError:
    openpyxl = None

class PontoEletronicoApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Registro de Ponto Inteligente")
        self.root.geometry("400x550")
        self.root.resizable(False, False)
        
        # --- CONFIGURAÇÕES DE E-MAIL E REGRAS ---
        self.email_remetente = "relatoriospneusplanalto@gmail.com"
        self.senha_app = "weze smlj rrda cabp" 
        self.email_gestor = "gerencialtelevendas@pneusplanalto.com.br"
        self.smtp_server = "smtp.gmail.com"
        self.smtp_port = 587
        
        # Configurações de Horários
        self.hora_envio_mensal = "17:59"      # Envio do relatório completo (último dia do mês)
        self.hora_verificacao_diaria = "17:00" # Envio do relatório de divergências (diário)
        
        self.pontos_diarios_esperados = 4      # Padrão: Entrada, Almoço, Volta, Saída
        
        self.email_mensal_enviado = False
        self.email_diario_erro_enviado = False
        # --------------------------------------------

        # Verificação crítica de dependência
        if openpyxl is None:
            messagebox.showerror("Erro de Dependência", "A biblioteca 'openpyxl' não foi encontrada.\n\nPor favor, instale-a usando:\npip install openpyxl")
            self.root.destroy()
            return

        # Configurações de Cores
        self.bg_color = "#f0f0f0"
        self.root.configure(bg=self.bg_color)
        
        self.usuario_atual = None
        self.arquivo_db = None
        self.senha_planilha = "admin123" 
        
        self.criar_interface()
        self.atualizar_relogio()
        self.root.after(500, self.solicitar_usuario) 

    def criar_interface(self):
        self.main_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=20)
        self.main_frame.pack(expand=True, fill="both")

        lbl_titulo = tk.Label(self.main_frame, text="Ponto Eletrônico", 
                              font=("Helvetica", 16, "bold"), bg=self.bg_color, fg="#333")
        lbl_titulo.pack(pady=(0, 10))

        self.lbl_usuario = tk.Label(self.main_frame, text="Usuário: --", 
                                    font=("Arial", 10, "bold"), bg="#e0e0e0", fg="#000",
                                    padx=10, pady=5, relief="groove")
        self.lbl_usuario.pack(pady=(0, 20), fill="x")

        self.lbl_data = tk.Label(self.main_frame, text="--/--/----", 
                                 font=("Helvetica", 14), bg=self.bg_color, fg="#555")
        self.lbl_data.pack()

        self.lbl_hora = tk.Label(self.main_frame, text="00:00:00", 
                                 font=("Courier New", 40, "bold"), bg="#fff", fg="#000",
                                 relief="sunken", bd=2, padx=10, pady=5)
        self.lbl_hora.pack(pady=20)

        self.btn_registrar = tk.Button(self.main_frame, text="REGISTRAR PONTO", 
                                       font=("Helvetica", 12, "bold"), 
                                       bg="#4CAF50", fg="white", 
                                       activebackground="#45a049",
                                       height=2, width=20,
                                       command=self.registrar_ponto,
                                       state="disabled") 
        self.btn_registrar.pack(pady=10)

        self.btn_trocar = tk.Button(self.main_frame, text="Trocar Usuário", 
                                    font=("Arial", 9), 
                                    bg="#2196F3", fg="white", 
                                    command=self.solicitar_usuario)
        self.btn_trocar.pack(pady=5)

        self.lbl_status = tk.Label(self.main_frame, text="Monitoramento Ativo", 
                              font=("Arial", 8), bg=self.bg_color, fg="#999")
        self.lbl_status.pack(side="bottom", pady=10)

    def limpar_nome_arquivo(self, nome):
        return re.sub(r'[^a-zA-Z0-9_]', '', nome.replace(' ', '_'))

    def solicitar_usuario(self):
        while True:
            nome = simpledialog.askstring("Identificação", "Digite o nome do Colaborador:")
            
            if nome is None:
                if self.usuario_atual is None:
                    self.root.destroy()
                return 
            
            nome = nome.strip().upper()
            if nome:
                self.usuario_atual = nome
                nome_limpo = self.limpar_nome_arquivo(nome)
                self.arquivo_db = f"registro_ponto_{nome_limpo}.xlsx"
                
                self.lbl_usuario.config(text=f"Usuário: {self.usuario_atual}")
                self.btn_registrar.config(state="normal")
                
                self.verificar_arquivo()
                break
            else:
                messagebox.showwarning("Atenção", "O nome não pode ficar vazio.")

    def aplicar_protecao(self, ws):
        ws.protection.password = self.senha_planilha
        ws.protection.sheet = True
        ws.protection.enable()

    def verificar_arquivo(self):
        if not os.path.exists(self.arquivo_db):
            try:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Registros"
                headers = ["Data Completa", "Dia", "Mês", "Ano", "Hora", "Dia da Semana", "Colaborador", "Nº Registro Dia"]
                ws.append(headers)
                self.aplicar_protecao(ws)
                wb.save(self.arquivo_db)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível criar o arquivo:\n{e}")

    # --- FUNÇÕES DE E-MAIL ---

    def enviar_email_generico(self, assunto, corpo, arquivos_anexo):
        try:
            msg = MIMEMultipart()
            msg['From'] = self.email_remetente
            msg['To'] = self.email_gestor
            msg['Subject'] = assunto
            
            msg.attach(MIMEText(corpo, 'plain'))
            
            for arquivo in arquivos_anexo:
                if os.path.exists(arquivo):
                    attachment = open(arquivo, "rb")
                    part = MIMEBase('application', 'octet-stream')
                    part.set_payload((attachment).read())
                    encoders.encode_base64(part)
                    part.add_header('Content-Disposition', f"attachment; filename= {os.path.basename(arquivo)}")
                    msg.attach(part)
                    attachment.close()
            
            server = smtplib.SMTP(self.smtp_server, self.smtp_port)
            server.starttls()
            server.login(self.email_remetente, self.senha_app)
            text = msg.as_string()
            server.sendmail(self.email_remetente, self.email_gestor, text)
            server.quit()
            return True
        except Exception as e:
            print(f"Erro SMTP: {e}")
            return False

    def auditoria_diaria_erros(self):
        self.root.after(0, lambda: self.lbl_status.config(text="Auditando pontos do dia...", fg="orange"))
        
        hoje = datetime.now()
        data_hoje_str = hoje.strftime("%d/%m/%Y")
        arquivos = glob.glob("registro_ponto_*.xlsx")
        
        wb_relatorio = openpyxl.Workbook()
        ws_relatorio = wb_relatorio.active
        ws_relatorio.title = "Divergencias"
        ws_relatorio.append(["Colaborador", "Data", "Pontos Encontrados", "Status", "Detalhes (Horários)"])
        
        fill_red = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        font_bold = Font(bold=True, color="CC0000")
        
        erros_encontrados = False
        
        for arq in arquivos:
            # Extrai o nome do usuário DIRETAMENTE do nome do arquivo para garantir identificação
            # mesmo se o arquivo estiver vazio para a data de hoje.
            basename = os.path.basename(arq)
            nome_colaborador_arquivo = basename.replace("registro_ponto_", "").replace(".xlsx", "").replace("_", " ")
            
            try:
                wb = openpyxl.load_workbook(arq)
                ws = wb.active
                
                pontos_hoje = []
                
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row and row[0] == data_hoje_str:
                        pontos_hoje.append(row[4]) # Coluna Hora
                
                qtd_pontos = len(pontos_hoje)
                
                eh_fim_de_semana = hoje.weekday() >= 5 
                
                tem_divergencia = False
                status_msg = ""
                
                if not eh_fim_de_semana:
                    if qtd_pontos == 0:
                        tem_divergencia = True
                        status_msg = "AUSÊNCIA TOTAL (0 registros)"
                    elif qtd_pontos != self.pontos_diarios_esperados:
                        tem_divergencia = True
                        if qtd_pontos < self.pontos_diarios_esperados:
                            status_msg = f"FALTAM PONTOS ({qtd_pontos}/{self.pontos_diarios_esperados})"
                        else:
                            status_msg = f"EXCESSO DE PONTOS ({qtd_pontos}/{self.pontos_diarios_esperados})"
                
                if tem_divergencia:
                    erros_encontrados = True
                    horarios_str = ", ".join(pontos_hoje)
                    # Usa o nome extraído do arquivo
                    ws_relatorio.append([nome_colaborador_arquivo, data_hoje_str, qtd_pontos, status_msg, horarios_str])
                    
                    for cell in ws_relatorio[ws_relatorio.max_row]:
                        cell.fill = fill_red
                        cell.font = font_bold

            except Exception as e:
                print(f"Erro ao ler {arq}: {e}")

        if erros_encontrados:
            nome_relatorio = f"Relatorio_Divergencias_{hoje.strftime('%d-%m-%Y')}.xlsx"
            wb_relatorio.save(nome_relatorio)
            
            assunto = f"ALERTA DIÁRIO: Divergências de Ponto - {data_hoje_str}"
            corpo = f"O sistema detectou inconsistências nos registros de hoje ({data_hoje_str}).\n\nVerifique a planilha anexa para ver os nomes dos colaboradores e os tipos de erro.\n\nHorário de corte: {self.hora_verificacao_diaria}"
            
            sucesso = self.enviar_email_generico(assunto, corpo, [nome_relatorio])
            
            if sucesso:
                self.email_diario_erro_enviado = True
                self.root.after(0, lambda: self.lbl_status.config(text="Alerta de divergência enviado!", fg="red"))
        else:
            self.email_diario_erro_enviado = True
            self.root.after(0, lambda: self.lbl_status.config(text="Auditoria finalizada: Sem divergências.", fg="green"))

    def processo_fechamento_mensal(self):
        """Envia TODAS as planilhas da pasta."""
        self.root.after(0, lambda: self.lbl_status.config(text="Enviando fechamento mensal...", fg="blue"))
        
        arquivos = glob.glob("registro_ponto_*.xlsx")
        if not arquivos:
            return

        assunto = f"Fechamento Mensal COMPLETO - {datetime.now().strftime('%m/%Y')}"
        corpo = "Segue em anexo os registros de ponto de todos os colaboradores encontrados no sistema."
        
        sucesso = self.enviar_email_generico(assunto, corpo, arquivos)
        
        if sucesso:
            self.email_mensal_enviado = True
            self.root.after(0, lambda: messagebox.showinfo("Fechamento", "Todos os registros foram enviados para o gestor."))

    def verificar_agendamentos(self):
        agora = datetime.now()
        hora_atual_str = agora.strftime("%H:%M")
        
        # 1. Checagem Diária de Erros (17:00)
        if hora_atual_str == self.hora_verificacao_diaria and not self.email_diario_erro_enviado:
            thread_auditoria = threading.Thread(target=self.auditoria_diaria_erros)
            thread_auditoria.start()
            self.email_diario_erro_enviado = True 
        
        # Reset da flag diária (meia-noite)
        if hora_atual_str == "00:00":
            self.email_diario_erro_enviado = False
            self.email_mensal_enviado = False

        # 2. Fechamento Mensal (Último dia do mês às 17:59)
        # Calcula qual é o último dia deste mês (28, 29, 30 ou 31)
        _, ultimo_dia_numero = calendar.monthrange(agora.year, agora.month)
        
        if (agora.day == ultimo_dia_numero and 
            hora_atual_str == self.hora_envio_mensal and 
            not self.email_mensal_enviado):
            
            thread_mensal = threading.Thread(target=self.processo_fechamento_mensal)
            thread_mensal.start()
            self.email_mensal_enviado = True 

    def atualizar_relogio(self):
        agora = datetime.now()
        data_formatada = agora.strftime("%d/%m/%Y")
        hora_formatada = agora.strftime("%H:%M:%S")
        
        try:
            self.lbl_data.config(text=data_formatada)
            self.lbl_hora.config(text=hora_formatada)
            self.verificar_agendamentos()
            self.root.after(1000, self.atualizar_relogio)
        except Exception:
            pass

    def registrar_ponto(self):
        if not self.usuario_atual:
            messagebox.showwarning("Aviso", "Nenhum usuário identificado.")
            return

        agora = datetime.now()
        data_completa = agora.strftime("%d/%m/%Y")
        dia = agora.day
        mes = agora.month
        ano = agora.year
        hora = agora.strftime("%H:%M:%S")
        
        dias_semana = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
        dia_semana_str = dias_semana[agora.weekday()]

        try:
            wb = openpyxl.load_workbook(self.arquivo_db)
            ws = wb.active
            
            contagem_hoje = 1
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[0] == data_completa:
                    contagem_hoje += 1
            
            dados_registro = [data_completa, dia, mes, ano, hora, dia_semana_str, self.usuario_atual, contagem_hoje]
            
            ws.append(dados_registro)
            self.aplicar_protecao(ws)
            wb.save(self.arquivo_db)
            
            messagebox.showinfo("Sucesso", f"Ponto de {self.usuario_atual} registrado!\nRegistro nº {contagem_hoje} do dia.")
            
        except OSError:
            messagebox.showerror("Erro de Acesso", f"O arquivo '{self.arquivo_db}' está aberto.\nFeche-o para registrar o ponto.")
        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Falha ao salvar o registro:\n{e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = PontoEletronicoApp(root)
    root.mainloop()