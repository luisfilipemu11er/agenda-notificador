import datetime
import os
import threading
import tkinter as tk
from tkinter import messagebox, ttk
import customtkinter as ctk
import pythoncom
import win32com.client
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
import queue
import sys

# ═══════════════════════════════════════════════════════════════
#  CONFIG
# ═══════════════════════════════════════════════════════════════
SCOPES = ['https://www.googleapis.com/auth/calendar.readonly']

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

def obter_servico_google():
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        with open('token.json', 'w') as token:
            token.write(creds.to_json())
    return build('calendar', 'v3', credentials=creds)

# ═══════════════════════════════════════════════════════════════
#  GLOBAL STATE
# ═══════════════════════════════════════════════════════════════
eventos_notificados = set()
eventos_soneca = {}
janelas_ativas = []
fila_fala = queue.Queue()

# ═══════════════════════════════════════════════════════════════
#  TTS WORKER (SAPI5 Direct for stability)
# ═══════════════════════════════════════════════════════════════
def worker_fala():
    pythoncom.CoInitialize()
    try:
        speaker = win32com.client.Dispatch("SAPI.SpVoice")
        speaker.Rate = 1 # Slightly faster
    except:
        speaker = None
        
    while True:
        texto = fila_fala.get()
        if texto is None: break
        try:
            if speaker:
                speaker.Speak(texto)
            else:
                print(f"SAPI Fail, Print only: {texto}")
        except Exception as e:
            print(f"Erro Voz: {e}")
        fila_fala.task_done()
    pythoncom.CoUninitialize()

thread_voz = threading.Thread(target=worker_fala, daemon=True)
thread_voz.start()

def falar_em_thread(texto):
    fila_fala.put(texto)

def ativar_soneca(unique_id, janela=None):
    agora = datetime.datetime.now(datetime.timezone.utc)
    tempo_volta = agora + datetime.timedelta(minutes=5)
    eventos_soneca[unique_id] = tempo_volta
    if unique_id in eventos_notificados:
        eventos_notificados.remove(unique_id)
    print(f"Soneca: {unique_id} - {tempo_volta}")
    if janela: janela.destroy()

# ═══════════════════════════════════════════════════════════════
#  STARTUP SHORTCUT
# ═══════════════════════════════════════════════════════════════
def criar_atalho_inicializacao():
    pythoncom.CoInitialize() # Necessário para usar WScript.Shell em thread
    try:
        startup_dir = os.path.join(os.getenv('APPDATA'), 
                                   r'Microsoft\Windows\Start Menu\Programs\Startup')
        shortcut_path = os.path.join(startup_dir, 'AgendaNotificador.lnk')
        
        target = sys.executable.replace("python.exe", "pythonw.exe")
        script = os.path.abspath(__file__)
        cwd = os.path.dirname(script)
        
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortcut(shortcut_path)
        shortcut.TargetPath = target
        shortcut.Arguments = f'"{script}"'
        shortcut.WorkingDirectory = cwd
        shortcut.IconLocation = target
        shortcut.Save()
        print(f"Atalho criado em: {shortcut_path}")
        return True
    except Exception as e:
        print(f"Erro ao criar atalho: {e}")
        return False

# ═══════════════════════════════════════════════════════════════
#  NOTIFICATION POPUP (CTkToplevel)
# ═══════════════════════════════════════════════════════════════
def mostrar_notificacao(agenda_nome, evento_nome, tempo_restante, unique_id):
    top = ctk.CTkToplevel()
    top.title("Lembrete")
    top.geometry("400x230")
    top.resizable(False, False)
    top.attributes("-topmost", True)
    
    top.update_idletasks()
    sx = top.winfo_screenwidth()
    gap = 12
    x = sx - 400 - gap
    y = 60 + len(janelas_ativas) * (230 + gap)
    top.geometry(f"400x230+{x}+{y}")
    
    janelas_ativas.append(top)
    def _remover(e):
        if top in janelas_ativas: janelas_ativas.remove(top)
    top.bind("<Destroy>", _remover)
    top.after(300000, top.destroy)
    
    main = ctk.CTkFrame(top, fg_color="transparent")
    main.pack(fill="both", expand=True, padx=24, pady=20)
    
    ctk.CTkLabel(main, text="LEMBRETE",
                 font=ctk.CTkFont(size=11, weight="bold"),
                 text_color="#d93025").pack(anchor="w")
    
    ctk.CTkLabel(main, text=evento_nome,
                 font=ctk.CTkFont(size=16, weight="bold"),
                 text_color="#202124",
                 wraplength=340, justify="left").pack(anchor="w", pady=(8, 4))
    
    ctk.CTkLabel(main, text=f"{agenda_nome}  •  em {tempo_restante} min",
                 font=ctk.CTkFont(size=12),
                 text_color="#5f6368").pack(anchor="w", pady=(0, 16))
    
    btn_frame = ctk.CTkFrame(main, fg_color="transparent")
    btn_frame.pack(fill="x")
    
    ctk.CTkButton(btn_frame, text="Dispensar", width=100,
                  fg_color="#1a73e8", hover_color="#1557b0",
                  command=top.destroy).pack(side="left", padx=(0, 8))
    
    ctk.CTkButton(btn_frame, text="Soneca 5 min", width=120,
                  fg_color="transparent", hover_color="#e8eaed",
                  text_color="#1a73e8", border_width=1, border_color="#dadce0",
                  command=lambda: ativar_soneca(unique_id, top)).pack(side="left")

# ═══════════════════════════════════════════════════════════════
#  DASHBOARD
# ═══════════════════════════════════════════════════════════════
class AgendaDashboard:
    def __init__(self, root):
        self.root = root
        self.root.title("Agenda Monitor")
        self.root.geometry("980x660")
        self.root.minsize(800, 500)
        
        # Variáveis
        self.minutos_alerta = tk.IntVar(value=15)
        self.stats = {
            'total_hoje': tk.StringVar(value="0"),
            'proximo_evento': tk.StringVar(value="--:--")
        }
        
        # Auto-create shortcut on init
        self._ensure_startup()
        
        self._build_ui()
        self._style_treeview()
        self.iniciar_loop()

    def _ensure_startup(self):
        # Tenta criar o atalho silenciosamente
        threading.Thread(target=criar_atalho_inicializacao, daemon=True).start()

    def _style_treeview(self):
        s = ttk.Style()
        s.theme_use('clam')
        s.configure("Cal.Treeview",
            background="#ffffff",
            foreground="#202124",
            fieldbackground="#ffffff",
            font=("Segoe UI", 10),
            rowheight=38,
            borderwidth=0
        )
        s.configure("Cal.Treeview.Heading",
            background="#f8f9fa",
            foreground="#5f6368",
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
            relief="flat",
            padding=10
        )
        s.map("Cal.Treeview",
            background=[("selected", "#d2e3fc")],
            foreground=[("selected", "#202124")]
        )
        s.map("Cal.Treeview.Heading",
            background=[("active", "#e8eaed")]
        )

    def _build_ui(self):
        # ── TOOLBAR ──
        toolbar = ctk.CTkFrame(self.root, height=60, corner_radius=0,
                               fg_color="#ffffff", border_width=0)
        toolbar.pack(fill="x")
        toolbar.pack_propagate(False)
        
        ctk.CTkLabel(toolbar, text="📅  Agenda Monitor",
                     font=ctk.CTkFont(size=18, weight="bold"),
                     text_color="#202124").pack(side="left", padx=24)
        
        # Right controls
        right = ctk.CTkFrame(toolbar, fg_color="transparent")
        right.pack(side="right", padx=20)
        
        # Test Audio Button
        ctk.CTkButton(right, text="🔊 Testar Voz", width=90, height=32,
                      fg_color="#f1f3f4", hover_color="#e8eaed",
                      text_color="#202124",
                      font=ctk.CTkFont(size=12),
                      command=lambda: falar_em_thread("Teste de voz funcionando perfeitamente.")
                      ).pack(side="right", padx=(12, 0))
        
        ctk.CTkButton(right, text="Atualizar", width=100, height=32,
                      fg_color="#1a73e8", hover_color="#1557b0",
                      font=ctk.CTkFont(size=12, weight="bold"),
                      command=lambda: self.loop_verificacao(force=True)
                      ).pack(side="right", padx=(12, 0))
        
        ctk.CTkLabel(right, text="min", font=ctk.CTkFont(size=12),
                     text_color="#5f6368").pack(side="right", padx=(4, 0))
        
        ctk.CTkEntry(right, textvariable=self.minutos_alerta, width=45,
                     height=32, font=ctk.CTkFont(size=12, weight="bold"),
                     justify="center", fg_color="#f1f3f4",
                     border_color="#dadce0", text_color="#202124"
                     ).pack(side="right")
        
        ctk.CTkLabel(right, text="Alertar em", font=ctk.CTkFont(size=12),
                     text_color="#5f6368").pack(side="right", padx=(0, 8))

        # ── CARDS ──
        cards_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        cards_frame.pack(fill="x", padx=24, pady=(20, 12))
        
        self._make_card(cards_frame, "Eventos hoje",
                        self.stats['total_hoje'], "#1a73e8")
        self._make_card(cards_frame, "Próximo evento",
                        self.stats['proximo_evento'], "#e8710a")

        # ── TABLE CARD ──
        table_card = ctk.CTkFrame(self.root, corner_radius=12,
                                  fg_color="#ffffff", border_width=1,
                                  border_color="#dadce0")
        table_card.pack(fill="both", expand=True, padx=24, pady=(0, 8))
        
        # Table header
        ctk.CTkLabel(table_card, text="Próximos compromissos",
                     font=ctk.CTkFont(size=14, weight="bold"),
                     text_color="#202124", anchor="w"
                     ).pack(fill="x", padx=20, pady=(16, 10))
        
        sep = ctk.CTkFrame(table_card, height=1, fg_color="#e8eaed")
        sep.pack(fill="x")
        
        tree_frame = ctk.CTkFrame(table_card, fg_color="transparent", corner_radius=0)
        tree_frame.pack(fill="both", expand=True, padx=4, pady=4)
        
        cols = ('hora', 'agenda', 'evento', 'status')
        self.tree = ttk.Treeview(tree_frame, columns=cols,
                                 show='headings', style="Cal.Treeview")
        
        self.tree.heading('hora',   text='Horário')
        self.tree.heading('agenda', text='Agenda')
        self.tree.heading('evento', text='Evento')
        self.tree.heading('status', text='Falta')
        
        self.tree.column('hora',   width=110, anchor='center', minwidth=80)
        self.tree.column('agenda', width=160, minwidth=100)
        self.tree.column('evento', width=400, minwidth=200)
        self.tree.column('status', width=90,  anchor='center', minwidth=60)
        
        self.tree.pack(side="left", fill="both", expand=True)
        
        self.tree.tag_configure('even', background='#f8f9fa')
        self.tree.tag_configure('odd',  background='#ffffff')
        self.tree.bind("<Double-1>", self.on_double_click)

        # ── STATUS BAR ──
        self.lbl_status = ctk.CTkLabel(self.root, text="Iniciando...",
                                        font=ctk.CTkFont(size=11),
                                        text_color="#9aa0a6")
        self.lbl_status.pack(pady=(0, 10))

    def _make_card(self, parent, label_text, var, accent_color):
        card = ctk.CTkFrame(parent, corner_radius=12,
                            fg_color="#ffffff", border_width=1,
                            border_color="#dadce0", width=220, height=100)
        card.pack(side="left", padx=(0, 16))
        card.pack_propagate(False)
        
        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(fill="both", padx=20, pady=14)
        
        top_row = ctk.CTkFrame(inner, fg_color="transparent")
        top_row.pack(anchor="w")
        
        dot = ctk.CTkFrame(top_row, width=10, height=10,
                           corner_radius=5, fg_color=accent_color)
        dot.pack(side="left", padx=(0, 8))
        
        ctk.CTkLabel(top_row, text=label_text,
                     font=ctk.CTkFont(size=12),
                     text_color="#5f6368").pack(side="left")
        
        ctk.CTkLabel(inner, textvariable=var,
                     font=ctk.CTkFont(size=28, weight="bold"),
                     text_color="#202124", anchor="w").pack(anchor="w", pady=(6, 0))

    def on_double_click(self, event):
        sel = self.tree.selection()
        if not sel: return
        vals = self.tree.item(sel[0], "values")
        messagebox.showinfo("Detalhes",
                            f"Evento: {vals[2]}\nAgenda: {vals[1]}\nHorário: {vals[0]}")

    def iniciar_loop(self):
        self.root.after(100, self.loop_verificacao)

    def loop_verificacao(self, force=False):
        self.lbl_status.configure(text="Buscando na agenda...")
        self.root.update_idletasks()
        
        try:
            dados = self.processar_agendas()
            
            self.stats['total_hoje'].set(str(dados['total']))
            if dados['proximo']:
                self.stats['proximo_evento'].set(dados['proximo'])
            else:
                self.stats['proximo_evento'].set("--:--")
            
            for i in self.tree.get_children(): self.tree.delete(i)
            
            for idx, ev in enumerate(dados['lista']):
                tag = 'even' if idx % 2 == 0 else 'odd'
                self.tree.insert('', tk.END, values=(
                    ev['hora'], ev['agenda'], ev['resumo'], ev['status_msg']
                ), tags=(tag,))
            
            self.lbl_status.configure(
                text=f"Atualizado às {datetime.datetime.now().strftime('%H:%M:%S')}")
            
        except Exception as e:
            print(f"Erro Loop: {e}")
            self.lbl_status.configure(text=f"Erro: {str(e)[:30]}")
        
        self.root.after(30000, self.loop_verificacao)

    def processar_agendas(self):
        service = obter_servico_google()
        agora = datetime.datetime.now(datetime.timezone.utc)
        fim_dia = agora.replace(hour=23, minute=59, second=59)
        
        to_del = [k for k,v in eventos_soneca.items() if agora >= v]
        for k in to_del: del eventos_soneca[k]

        calendar_list = service.calendarList().list().execute()
        agendas = calendar_list.get('items', [])
        
        lista_eventos = []
        
        for agenda in agendas:
            time_max = (agora + datetime.timedelta(hours=24)).isoformat()
            
            ev_res = service.events().list(
                calendarId=agenda['id'],
                timeMin=agora.isoformat(),
                timeMax=time_max,
                maxResults=10,
                singleEvents=True,
                orderBy='startTime'
            ).execute()
            
            for event in ev_res.get('items', []):
                summary = event.get('summary', 'Sem Título')
                start_raw = event['start'].get('dateTime', event['start'].get('date'))
                if 'T' not in start_raw: continue
                
                dt_evento = datetime.datetime.fromisoformat(start_raw.replace('Z', '+00:00'))
                if dt_evento.tzinfo is None: dt_evento = dt_evento.replace(tzinfo=datetime.timezone.utc)
                
                diff = dt_evento - agora
                min_restantes = int(diff.total_seconds() / 60)
                
                unique_id = f"{agenda['id']}_{event['id']}"
                
                status_msg = f"{min_restantes} min"
                if min_restantes < 0: status_msg = "Em andamento"
                
                if dt_evento.date() == agora.date():
                    hora_formatada = dt_evento.strftime('%H:%M')
                else:
                    hora_formatada = dt_evento.strftime('%d/%m %H:%M')

                alerta_min = self.minutos_alerta.get()
                if 0 <= min_restantes <= alerta_min:
                    if unique_id not in eventos_notificados and unique_id not in eventos_soneca:
                        eventos_notificados.add(unique_id)
                        self.root.bell()
                        # Inclui o nome da agenda (responsável) na fala
                        falar_em_thread(f"Atenção {agenda.get('summary')}, evento {summary} em {min_restantes} minutos.")
                        mostrar_notificacao(agenda.get('summary'), summary, min_restantes, unique_id)
                
                lista_eventos.append({
                    'hora': hora_formatada,
                    'agenda': agenda.get('summary'),
                    'resumo': summary,
                    'status_msg': status_msg,
                    'dt': dt_evento
                })
        
        lista_eventos.sort(key=lambda x: x['dt'])
        proximo = lista_eventos[0]['hora'] if lista_eventos else None
        
        return {
            'total': len(lista_eventos),
            'proximo': proximo,
            'lista': lista_eventos
        }

if __name__ == "__main__":
    root = ctk.CTk()
    app = AgendaDashboard(root)
    root.mainloop()