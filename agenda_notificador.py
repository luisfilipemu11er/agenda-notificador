import datetime
import os.path
import threading
import tkinter as tk
from tkinter import messagebox, Toplevel, Label, Button
import pyttsx3
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
import queue
import pythoncom

SCOPES = ['https://www.googleapis.com/auth/calendar.readonly']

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

eventos_notificados = set()
eventos_soneca = {}
janelas_ativas = []
fila_fala = queue.Queue()

def worker_fala():
    pythoncom.CoInitialize()
    engine = pyttsx3.init()
    engine.setProperty('rate', 150)
    
    while True:
        texto = fila_fala.get()
        if texto is None:
            break
        try:
            engine.say(texto)
            engine.runAndWait()
        except Exception as e:
            print(e)
        fila_fala.task_done()
    pythoncom.CoUninitialize()

thread_voz = threading.Thread(target=worker_fala, daemon=True)
thread_voz.start()

def falar_em_thread(texto):
    fila_fala.put(texto)

def ativar_soneca(event_id, janela):
    agora = datetime.datetime.now(datetime.timezone.utc)
    tempo_volta = agora + datetime.timedelta(minutes=5)
    eventos_soneca[event_id] = tempo_volta
    
    if event_id in eventos_notificados:
        eventos_notificados.remove(event_id)
        
    print(f"Soneca: {event_id} - {tempo_volta}")
    janela.destroy()

def mostrar_notificacao(agenda_nome, evento_nome, tempo_restante, event_id):
    top = Toplevel(root)
    top.title("LEMBRETE DE AGENDA")
    
    largura_janela = 400
    altura_janela = 250
    padding = 10
    
    screen_width = root.winfo_screenwidth()
    
    x_pos = screen_width - largura_janela - padding
    y_pos = 50 + (len(janelas_ativas) * (altura_janela + padding))
    
    top.geometry(f"{largura_janela}x{altura_janela}+{x_pos}+{y_pos}")
    top.attributes("-topmost", True)
    
    janelas_ativas.append(top)
    
    def remover_da_lista(event):
        if top in janelas_ativas:
            janelas_ativas.remove(top)
            
    top.bind("<Destroy>", remover_da_lista)
    top.after(300000, top.destroy)
    
    msg = f"AGENDA: {agenda_nome}\nEVENTO: {evento_nome}\nTEMPO: {tempo_restante} min"
    
    Label(top, text="⚠️ ATENÇÃO ⚠️", font=("Arial", 14, "bold"), fg="red").pack(pady=10)
    Label(top, text=msg, font=("Arial", 12), justify="center").pack(pady=10)
    
    frame_botoes = tk.Frame(top)
    frame_botoes.pack(pady=10)
    
    Button(frame_botoes, text="OK", command=top.destroy, font=("Arial", 10), width=10).pack(side=tk.LEFT, padx=10)
    
    Button(frame_botoes, text="Soneca (5 min)", 
           command=lambda: ativar_soneca(event_id, top), 
           font=("Arial", 10), bg="#f1c40f").pack(side=tk.LEFT, padx=10)

def verificar_todas_agendas():
    try:
        service = obter_servico_google()
        agora = datetime.datetime.now(datetime.timezone.utc)
        
        ids_para_remover = []
        for eid, tempo_volta in eventos_soneca.items():
            if agora >= tempo_volta:
                ids_para_remover.append(eid)
        
        for eid in ids_para_remover:
            del eventos_soneca[eid]
        
        calendar_list = service.calendarList().list().execute()
        agendas = calendar_list.get('items', [])

        try:
            minutos_alerta = int(entry_tempo.get())
        except:
            return "Erro: Insira um número válido."

        msgs = []
        
        for agenda in agendas:
            events_result = service.events().list(
                calendarId=agenda['id'], 
                timeMin=agora.isoformat(),
                maxResults=5, 
                singleEvents=True,
                orderBy='startTime'
            ).execute()
            
            events = events_result.get('items', [])

            for event in events:
                event_id = event['id']
                summary = event.get('summary', 'Evento sem título')
                start = event['start'].get('dateTime', event['start'].get('date'))
                
                if 'T' not in start:
                     continue

                unique_id = f"{agenda['id']}_{event_id}"

                if unique_id in eventos_soneca:
                    continue

                hora_evento = datetime.datetime.fromisoformat(start.replace('Z', '+00:00'))
                
                if hora_evento.tzinfo is None:
                    hora_evento = hora_evento.replace(tzinfo=datetime.timezone.utc)

                diferenca = hora_evento - agora
                min_restantes = int(diferenca.total_seconds() / 60)

                if 0 <= min_restantes <= minutos_alerta and unique_id not in eventos_notificados:
                    eventos_notificados.add(unique_id)
                    root.bell()
                    mensagem_voz = f"Atenção. O evento {summary} começa em {min_restantes} minutos na agenda de {agenda.get('summary')}"
                    falar_em_thread(mensagem_voz)
                    mostrar_notificacao(agenda.get('summary'), summary, min_restantes, unique_id)
                    msgs.append(f"Notificado: {summary}")

        if msgs:
            return " | ".join(msgs)
        return "Monitorando..."

    except Exception as e:
        print(e)
        return f"Erro: {str(e)[:50]}"

def iniciar_monitoramento():
    status = verificar_todas_agendas()
    label_status.config(text=f"Status: {status}")
    root.after(30000, iniciar_monitoramento)

root = tk.Tk()
root.title("Notificador com Voz")
root.geometry("400x250")
root.attributes("-topmost", True)

tk.Label(root, text="Avisar quantos minutos antes?", font=("Arial", 10, "bold")).pack(pady=10)
entry_tempo = tk.Entry(root, justify='center', font=("Arial", 12))
entry_tempo.insert(0, "15")
entry_tempo.pack()

label_status = tk.Label(root, text="Status: Pronto para monitorar", wraplength=350)
label_status.pack(pady=20)

btn_iniciar = tk.Button(root, text="ATIVAR MONITOR COM VOZ", bg="#e67e22", fg="white", 
                        font=("Arial", 10, "bold"), command=iniciar_monitoramento, padx=20)
btn_iniciar.pack(pady=10)

root.mainloop()