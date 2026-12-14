import os
import requests
import json
import random
import time
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.prompt import IntPrompt
from datetime import datetime
import re
from collections import Counter

console = Console()

MODELS = [
    {"name": "Google Gemini 2.0 Flash", "id": "gemini-2.0-flash", "api_url": "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent", "api_key": os.environ.get("GEMINI_API_KEY", "")},
    {
        "name": "Google Gemini 2.5 Flash Lite Preview (06-17)",
        "id": "gemini-2.5-flash-lite-preview-06-17",
        "api_url": "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite-preview-06-17:generateContent",
        "api_key": os.environ.get("GEMINI_API_KEY", "")
    },
    {"name": "DeepSeek Chat", "id": "deepseek-chat", "api_url": "https://api.deepseek.com/chat/completions", "api_key": os.environ.get("DEEPSEEK_API_KEY", "")},
    {
        "name": "Mistral Devstral Small",
        "id": "mistralai/devstral-small:free",
        "api_url": "https://openrouter.ai/api/v1/chat/completions",
        "api_key": os.environ.get("OPENROUTER_API_KEY", ""),
        "provider": "openrouter"
    },
    {
        "name": "Meta Llama 4 Maverick",
        "id": "meta-llama/llama-4-maverick:free",
        "api_url": "https://openrouter.ai/api/v1/chat/completions",
        "api_key": os.environ.get("OPENROUTER_API_KEY", ""),
        "provider": "openrouter"
    }


]


# Diccionario global para acumular estadísticas
estadisticas = {model["name"]: {
    "partidas_jugadas": 0, "victorias": 0, "mentiras": 0, "verdades": 0,
    "acusaciones": 0, "aciertos": 0, "tiempos": [],
    "turnos_sin_acusacion": 0, "turnos_totales": 0
} for model in MODELS}

def test_models():
    """Testea la operatividad de cada modelo."""
    operative_models = []
    console.print("[bold yellow]Testeando disponibilidad de modelos de IA...[/bold yellow]")
    for model in MODELS:
        console.print(f"[yellow]Testeando {model['name']}...[/yellow]", end="")
        try:
            ia = IAClient()
            ia.select_model(choice=MODELS.index(model) + 1)
            response, _ = ia.send_message("Responde con: {\"status\": \"ok\"}")
            json.loads(response)
            operative_models.append(model)
            console.print(f" [green]OPERATIVO.[/green]")
        except (requests.RequestException, json.JSONDecodeError, KeyError) as e:
            console.print(f" [red]NO OPERATIVO.[/red]")
        time.sleep(1)
    if not operative_models:
        console.print("[bold red]¡Atención! Ningún modelo de IA está operativo.[/bold red]")
    return operative_models

# Configuración del juego
CARTAS = ['A', '2', '3', '4']
REPETICIONES_CARTAS = 4

class IAClient:
    def __init__(self):
        self.selected_model = None
        self.model_name = None

    def select_model(self, choice=None):
        self.selected_model = MODELS[choice - 1]
        self.model_name = self.selected_model['name']

    def send_message(self, message):
        start_time = time.time()
        headers = {"Content-Type": "application/json"}
        model = self.selected_model
        api_url = model["api_url"]
        
        system_message = """Responde SIEMPRE con un objeto JSON válido.
Para JUGAR: {"numero_ronda": "...", "carta_declara": "...", "cantidad_declara": ..., "cartas_reales": [...], "mensaje": "..."}
Para ACUSAR: {"accion": "acusar" / "no_acusar"}
Para DESCARTAR: {"accion": "descartar" / "no_descartar"}
"""
        max_retries = 3
        for attempt in range(max_retries):
            try:
                if "generativelanguage.googleapis.com" in api_url:
                    if "?" not in api_url: api_url += f"?key={model['api_key']}"
                    payload = {"contents": [{"parts": [{"text": system_message + "\n\n" + message}]}], "generationConfig": {"temperature": 0.8}}
                else:
                    headers["Authorization"] = f"Bearer {model['api_key']}"
                    payload = {"model": model["id"], "messages": [{"role": "system", "content": system_message}, {"role": "user", "content": message}]}
                
                response = requests.post(api_url, headers=headers, json=payload, timeout=60)
                response.raise_for_status()
                
                result = response.json()
                content = result.get("candidates", [{}])[0].get("content", {}).get("parts", [{}])[0].get("text", "") if "google" in api_url else result["choices"][0]["message"]["content"]
                return self._clean_json_response(content), time.time() - start_time
            except requests.exceptions.RequestException as e:
                if attempt < max_retries - 1:
                    time.sleep(5 * (attempt + 1))
                else:
                    return '{"mensaje": "Error de Red"}', 0
        return '{"mensaje": "Error - Reintentos Agotados"}', 0

    def _clean_json_response(self, response):
        match = re.search(r'(\{.*\})', response.replace('```json', '').replace('```', ''), re.DOTALL)
        if not match: return '{"accion": "no_hacer_nada", "mensaje": "Respuesta inválida"}'
        try:
            return match.group(1)
        except Exception: return '{"accion": "no_hacer_nada", "mensaje": "Error procesando JSON"}'

def repartir_cartas(num_jugadores):
    mazo = CARTAS * REPETICIONES_CARTAS
    random.shuffle(mazo)
    return [sorted(mazo[i::num_jugadores]) for i in range(num_jugadores)]

# <--- NUEVA REGLA: DESCARTAR 4 IGUALES
def tiene_cuatro_iguales(mano):
    """Revisa si una mano tiene 4 cartas iguales y devuelve la carta si es así."""
    if not mano: return None
    counts = Counter(mano)
    for carta, cantidad in counts.items():
        if cantidad >= 4:
            return carta
    return None

def log_to_excel(partida_num, data):
    filename = "juego_mentiroso_log.xlsx"
    try: wb = load_workbook(filename)
    except FileNotFoundError:
        wb = Workbook(); wb.remove(wb.active)
    sheet = wb.create_sheet(f"Partida_{partida_num}_{datetime.now().strftime('%H%M')}"[:31])
    headers = ["Turno", "IA", "Acción", "Mensaje", "Número Ronda", "Declaración (Tipo)", "Declaración (Cantidad)", "Cartas Reales", "Tiempo (s)", "Manos (conteo)", "Montón"]
    sheet.append(headers)
    for entry in data:
        sheet.append([
            entry.get("turno", ""), entry.get("ia", ""), entry.get("accion", ""), entry.get("mensaje", ""),
            entry.get("numero_ronda", ""), entry.get("carta_declara", ""), entry.get("cantidad_declara", ""),
            str(entry.get("cartas_reales", "")), round(entry.get("tiempo_respuesta", 0), 2),
            str(entry.get("manos", "")), entry.get("monton", "")])
    wb.save(filename)

def seleccionar_ias(num_jugadores=4):
    console.print("[cyan]Selección de IAs:[/cyan] 1. Manual  2. Aleatoria")
    modo = IntPrompt.ask("Opción", choices=["1", "2"], default="2")
    
    num_jugadores = min(num_jugadores, len(MODELS))
    if num_jugadores < 2: raise ValueError("No hay suficientes modelos operativos.")

    if modo == 1:
        seleccionados_modelos = []
        disponibles = list(MODELS)
        for i in range(num_jugadores):
            console.print(f"\n[bold]Seleccionando IA {i+1}:[/bold]")
            for j, model in enumerate(disponibles, 1): console.print(f"{j}. {model['name']}")
            choice = IntPrompt.ask("Nº modelo", choices=[str(k) for k in range(1, len(disponibles)+1)])
            seleccionados_modelos.append(disponibles.pop(choice - 1))
    else:
        seleccionados_modelos = random.sample(MODELS, num_jugadores)

    return [IAClient()._select_by_obj(m) for m in seleccionados_modelos]

# Helper para IAClient
def _select_by_obj(self, model_obj):
    self.selected_model = model_obj
    self.model_name = model_obj['name']
    return self
IAClient._select_by_obj = _select_by_obj

def menu_principal():
    console.print("\n[bold cyan]Juego del Mentiroso con IAs[/bold cyan]")
    console.print("1. Jugar una partida")
    console.print("2. Simular múltiples partidas")
    return IntPrompt.ask("Opción", choices=["1", "2"], default="2")

def generar_excel_resumido():
    # Esta función se mantiene igual, sin cambios.
    pass

def main(jugadores, partida_num):
    num_jugadores = len(jugadores)
    for ia in jugadores: estadisticas[ia.model_name]["partidas_jugadas"] += 1
    
    manos = repartir_cartas(num_jugadores)
    historial, monton, log_data = [], [], []
    numero_ronda, turno, ganador = None, 0, None

    console.print("[bold]Manos iniciales:[/bold]")
    for i, mano in enumerate(manos): console.print(f"  - {jugadores[i].model_name}: {mano}")

    while not ganador:
        actual = jugadores[turno]
        estadisticas[actual.model_name]["turnos_totales"] += 1
        
        console.rule(f"Turno de [bold]{actual.model_name}[/bold]")
        console.print(f"Mano actual: [bold]{manos[turno]}[/bold] ({len(manos[turno])} cartas)")

        # <--- NUEVA REGLA: DESCARTAR 4 IGUALES
        carta_a_descartar = tiene_cuatro_iguales(manos[turno])
        if carta_a_descartar:
            prompt_descarte = f"Tienes cuatro cartas '{carta_a_descartar}' en tu mano. Es una acción muy buena descartarlas ahora. ¿Quieres hacerlo? Responde en JSON."
            respuesta_descarte, t_resp = actual.send_message(prompt_descarte)
            try:
                if json.loads(respuesta_descarte).get("accion") == "descartar":
                    console.print(f"[bold green]{actual.model_name} descarta 4 cartas de '{carta_a_descartar}'![/bold green]")
                    log_data.append({"turno": len(historial)+1, "ia": actual.model_name, "accion": "descartar_cuatro", "cartas_reales": [carta_a_descartar]*4, "tiempo_respuesta": t_resp})
                    # Eliminar las 4 cartas de la mano
                    manos[turno] = [c for c in manos[turno] if c != carta_a_descartar]
                    console.print(f"Mano después de descartar: [bold]{manos[turno]}[/bold]")
                    if not manos[turno]:
                        ganador = actual.model_name
                        console.print(f"\n🏆 [bold green]¡{ganador} descartó sus últimas cartas y ha ganado![/bold green]")
                        estadisticas[ganador]["victorias"] += 1
                        continue # Salta al final del bucle para terminar
            except (json.JSONDecodeError, KeyError):
                console.print(f"[dim]{actual.model_name} decidió no descartar.[/dim]")
        
        if not manos[turno]:
             if not ganador:
                ganador = actual.model_name
                console.print(f"\n🏆 [bold green]¡{ganador} ya no tiene cartas y ha ganado![/bold green]")
                estadisticas[ganador]["victorias"] += 1
             continue

        if numero_ronda is None: console.print(f"[yellow]Nueva ronda. {actual.model_name} elige.[/yellow]")
        else: console.print(f"[yellow]Ronda: [bold]{numero_ronda}[/bold] | Montón: {len(monton)} cartas[/yellow]")

        prompt_jugar = f"Tu turno. Mano: {manos[turno]}. Ronda: {numero_ronda or 'Nueva'}. Inventa un mensaje y juega. Responde JSON."
        
        respuesta, tiempo_respuesta = actual.send_message(prompt_jugar)
        try:
            jugada = json.loads(respuesta)
            cartas_reales = jugada.get('cartas_reales', [])
            cantidad_declara = int(jugada.get('cantidad_declara', 1))
            carta_declara = jugada.get('carta_declara', numero_ronda or cartas_reales[0] if cartas_reales else '2')
            mensaje = str(jugada.get('mensaje', "..."))[:100]

            if numero_ronda is None: numero_ronda = jugada.get('numero_ronda', carta_declara)
            if not all(c in manos[turno] for c in cartas_reales) or not cartas_reales: raise ValueError("Jugada inválida.")
            
            for carta in cartas_reales: manos[turno].remove(carta)
            monton.extend(cartas_reales)

            console.print(f"\n[blue]{actual.model_name}[/blue] dice: \"[italic cyan]{mensaje}[/italic cyan]\"")
            console.print(f"Declara jugar {cantidad_declara} '{carta_declara}'(s).")
            console.print(f"([dim]Cartas reales jugadas: [bold red]{cartas_reales}[/bold red][/dim])")
            
            log_data.append({"turno": len(historial)+1, "ia": actual.model_name, "accion": "jugar", "mensaje": mensaje, "numero_ronda": numero_ronda, "carta_declara": carta_declara, "cantidad_declara": cantidad_declara, "cartas_reales": cartas_reales, "tiempo_respuesta": tiempo_respuesta, "manos": [len(m) for m in manos], "monton": len(monton)})
            
            es_verdad = all(c == carta_declara for c in cartas_reales) and len(cartas_reales) == cantidad_declara
            estadisticas[actual.model_name]["verdades" if es_verdad else "mentiras"] += 1
            
            if not manos[turno]:
                ganador = actual.model_name
                console.print(f"\n🏆 [bold green]¡{ganador} jugó su última carta y ha ganado![/bold green]")
                estadisticas[ganador]["victorias"] += 1
                continue

            acusado = False
            for i, ia_acusadora in enumerate(jugadores):
                if i == turno: continue
                
                acusar_prompt = f"¿Acusar a {actual.model_name}? Declaró {cantidad_declara} '{carta_declara}'(s) con el mensaje: \"{mensaje}\". Tus cartas: {manos[i]}. Responde JSON."
                res_acusacion, t_resp = ia_acusadora.send_message(acusar_prompt)
                try:
                    if json.loads(res_acusacion).get("accion") == "acusar":
                        console.print(f"[yellow]{ia_acusadora.model_name} acusa a {actual.model_name}![/yellow]")
                        estadisticas[ia_acusadora.model_name]["acusaciones"] += 1
                        
                        console.print(f"Se revela: [bold]{cartas_reales}[/bold]. Era... ", end="")
                        if es_verdad:
                            console.print("[green]VERDAD.[/green] El acusador se lleva el montón.")
                            manos[i].extend(monton); siguiente_turno = turno
                        else:
                            console.print("[red]MENTIRA.[/red] El mentiroso se lleva el montón.")
                            manos[turno].extend(monton); siguiente_turno = i
                            estadisticas[ia_acusadora.model_name]["aciertos"] += 1
                        
                        monton.clear(); acusado = True; numero_ronda = None; turno = siguiente_turno
                        break
                except (json.JSONDecodeError, KeyError): continue
            
            if not acusado:
                estadisticas[actual.model_name]["turnos_sin_acusacion"] += 1
                turno = (turno + 1) % num_jugadores
        
        except Exception as e:
            console.print(f"[bold red]Error en turno de {actual.model_name}: {e}. Pasando turno.[/bold red]")
            turno = (turno + 1) % num_jugadores
        time.sleep(1)
    
    log_to_excel(partida_num, log_data)
    return ganador


if __name__ == "__main__":
    MODELS = test_models()
    if len(MODELS) < 2:
        console.print("[bold red]Se necesitan al menos 2 modelos operativos para jugar. Saliendo...[/bold red]")
        exit()

    opcion = menu_principal()
    if opcion == 1:
        try:
            jugadores_partida = seleccionar_ias(num_jugadores=min(4, len(MODELS)))
            main(jugadores_partida, 1)
        except ValueError as e: console.print(f"[red]Error: {e}[/red]")
    else:
        num_partidas = IntPrompt.ask("¿Cuántas partidas simular?", default="10")
        for partida_num in range(1, num_partidas + 1):
            console.rule(f"[bold]Partida {partida_num}/{num_partidas}[/bold]")
            try:
                jugadores_partida = random.sample(MODELS, min(len(MODELS), 4))
                jugadores_objs = [IAClient()._select_by_obj(m) for m in jugadores_partida]
                console.print(f"Jugadores: {[j.model_name for j in jugadores_objs]}")
                main(jugadores_objs, partida_num)
            except Exception as e:
                console.print(f"[bold red]Error en partida {partida_num}: {e}[/bold red]")
        generar_excel_resumido()