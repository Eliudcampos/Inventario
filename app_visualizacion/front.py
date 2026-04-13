import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
from datetime import datetime
import logging
import re
import psycopg2
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
import threading
from utils import normalizar_procesador, normalizar_almacenamiento

logger = logging.getLogger(__name__)
APP_VERSION = '1.1'
APP_TITULO = 'Sistema de Inventario de Equipos — Visualización'
MENSAJE_SOLO_LECTURA = (
    'Esta versión es solo para visualizar datos del inventario.\n\n'
    'Puede consultar equipos, configurar columnas y exportar a Excel,\n'
    'pero no permite crear, editar ni eliminar registros.'
)

# Constantes para opciones de listas

TIPOS_EQUIPO = [
    "Computador de escritorio",
    "Computador portatil",
    "Computador All in one"
]

ANTIVIRUS = [
    "Sí",
    "No"
]

SISTEMAS_OPERATIVOS = [
    "Windows XP",
    "Windows Vista",
    "Windows 7",
    "Windows 8",
    "Windows 8.1",
    "Windows 10",
    "Windows 11",
    "Linux",
    "macOS"
]

WINSOWS_LICENCIADO = [
    "Sí",
    "No"
]

VERSION_OFFICE = [
    "Office 2010",
    "Office 2013",
    "Office 2016",
    "Office 2019",
    "Office 365",
    "No tiene Office"
]

Dominio = [
    "Sí",
    "No"
]

CONECTIVIDAD = [
    "No cuenta con conexión",
    "Cableada",
    "Wifi"
]

USABILIDAD_OPCIONES = [
    "Funcional",
    "Presenta fallas",
    "Funcionamiento limitado",
    "Obsoleto",
    "No funcional"
]

ESTADO_FISICO = [
    "En perfecto estado",
    "Presenta daños menores",
    "Presenta daños mayores",
    "No funcional"
]

TIENE_PLACA_OPCIONES = [
    "Sí",
    "No"
]

TIPO_USUARIO = [
    "Ofimatica",
    "Misional",
    "Diseño",
    "Atencion ciudadano"
]

USO_EQUIPO = [
    "Alto",
    "Medio",
    "Bajo"
]

CRITICIDAD = [
    "Si",
    "No"
]

PERTENECE_ALCALDIA = [
    "Sí",
    "No"
]

OFFICE_LICENCIADO = [
    "Sí",
    "No"
]


class AutocompleteEntry(ttk.Entry):
    """
    Entry con lista de sugerencias flotante.
    - Muestra coincidencias mientras se escribe SIN robar el foco.
    - Navegación con ↑/↓ desde el Entry resalta opciones sin mover el foco.
    - Click, Enter o ↵ en una sugerencia la selecciona.
    - Escape cierra la lista.
    - FocusOut solo cierra si el foco NO fue al popup.
    - Al cerrar aplica normalizar_fn automáticamente.
    """

    def __init__(self, master, textvariable, sugerencias=None,
                 normalizar_fn=None, colors=None, **kwargs):
        super().__init__(master, textvariable=textvariable, **kwargs)
        self._var          = textvariable
        self._todas        = list(sugerencias or [])
        self._normalizar   = normalizar_fn
        self._colors       = colors or {}
        self._popup        = None
        self._listbox      = None
        self._ignore_trace = False
        self._cursor       = -1   # índice resaltado actualmente

        self._var.trace_add('write', self._on_write)
        self.bind('<FocusOut>', self._on_focus_out)
        self.bind('<Escape>',   lambda e: self._cerrar_popup())
        self.bind('<Down>',     self._nav_abajo)
        self.bind('<Up>',       self._nav_arriba)
        self.bind('<Return>',   self._on_enter_entry)

    # ── API pública ────────────────────────────────────────────────────
    def set_sugerencias(self, lista):
        self._todas = list(lista or [])

    # ── Helpers internos ───────────────────────────────────────────────
    def _foco_en_popup(self):
        """True si el widget que tiene el foco pertenece al popup."""
        try:
            w = self.focus_get()
            if w is None or self._popup is None:
                return False
            # Comprueba si w es el popup o descendiente de él
            return str(w).startswith(str(self._popup))
        except Exception:
            return False

    def _normalizar_valor(self):
        """Aplica normalizar_fn al valor actual si cambió."""
        if not self._normalizar:
            return
        valor = self._var.get().strip()
        if not valor:
            return
        normalizado = self._normalizar(valor)
        if normalizado and normalizado != valor:
            self._ignore_trace = True
            self._var.set(normalizado)
            self._ignore_trace = False

    # ── Trace ─────────────────────────────────────────────────────────
    def _on_write(self, *_):
        if self._ignore_trace:
            return
        self._cursor = -1
        self.after(0, self._actualizar_popup)

    # ── FocusOut ──────────────────────────────────────────────────────
    def _on_focus_out(self, event):
        # Esperar un ciclo para saber a dónde fue el foco
        self.after(50, self._check_focus_out)

    def _check_focus_out(self):
        if self._foco_en_popup():
            return   # El foco está en el popup → no cerrar
        self._normalizar_valor()
        self._cerrar_popup()

    # ── Navegación con teclado desde el Entry ─────────────────────────
    def _nav_abajo(self, event):
        """↓ resalta la siguiente sugerencia sin mover el foco."""
        if not self._listbox or not self._popup:
            self.after(0, self._actualizar_popup)
            return 'break'
        size = self._listbox.size()
        if size == 0:
            return 'break'
        self._cursor = min(self._cursor + 1, size - 1)
        self._resaltar(self._cursor)
        return 'break'

    def _nav_arriba(self, event):
        """↑ resalta la sugerencia anterior sin mover el foco."""
        if not self._listbox:
            return 'break'
        if self._cursor <= 0:
            self._cursor = -1
            self._listbox.selection_clear(0, 'end')
            return 'break'
        self._cursor -= 1
        self._resaltar(self._cursor)
        return 'break'

    def _resaltar(self, index):
        """Marca visualmente un ítem sin mover el foco del Entry."""
        self._listbox.selection_clear(0, 'end')
        self._listbox.selection_set(index)
        self._listbox.activate(index)
        self._listbox.see(index)

    def _on_enter_entry(self, event):
        """Enter confirma el ítem resaltado o el primero disponible."""
        if self._listbox and self._listbox.size() > 0:
            idx = self._cursor if self._cursor >= 0 else 0
            self._seleccionar(idx)
            return 'break'

    # ── Popup ──────────────────────────────────────────────────────────
    def _actualizar_popup(self):
        texto = self._var.get().strip().upper()
        if not texto:
            self._cerrar_popup()
            return
        filtradas = [s for s in self._todas if texto in s.upper()]
        if not filtradas:
            self._cerrar_popup()
            return
        self._abrir_popup(filtradas)

    def _abrir_popup(self, items):
        C      = self._colors
        bg     = C.get('entry_bg', '#FFFFFF')
        fg     = C.get('text',     '#2C3E50')
        sel_bg = C.get('primary',  '#3B5998')
        sel_fg = C.get('white',    '#FFFFFF')
        border = C.get('border',   '#D5D8DC')

        self.update_idletasks()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = self.winfo_width()
        h = min(8, len(items))

        if self._popup is None or not self._popup.winfo_exists():
            self._popup = tk.Toplevel(self)
            self._popup.wm_overrideredirect(True)
            self._popup.wm_attributes('-topmost', True)
            # Si el usuario hace click fuera, cerrar
            self._popup.bind('<FocusOut>', self._on_popup_focus_out)

            frame = tk.Frame(self._popup, bg=border, bd=1, relief='solid')
            frame.pack(fill='both', expand=True)

            sb = tk.Scrollbar(frame, orient='vertical')
            self._listbox = tk.Listbox(
                frame,
                yscrollcommand=sb.set,
                bg=bg, fg=fg,
                selectbackground=sel_bg,
                selectforeground=sel_fg,
                font=('Segoe UI', 9),
                relief='flat', bd=0,
                activestyle='dotbox',
                exportselection=False,
                height=h,
                takefocus=0,   # ← no acepta foco por Tab
            )
            sb.config(command=self._listbox.yview)
            self._listbox.pack(side='left', fill='both', expand=True)
            sb.pack(side='right', fill='y')

            self._listbox.bind('<ButtonRelease-1>', self._on_listbox_click)
            self._listbox.bind('<Double-1>',        self._on_listbox_click)
            # Redirigir teclas al Entry para no perder el foco
            self._listbox.bind('<Key>',             self._on_listbox_key)

        # Actualizar items
        self._listbox.delete(0, 'end')
        for item in items:
            self._listbox.insert('end', item)
        self._listbox.config(height=h)
        self._popup.geometry(f'{w}x{h * 20 + 4}+{x}+{y}')

        # Restaurar resaltado si el cursor sigue siendo válido
        if 0 <= self._cursor < self._listbox.size():
            self._resaltar(self._cursor)

    def _on_popup_focus_out(self, event):
        self.after(50, self._check_focus_out)

    def _cerrar_popup(self):
        if self._popup and self._popup.winfo_exists():
            self._popup.destroy()
        self._popup   = None
        self._listbox = None
        self._cursor  = -1

    def _seleccionar(self, index):
        if self._listbox and 0 <= index < self._listbox.size():
            valor = self._listbox.get(index)
            self._ignore_trace = True
            self._var.set(valor)
            self._ignore_trace = False
        self._cerrar_popup()
        self.focus_set()
        self.icursor('end')

    # ── Handlers listbox ──────────────────────────────────────────────
    def _on_listbox_click(self, event):
        # Calcular el índice por posición Y del click
        idx = self._listbox.nearest(event.y)
        if idx >= 0:
            self._seleccionar(idx)

    def _on_listbox_key(self, event):
        """Redirige pulsaciones de tecla al Entry para no perder el foco."""
        if event.keysym == 'Return':
            sel = self._listbox.curselection()
            idx = sel[0] if sel else (self._cursor if self._cursor >= 0 else 0)
            self._seleccionar(idx)
            return 'break'
        if event.keysym == 'Escape':
            self._cerrar_popup()
            self.focus_set()
            return 'break'
        if event.keysym == 'Up':
            self._nav_arriba(event)
            return 'break'
        if event.keysym == 'Down':
            self._nav_abajo(event)
            return 'break'
        # Cualquier otra tecla → redirigir al Entry
        if event.char and event.char.isprintable():
            self.focus_set()
            self.insert('end', event.char)
            return 'break'
        if event.keysym == 'BackSpace':
            self.focus_set()
            pos = self.index('end')
            if pos > 0:
                self.delete(pos - 1, 'end')
            return 'break'


# ══════════════════════════════════════════════════════════════════════
# Widget de almacenamiento con filas tipo + número + unidad
# ══════════════════════════════════════════════════════════════════════

TIPOS_ALMACENAMIENTO = ['', 'SSD', 'HDD', 'NVMe', 'eMMC']   # '' = vacío por defecto
NUMEROS_COMUNES      = ['128', '240', '256', '480', '500', '512',
                        '1', '2', '4', '8']
UNIDADES_CAP         = ['', 'GB', 'TB']                       # '' = vacío por defecto

_RE_CAP = re.compile(r'^(\d+(?:[.,]\d+)?)\s*(TB|GB|MB)$', re.IGNORECASE)
_ALIAS_TIPO_W = {'NVME': 'NVMe', 'EMMC': 'eMMC',
                 'SSD': 'SSD', 'HDD': 'HDD'}


def _cap_split(texto):
    """
    Separa '500GB' → ('500', 'GB'), '1TB' → ('1', 'TB').
    Devuelve ('', '') si no reconoce.
    """
    m = _RE_CAP.match(str(texto).strip())
    if not m:
        return ('', '')
    num = m.group(1).replace(',', '.')
    if num.endswith('.0'):
        num = num[:-2]
    return (num, m.group(2).upper())


class AlmacenamientoWidget(ttk.Frame):
    """
    Widget para ingresar una o varias unidades de almacenamiento.

    Cada fila tiene:
      ┌──────────┐  ┌──────────────┐  ┌──────┐  ┌───┐
      │  (vacío)▾│  │  500     ▾   │  │  ▾   │  │ ✕ │
      └──────────┘  └──────────────┘  └──────┘  └───┘
      Tipo            Número            Unidad    Quitar

    Reglas:
      - Todo vacío              → None (caso especial permitido)
      - Número sin tipo/unidad  → get_errores() devuelve descripción del problema
      - Tipo sin número         → get_errores() devuelve descripción del problema
      - Completo                → 'SSD 500GB' / 'SSD 1TB, HDD 1TB'

    [＋ Agregar unidad]
    """

    def __init__(self, master, colors=None, **kwargs):
        super().__init__(master, **kwargs)
        self._colors = colors or {}
        self._filas  = []
        self._construir_ui()

    # ── UI ─────────────────────────────────────────────────────────────
    def _construir_ui(self):
        self._contenedor = ttk.Frame(self, style='White.TFrame')
        self._contenedor.pack(fill='x', expand=True)

        self._btn_agregar = ttk.Button(
            self, text='＋ Agregar unidad',
            style='Secondary.TButton',
            command=self._agregar_fila)
        self._btn_agregar.pack(anchor='w', pady=(3, 0))

        self._agregar_fila()   # fila inicial vacía

    def _agregar_fila(self, tipo='', numero='', unidad=''):
        fila = ttk.Frame(self._contenedor, style='White.TFrame')
        fila.pack(fill='x', pady=1)

        tipo_var = tk.StringVar(value=tipo)
        num_var  = tk.StringVar(value=numero)
        uni_var  = tk.StringVar(value=unidad)

        # ── Selector de tipo (readonly, vacío por defecto) ────────────
        cb_tipo = ttk.Combobox(fila, textvariable=tipo_var,
                               values=TIPOS_ALMACENAMIENTO,
                               state='readonly', width=6)
        cb_tipo.pack(side='left', padx=(0, 3))
        cb_tipo.bind('<MouseWheel>', lambda e: 'break')

        # ── Número (editable con sugerencias) ─────────────────────────
        cb_num = ttk.Combobox(fila, textvariable=num_var,
                              values=NUMEROS_COMUNES,
                              state='normal', width=6)
        cb_num.pack(side='left', padx=(0, 2))
        cb_num.bind('<MouseWheel>', lambda e: 'break')
        vcmd = (fila.register(self._validar_numero), '%P')
        cb_num.configure(validate='key', validatecommand=vcmd)

        # ── Selector de unidad (readonly, vacío por defecto) ──────────
        cb_uni = ttk.Combobox(fila, textvariable=uni_var,
                              values=UNIDADES_CAP,
                              state='readonly', width=4)
        cb_uni.pack(side='left', padx=(0, 4))
        cb_uni.bind('<MouseWheel>', lambda e: 'break')

        # ── Botón eliminar ────────────────────────────────────────────
        btn_del = ttk.Button(fila, text='✕', width=2,
                             style='Danger.TButton',
                             command=lambda f=fila: self._quitar_fila(f))
        btn_del.pack(side='left')

        self._filas.append((tipo_var, num_var, uni_var, fila))
        self._sync_botones()

    @staticmethod
    def _validar_numero(valor):
        """Permite solo dígitos, punto y coma."""
        return valor == '' or re.match(r'^[\d.,]*$', valor) is not None

    def _quitar_fila(self, fila_frame):
        self._filas = [f for f in self._filas if f[3] is not fila_frame]
        fila_frame.destroy()
        self._sync_botones()

    def _sync_botones(self):
        """Muestra/oculta ✕ según número de filas."""
        solo_una = len(self._filas) == 1
        for *_, fila in self._filas:
            for w in fila.winfo_children():
                if isinstance(w, ttk.Button) and '✕' in w.cget('text'):
                    if solo_una:
                        w.pack_forget()
                    else:
                        if not w.winfo_ismapped():
                            w.pack(side='left')

    # ── API pública ────────────────────────────────────────────────────
    def get_errores(self):
        """
        Devuelve lista de strings con problemas encontrados en las filas.
        Fila completamente vacía  → se ignora, no es error.
        Cualquier fila incompleta → error (falta número, tipo o unidad).
        Lista vacía → sin errores.
        """
        errores = []
        for i, (tipo_var, num_var, uni_var, _) in enumerate(self._filas, 1):
            tipo = tipo_var.get().strip()
            num  = num_var.get().strip()
            uni  = uni_var.get().strip()
            etiqueta = f"Unidad {i}" if len(self._filas) > 1 else "Almacenamiento"

            # Fila completamente vacía → permitida, no es error
            if not tipo and not num and not uni:
                continue

            # Fila completamente llena → correcta
            if tipo and num and uni:
                continue

            # Cualquier combinación incompleta → error
            faltantes = []
            if not tipo: faltantes.append("tipo (SSD, HDD…)")
            if not num:  faltantes.append("cantidad")
            if not uni:  faltantes.append("unidad (GB o TB)")

            lo_que_hay = []
            if tipo: lo_que_hay.append(f"tipo={tipo}")
            if num:  lo_que_hay.append(f"cantidad={num}")
            if uni:  lo_que_hay.append(f"unidad={uni}")

            hay_str = ', '.join(lo_que_hay) if lo_que_hay else 'nada'
            falta_str = ', '.join(faltantes)
            errores.append(
                f"{etiqueta}: datos incompletos ({hay_str}) — falta: {falta_str}."
            )

        return errores

    def get_value(self):
        """
        Devuelve el string normalizado o None.
        - Completo (tipo + número + unidad): 'SSD 500GB' / 'SSD 1TB, HDD 1TB'
        - Cualquier otra combinación incompleta: None
        """
        partes = []
        for tipo_var, num_var, uni_var, _ in self._filas:
            tipo = tipo_var.get().strip()
            num  = num_var.get().strip().replace(',', '.')
            uni  = uni_var.get().strip()

            # Solo se guarda si los 3 campos están completos
            if tipo and num and uni:
                if num.endswith('.0'):
                    num = num[:-2]
                partes.append(f'{tipo} {num}{uni}')
            # Cualquier combinación incompleta se ignora → None

        return ', '.join(partes) if partes else None

    def set_value(self, valor):
        """Parsea 'SSD 1TB, HDD 1TB' o 'SSD' y reconstruye las filas."""
        for *_, f in self._filas:
            f.destroy()
        self._filas.clear()

        if not valor or not str(valor).strip():
            self._agregar_fila()
            return

        partes = [p.strip() for p in str(valor).split(',') if p.strip()]
        for parte in partes:
            m = re.match(
                r'^(SSD|HDD|NVMe|eMMC|NVME|EMMC)\s+(\d+(?:[.,]\d+)?)(TB|GB|MB)$',
                parte, re.IGNORECASE)
            if m:
                tipo = _ALIAS_TIPO_W.get(m.group(1).upper(), m.group(1))
                num  = m.group(2).replace(',', '.')
                if num.endswith('.0'):
                    num = num[:-2]
                uni  = m.group(3).upper()
                self._agregar_fila(tipo=tipo, numero=num, unidad=uni)
            else:
                # Valor que solo tenía tipo (ej: "SSD" guardado antes)
                # → cargar el tipo para que sea visible, pero número/unidad vacíos
                tipo_solo = _ALIAS_TIPO_W.get(parte.strip().upper(), parte.strip())
                if tipo_solo in TIPOS_ALMACENAMIENTO and tipo_solo:
                    self._agregar_fila(tipo=tipo_solo, numero='', unidad='')
                else:
                    self._agregar_fila()   # fila vacía para valor desconocido

        if not self._filas:
            self._agregar_fila()
        self._sync_botones()

    def limpiar(self):
        """Resetea a una sola fila vacía."""
        for *_, f in self._filas:
            f.destroy()
        self._filas.clear()
        self._agregar_fila()




class InventarioGUI:
    """Interfaz gráfica para el sistema de inventario"""

    # ── Paleta Light ────────────────────────────────────────────────────
    PALETTE_LIGHT = {
        'bg':               '#F5F6FA',
        'bg_dark':          '#E8EAF0',
        'sidebar':          '#FFFFFF',
        'primary':          '#3B5998',
        'primary_dark':     '#2D4373',
        'primary_light':    '#6B8CFF',
        'accent':           '#27AE60',
        'accent_dark':      '#1E8449',
        'danger':           '#E74C3C',
        'danger_dark':      '#C0392B',
        'warning':          '#F39C12',
        'text':             '#2C3E50',
        'text_secondary':   '#7F8C8D',
        'border':           '#D5D8DC',
        'white':            '#FFFFFF',
        'row_odd':          '#FAFBFF',
        'row_even':         '#EEF1FB',
        'row_selected':     '#C8D4F0',
        'section_header':   '#3B5998',
        'section_header_text': '#FFFFFF',
        'toolbar_bg':       '#2D4373',
        'toolbar_btn':      '#3B5998',
        'toolbar_btn_hover':'#4A6FA5',
        'toolbar_text':     '#FFFFFF',
        'title_bg':         '#1E2D5A',
        'listbox_bg':       '#FFFFFF',
        'listbox_sel':      '#6B8CFF',
        'entry_bg':         '#FFFFFF',
        'canvas_bg':        '#FFFFFF',
        'section_bg':       '#E8EAF0',
    }

    # ── Paleta Dark ─────────────────────────────────────────────────────
    PALETTE_DARK = {
        'bg':               '#1E1E2E',
        'bg_dark':          '#181825',
        'sidebar':          '#252535',
        'primary':          '#7B9FD4',
        'primary_dark':     '#5A7BAD',
        'primary_light':    '#A4C0E8',
        'accent':           '#2ECC71',
        'accent_dark':      '#27AE60',
        'danger':           '#E74C3C',
        'danger_dark':      '#C0392B',
        'warning':          '#F39C12',
        'text':             '#CDD6F4',
        'text_secondary':   '#A6ADC8',
        'border':           '#45475A',
        'white':            '#252535',
        'row_odd':          '#2A2A3E',
        'row_even':         '#232334',
        'row_selected':     '#4A5568',
        'section_header':   '#7B9FD4',
        'section_header_text': '#1E1E2E',
        'toolbar_bg':       '#11111B',
        'toolbar_btn':      '#313244',
        'toolbar_btn_hover':'#45475A',
        'toolbar_text':     '#CDD6F4',
        'title_bg':         '#11111B',
        'listbox_bg':       '#2A2A3E',
        'listbox_sel':      '#5A7BAD',
        'entry_bg':         '#2A2A3E',
        'canvas_bg':        '#252535',
        'section_bg':       '#181825',
    }

    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.modo_visualizacion = True
        self.version_app = APP_VERSION

        # Estado de modo oscuro
        self._dark_mode = False
        self.COLORS = self.PALETTE_LIGHT.copy()

        self.root.title(f"Sistema de Inventario de Equipos v{self.version_app} — Visualización")
        self.root.configure(bg=self.COLORS['bg'])

        # Cargar ícono para ventanas hijas (PhotoImage propagado desde root)
        self._icon_photo = getattr(self.root, '_icon_photo', None)

        # Maximizar ventana
        self.root.state('zoomed')

        # Configurar estilos visuales modernos
        self._configurar_estilos()

        # Variable para guardar el equipo seleccionado
        self.equipo_seleccionado = None

        # Diccionarios de datos (se poblarán en hilo)
        self.software_dict = {}
        self.software_ids_ordenados = []
        self.secretarias_dict = {}
        self._procesadores_lista = []   # sugerencias para AutocompleteEntry

        # Columnas visibles en la tabla (por defecto)
        self.columnas_visibles = {
            'placa':            True,
            'responsable':      True,
            'tipo':             True,
            'marca':            True,
            'secretaria':       True,
            'ubicacion':        True,
            'tipo_usuario':     False,
            'so':               False,
            'conectividad':     False,
            'estado_fisico':    False,
            # Columnas adicionales (ocultas por defecto)
            'tiene_placa':      False,
            'nombre_equipo':    False,
            'serial':           False,
            'usuario':          False,
            'procesador':       False,
            'ram':              False,
            'almacenamiento':   False,
            'grafica':          False,
            'mac':              False,
            'capacidades':      False,
            'windows_lic':      False,
            'version_office':   False,
            'office_lic':       False,
            'antivirus':        False,
            'software':         False,
            'oficina':          False,
            'piso':             False,
            'usabilidad':       False,
            'uso_equipo':       False,
            'criticidad':       False,
            'dominio':          False,
            'fecha_fab':        False,
            'pertenece':        False,
            'observaciones':    False,
        }

        # Texto de búsqueda activo
        self._busqueda_texto = ""
        # Caché de equipos cargados (para filtrar sin ir a BD)
        self._equipos_cache = []

        # Crear la interfaz
        self._crear_interfaz()

        # Cargar datos iniciales
        self.cargar_equipos()

    def _configurar_estilos(self):
        """Configura todos los estilos visuales de la aplicación"""
        C = self.COLORS
        self.style = ttk.Style()
        self.style.theme_use('clam')

        # Fondo general
        self.style.configure('TFrame', background=C['bg'])
        self.style.configure('White.TFrame', background=C['white'])
        self.style.configure('Sidebar.TFrame', background=C['sidebar'])

        # LabelFrames con aspecto de tarjeta
        self.style.configure('Card.TLabelframe',
            background=C['white'], borderwidth=1,
            relief='flat')
        self.style.configure('Card.TLabelframe.Label',
            font=('Segoe UI', 10, 'bold'),
            foreground=C['primary'],
            background=C['white'])

        # Mantener también el estilo por defecto para compatibilidad
        self.style.configure('TLabelframe', background=C['white'], borderwidth=1, relief='flat')
        self.style.configure('TLabelframe.Label',
            font=('Segoe UI', 10, 'bold'),
            foreground=C['primary'],
            background=C['white'])

        # Labels
        self.style.configure('TLabel',
            background=C['white'],
            font=('Segoe UI', 9),
            foreground=C['text'])
        self.style.configure('Hint.TLabel',
            background=C['white'],
            font=('Segoe UI', 8),
            foreground=C['text_secondary'])
        self.style.configure('Section.TLabel',
            background=C['bg_dark'],
            font=('Segoe UI', 9, 'bold'),
            foreground=C['primary'],
            padding=(4, 3))
        self.style.configure('Required.TLabel',
            background=C['white'],
            font=('Segoe UI', 9),
            foreground=C['text'])

        # Entries y Comboboxes — usar entry_bg y text para buen contraste en dark
        self.style.configure('TEntry',
            fieldbackground=C['entry_bg'],
            foreground=C['text'],
            insertcolor=C['text'],
            padding=4)
        self.style.configure('TCombobox',
            fieldbackground=C['entry_bg'],
            foreground=C['text'],
            selectbackground=C['row_selected'],
            selectforeground=C['text'],
            padding=4)
        self.style.map('TCombobox',
            fieldbackground=[('readonly', C['entry_bg'])],
            foreground=[('readonly', C['text'])],
            selectbackground=[('readonly', C['row_selected'])],
            selectforeground=[('readonly', C['text'])])

        # Botones base
        self.style.configure('TButton',
            font=('Segoe UI', 9),
            padding=(8, 5),
            relief='flat')

        # Botón primario (azul)
        self.style.configure('Primary.TButton',
            font=('Segoe UI', 9, 'bold'),
            foreground=C['white'],
            background=C['primary'],
            padding=(10, 6),
            relief='flat')
        self.style.map('Primary.TButton',
            background=[('active', C['primary_dark']), ('pressed', C['primary_dark'])],
            relief=[('pressed', 'flat')])

        # Botón éxito (verde)
        self.style.configure('Success.TButton',
            font=('Segoe UI', 9, 'bold'),
            foreground=C['white'],
            background=C['accent'],
            padding=(10, 6),
            relief='flat')
        self.style.map('Success.TButton',
            background=[('active', C['accent_dark']), ('pressed', C['accent_dark'])],
            relief=[('pressed', 'flat')])

        # Botón peligro (rojo)
        self.style.configure('Danger.TButton',
            font=('Segoe UI', 9, 'bold'),
            foreground=C['white'],
            background=C['danger'],
            padding=(10, 6),
            relief='flat')
        self.style.map('Danger.TButton',
            background=[('active', C['danger_dark']), ('pressed', C['danger_dark'])],
            relief=[('pressed', 'flat')])

        # Botón secundario (gris claro)
        self.style.configure('Secondary.TButton',
            font=('Segoe UI', 9),
            foreground=C['text'],
            background=C['bg_dark'],
            padding=(8, 5),
            relief='flat')
        self.style.map('Secondary.TButton',
            background=[('active', C['border']), ('pressed', C['border'])],
            relief=[('pressed', 'flat')])

        # Botón pequeño para refresh
        self.style.configure('Refresh.TButton',
            font=('Segoe UI', 8),
            foreground=C['primary'],
            background=C['bg'],
            padding=(3, 2),
            relief='flat')
        self.style.map('Refresh.TButton',
            background=[('active', C['bg_dark'])],
            relief=[('pressed', 'flat')])

        # Treeview
        self.style.configure('Treeview',
            font=('Segoe UI', 9),
            rowheight=26,
            fieldbackground=C['white'],
            background=C['white'],
            foreground=C['text'],
            borderwidth=0)
        self.style.configure('Treeview.Heading',
            font=('Segoe UI', 9, 'bold'),
            background=C['primary'],
            foreground=C['white'],
            padding=(5, 4),
            relief='flat')
        self.style.map('Treeview',
            background=[('selected', C['row_selected'])],
            foreground=[('selected', C['text'])])
        self.style.map('Treeview.Heading',
            background=[('active', C['primary_dark'])])

        # Scrollbars más delgadas y modernas
        self.style.configure('Vertical.TScrollbar',
            background=C['bg_dark'],
            troughcolor=C['bg'],
            borderwidth=0,
            arrowsize=12)
        self.style.configure('Horizontal.TScrollbar',
            background=C['bg_dark'],
            troughcolor=C['bg'],
            borderwidth=0,
            arrowsize=12)

    def _aplicar_icono(self, ventana):
        """Aplica el ícono de la aplicación a una ventana Toplevel sin estirar"""
        try:
            if self._icon_photo:
                ventana.iconphoto(False, self._icon_photo)
        except Exception:
            pass

    def _crear_interfaz(self):
        """Crea todos los elementos de la interfaz"""
        C = self.COLORS

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)
        self.root.configure(bg=C['bg'])

        # ── Barra de herramientas principal (fila 0) ──────────────────
        self._crear_toolbar()

        # ── Contenido principal (fila 1) ──────────────────────────────
        self.main_frame = ttk.Frame(self.root, padding="8")
        self.main_frame.configure(style='TFrame')
        self.main_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Proporción: formulario (38%) y tabla (62%)
        self.main_frame.columnconfigure(0, weight=38, minsize=520)
        self.main_frame.columnconfigure(1, weight=62, minsize=680)
        self.main_frame.rowconfigure(0, weight=1)

        # Panel izquierdo - Formulario
        self._crear_formulario()

        # Panel derecho - Lista de equipos
        self._crear_lista_equipos()

    def _crear_toolbar(self):
        """Crea la barra de herramientas principal en la parte superior"""
        C = self.COLORS

        self.toolbar_frame = tk.Frame(
            self.root,
            bg=C['toolbar_bg'],
            pady=0)
        self.toolbar_frame.grid(row=0, column=0, sticky=(tk.W, tk.E))
        self.toolbar_frame.columnconfigure(1, weight=1)

        # ── Sección izquierda: logo + título ─────────────────────────
        left_sec = tk.Frame(self.toolbar_frame, bg=C['toolbar_bg'])
        left_sec.grid(row=0, column=0, sticky='w', padx=(10, 0))

        tk.Label(left_sec,
                 text="👁  Inventario de Equipos — Visualización",
                 bg=C['toolbar_bg'],
                 fg=C['toolbar_text'],
                 font=('Segoe UI', 12, 'bold')).pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(left_sec,
                 text=f"v{self.version_app}",
                 bg=C['toolbar_bg'],
                 fg=C['primary_light'],
                 font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(left_sec,
                 text="Solo lectura",
                 bg=C['toolbar_bg'],
                 fg='#B0C4DE',
                 font=('Segoe UI', 8, 'italic')).pack(side=tk.LEFT)

        # ── Sección central: acciones principales ────────────────────
        center_sec = tk.Frame(self.toolbar_frame, bg=C['toolbar_bg'])
        center_sec.grid(row=0, column=1, sticky='w', padx=(20, 0))

        def _tbtn(parent, text, cmd, color=None):
            """Crea un botón de toolbar con estilo"""
            bg = color or C['toolbar_btn']
            btn = tk.Button(
                parent,
                text=text,
                command=cmd,
                bg=bg,
                fg=C['toolbar_text'],
                font=('Segoe UI', 9),
                relief='flat',
                bd=0,
                padx=10,
                pady=6,
                cursor='hand2',
                activebackground=C['toolbar_btn_hover'],
                activeforeground=C['toolbar_text'])
            btn.pack(side=tk.LEFT, padx=2, pady=4)
            btn.bind('<Enter>', lambda e, b=btn: b.config(bg=C['toolbar_btn_hover']))
            btn.bind('<Leave>', lambda e, b=btn, bg=bg: b.config(bg=bg))
            return btn

        self._toolbar_buttons = []
        self._toolbar_buttons.append(
            _tbtn(center_sec, "🔄  Refrescar", self.cargar_equipos))
        self._toolbar_buttons.append(
            _tbtn(center_sec, "🔍  Ver Detalles", self.ver_detalles, C['primary']))

        tk.Frame(center_sec, bg=C['toolbar_btn_hover'],
                 width=1, height=28).pack(side=tk.LEFT, padx=8, pady=4)

        self._toolbar_buttons.append(
            _tbtn(center_sec, "📥  Exportar Excel", self.exportar_excel, C['accent_dark']))
        self._toolbar_buttons.append(
            _tbtn(center_sec, "⚙  Columnas", self.configurar_columnas))

        # ── Sección derecha: Dark Mode toggle ────────────────────────
        right_sec = tk.Frame(self.toolbar_frame, bg=C['toolbar_bg'])
        right_sec.grid(row=0, column=2, sticky='e', padx=(0, 12))

        # Botón toggle modo
        self._darkmode_btn = tk.Button(
            right_sec,
            text="🌙  Modo Oscuro",
            command=self._toggle_dark_mode,
            bg=C['toolbar_btn'],
            fg=C['toolbar_text'],
            font=('Segoe UI', 9),
            relief='flat',
            bd=0,
            padx=10,
            pady=6,
            cursor='hand2',
            activebackground=C['toolbar_btn_hover'],
            activeforeground=C['toolbar_text'])
        self._darkmode_btn.pack(side=tk.LEFT, pady=4)
        self._darkmode_btn.bind('<Enter>',
            lambda e: self._darkmode_btn.config(bg=C['toolbar_btn_hover']))
        self._darkmode_btn.bind('<Leave>',
            lambda e: self._darkmode_btn.config(bg=C['toolbar_btn']))

    def _toggle_dark_mode(self):
        """Alterna entre modo claro y oscuro"""
        self._dark_mode = not self._dark_mode

        if self._dark_mode:
            self.COLORS = self.PALETTE_DARK.copy()
            self._darkmode_btn.config(text="☀️  Modo Claro")
        else:
            self.COLORS = self.PALETTE_LIGHT.copy()
            self._darkmode_btn.config(text="🌙  Modo Oscuro")

        # Reconstruir toda la interfaz con los nuevos colores
        self._reonstruir_interfaz()

    def _reonstruir_interfaz(self):
        """Reconstruye la interfaz completa con la paleta actual"""
        C = self.COLORS

        # Actualizar fondo raíz
        self.root.configure(bg=C['bg'])

        # Destruir toolbar y content actuales
        self.toolbar_frame.destroy()
        self.main_frame.destroy()

        # Limpiar búsqueda al reconstruir
        self._busqueda_texto = ""
        self._equipos_cache = []

        # Reconstruir
        self._configurar_estilos()
        self._crear_toolbar()

        # Actualizar botón darkmode (ya se crea en _crear_toolbar)
        if self._dark_mode:
            self._darkmode_btn.config(text="☀️  Modo Claro")

        # Recrear frame principal
        self.main_frame = ttk.Frame(self.root, padding="8")
        self.main_frame.configure(style='TFrame')
        self.main_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.main_frame.columnconfigure(0, weight=38, minsize=520)
        self.main_frame.columnconfigure(1, weight=62, minsize=680)
        self.main_frame.rowconfigure(0, weight=1)

        self._crear_formulario()
        self._crear_lista_equipos()

        # Recargar datos
        self._cargar_listas()
        self.cargar_equipos()

    def _crear_formulario(self):
        """Crea el formulario de entrada de datos"""
        C = self.COLORS

        form_frame = ttk.LabelFrame(
            self.main_frame, text="👁  Consulta del Equipo",
            padding="0", style='Card.TLabelframe')
        form_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 6))
        form_frame.columnconfigure(0, weight=1)
        form_frame.rowconfigure(0, weight=1)

        # ── Canvas + Scrollbar (ocupa todo el frame) ──────────────────────
        canvas = tk.Canvas(
            form_frame,
            bg=C['white'],
            highlightthickness=0,
            bd=0)
        scrollbar = ttk.Scrollbar(
            form_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas, style='White.TFrame')
        self._form_scrollable_frame = scrollable_frame

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        self._canvas_form = canvas   # guardar referencia para bind/unbind

        # Ventana interior con ancho dinámico
        canvas_win = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        def _resize_canvas_win(event):
            canvas.itemconfig(canvas_win, width=event.width)

        canvas.bind('<Configure>', _resize_canvas_win)
        canvas.configure(yscrollcommand=scrollbar.set)

        # ── Scroll con rueda del mouse ─────────────────────────────────────
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_mw(event):
            canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind_mw(event):
            canvas.unbind_all("<MouseWheel>")

        canvas.bind('<Enter>', _bind_mw)
        canvas.bind('<Leave>', _unbind_mw)
        scrollable_frame.bind('<Enter>', _bind_mw)
        scrollable_frame.bind('<Leave>', _unbind_mw)

        canvas.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        # ── Helper para crear campos ────────────────────────────────────────
        sf = scrollable_frame   # alias corto

        def _section(text, row):
            """Encabezado de sección con fondo de color"""
            frm = tk.Frame(sf, bg=C['bg_dark'], pady=4)
            frm.grid(row=row, column=0, columnspan=3,
                     sticky=(tk.W, tk.E), padx=0, pady=(10, 2))
            tk.Label(frm, text=text,
                     bg=C['bg_dark'], fg=C['primary'],
                     font=('Segoe UI', 9, 'bold'),
                     anchor='w', padx=8).pack(fill=tk.X)
            return row + 1

        def _label(text, row, required=False):
            suffix = ' *' if required else ''
            ttk.Label(sf, text=text + suffix,
                      style='TLabel').grid(
                row=row, column=0, sticky=tk.W,
                pady=3, padx=(10, 4))

        def _entry(var, row, width=26, hint=''):
            ttk.Entry(sf, textvariable=var, width=width).grid(
                row=row, column=1, sticky=(tk.W, tk.E), pady=3, padx=(0, 4))
            if hint:
                ttk.Label(sf, text=hint, style='Hint.TLabel').grid(
                    row=row, column=2, sticky=tk.W, padx=2)

        def _combo(var, values, row, width=24):
            cb = ttk.Combobox(sf, textvariable=var, values=values,
                         state="readonly", width=width)
            cb.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=3, padx=(0, 4))
            cb.bind("<MouseWheel>", lambda e: "break")
            cb.bind("<Button-4>", lambda e: "break")
            cb.bind("<Button-5>", lambda e: "break")

        sf.columnconfigure(1, weight=1)

        row = 0

        info_frame = tk.Frame(sf, bg=C['bg_dark'], pady=6, padx=10)
        info_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(8, 4), padx=8)
        tk.Label(
            info_frame,
            text=f"Versión {self.version_app} · Solo lectura. Seleccione un equipo para ver su información completa.",
            bg=C['bg_dark'],
            fg=C['primary'],
            font=('Segoe UI', 8, 'bold'),
            anchor='w',
            justify='left'
        ).pack(fill=tk.X)
        tk.Label(
            info_frame,
            text="En esta versión puede consultar, buscar, configurar columnas y exportar a Excel.",
            bg=C['bg_dark'],
            fg=C['text_secondary'],
            font=('Segoe UI', 8),
            anchor='w',
            justify='left'
        ).pack(fill=tk.X)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: IDENTIFICACIÓN
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  IDENTIFICACIÓN", row)

        _label("Placa (opcional):", row)
        self.placa_var = tk.StringVar()
        _entry(self.placa_var, row, hint="7 dígitos")
        row += 1

        _label("¿Tiene placa?:", row)
        self.tiene_placa_var = tk.StringVar()
        _combo(self.tiene_placa_var, TIENE_PLACA_OPCIONES, row)
        row += 1

        _label("Nombre del Equipo:", row)
        self.nombre_equipo_var = tk.StringVar()
        _entry(self.nombre_equipo_var, row)
        row += 1

        _label("Serial:", row)
        self.serial_var = tk.StringVar()
        _entry(self.serial_var, row)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: RESPONSABLE
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  RESPONSABLE", row)

        _label("Responsable:", row, required=True)
        self.responsable_var = tk.StringVar()
        _entry(self.responsable_var, row)
        row += 1

        _label("Usuario:", row)
        self.usuario_var = tk.StringVar()
        _entry(self.usuario_var, row)
        row += 1

        _label("Tipo de Usuario:", row)
        self.tipo_usuario_var = tk.StringVar()
        _combo(self.tipo_usuario_var, TIPO_USUARIO, row)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: EQUIPO
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  TIPO DE EQUIPO", row)

        _label("Tipo:", row, required=True)
        self.tipo_var = tk.StringVar()
        _combo(self.tipo_var, TIPOS_EQUIPO, row)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: ESPECIFICACIONES TÉCNICAS
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  ESPECIFICACIONES TÉCNICAS", row)

        _label("Marca:", row)
        self.marca_var = tk.StringVar()
        _entry(self.marca_var, row)
        row += 1

        _label("Procesador:", row)
        self.procesador_var = tk.StringVar()
        self.procesador_entry = AutocompleteEntry(
            sf,
            textvariable=self.procesador_var,
            sugerencias=self._procesadores_lista,
            normalizar_fn=normalizar_procesador,
            colors=self.COLORS,
            width=26
        )
        self.procesador_entry.grid(row=row, column=1, sticky=(tk.W, tk.E),
                                   pady=3, padx=(0, 4))
        ttk.Label(sf, text="Escribe para filtrar",
                  style='Hint.TLabel').grid(row=row, column=2, sticky=tk.W, padx=2)
        row += 1

        _label("RAM (GB):", row)
        self.ram_var = tk.StringVar()
        _entry(self.ram_var, row, hint="Solo número")
        row += 1

        _label("Almacenamiento:", row)
        self.alm_widget = AlmacenamientoWidget(sf, colors=self.COLORS,
                                               style='White.TFrame')
        self.alm_widget.grid(row=row, column=1, columnspan=2,
                             sticky=(tk.W, tk.E), pady=3, padx=(0, 4))
        row += 1

        _label("Gráfica:", row)
        self.grafica_var = tk.StringVar()
        _entry(self.grafica_var, row, hint="Default: Integrada")
        row += 1

        _label("Dirección MAC:", row)
        self.mac_var = tk.StringVar()
        _entry(self.mac_var, row, hint="XX:XX:XX:XX:XX:XX")
        row += 1

        _label("Capacidades (Otras):", row)
        self.capacidades_text = tk.Text(sf, width=26, height=3,
                                        font=('Segoe UI', 9),
                                        relief='solid', bd=1,
                                        bg=C['entry_bg'],
                                        fg=C['text'],
                                        insertbackground=C['text'])
        self.capacidades_text.grid(row=row, column=1, sticky=(tk.W, tk.E),
                                   pady=3, padx=(0, 4))
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: SOFTWARE
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  SOFTWARE", row)

        _label("Sistema Operativo:", row)
        self.so_var = tk.StringVar()
        _combo(self.so_var, SISTEMAS_OPERATIVOS, row)
        row += 1

        _label("Windows Licenciado:", row)
        self.windows_licenciado_var = tk.StringVar()
        _combo(self.windows_licenciado_var, WINSOWS_LICENCIADO, row)
        row += 1

        _label("Versión Office:", row)
        self.version_office_var = tk.StringVar()
        _combo(self.version_office_var, VERSION_OFFICE, row)
        row += 1

        _label("Office Licenciado:", row)
        self.office_licenciado_var = tk.StringVar()
        _combo(self.office_licenciado_var, OFFICE_LICENCIADO, row)
        row += 1

        _label("Antivirus:", row)
        self.antivirus_var = tk.StringVar()
        _combo(self.antivirus_var, ANTIVIRUS, row)
        row += 1

        # ── Panel de Software Instalado (dual-list mejorado) ───────────
        _label("Software Instalado:", row)

        soft_container = ttk.Frame(sf, style='White.TFrame')
        soft_container.grid(row=row, column=1, columnspan=2,
                            sticky=(tk.W, tk.E), pady=4, padx=(0, 8))
        soft_container.columnconfigure(0, weight=1)
        soft_container.columnconfigure(2, weight=1)

        # --- Lista disponible ---
        ttk.Label(soft_container, text="Disponible",
                  style='Hint.TLabel').grid(row=0, column=0, pady=(0, 2))
        ttk.Label(soft_container, text="",
                  style='Hint.TLabel').grid(row=0, column=1, padx=4)
        ttk.Label(soft_container, text="Instalado en equipo",
                  style='Hint.TLabel').grid(row=0, column=2, pady=(0, 2))

        lf_disp = tk.Frame(soft_container, bg=C['border'], bd=1, relief='flat')
        lf_disp.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.software_disponible_lb = tk.Listbox(
            lf_disp,
            selectmode=tk.EXTENDED,
            height=7, width=20,
            font=('Segoe UI', 8),
            bg=C['entry_bg'],
            fg=C['text'],
            selectbackground=C['primary_light'],
            selectforeground=C['white'],
            relief='flat', bd=0,
            activestyle='none')
        sb_disp = ttk.Scrollbar(lf_disp, orient=tk.VERTICAL,
                                command=self.software_disponible_lb.yview)
        self.software_disponible_lb.config(yscrollcommand=sb_disp.set)
        self.software_disponible_lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_disp.pack(side=tk.RIGHT, fill=tk.Y)

        # --- Botones centrales ---
        btn_mid = ttk.Frame(soft_container, style='White.TFrame')
        btn_mid.grid(row=1, column=1, padx=6, sticky='ns')
        btn_mid.rowconfigure((0, 1, 2, 3), weight=1)

        ttk.Button(btn_mid, text="▶", width=3,
                   style='Primary.TButton',
                   command=self._soft_agregar_seleccionado).grid(
            row=1, column=0, pady=3)
        ttk.Button(btn_mid, text="◀", width=3,
                   style='Danger.TButton',
                   command=self._soft_quitar_seleccionado).grid(
            row=2, column=0, pady=3)

        # --- Lista instalada ---
        lf_inst = tk.Frame(soft_container, bg=C['border'], bd=1, relief='flat')
        lf_inst.grid(row=1, column=2, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.software_listbox = tk.Listbox(
            lf_inst,
            selectmode=tk.EXTENDED,
            height=7, width=20,
            font=('Segoe UI', 8),
            bg=C['entry_bg'],
            fg=C['text'],
            selectbackground=C['primary_light'],
            selectforeground=C['white'],
            relief='flat', bd=0,
            activestyle='none')
        sb_inst = ttk.Scrollbar(lf_inst, orient=tk.VERTICAL,
                                command=self.software_listbox.yview)
        self.software_listbox.config(yscrollcommand=sb_inst.set)
        self.software_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_inst.pack(side=tk.RIGHT, fill=tk.Y)

        # Doble click para mover
        self.software_disponible_lb.bind('<Double-1>',
            lambda e: self._soft_agregar_seleccionado())
        self.software_listbox.bind('<Double-1>',
            lambda e: self._soft_quitar_seleccionado())

        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: UBICACIÓN
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  UBICACIÓN", row)

        # Secretaría con botón de recarga
        _label("Secretaría:", row)
        sec_frame = ttk.Frame(sf, style='White.TFrame')
        sec_frame.grid(row=row, column=1, columnspan=2,
                       sticky=(tk.W, tk.E), pady=3, padx=(0, 4))
        sec_frame.columnconfigure(0, weight=1)
        self.secretaria_var = tk.StringVar()
        self.secretaria_combo = ttk.Combobox(
            sec_frame, textvariable=self.secretaria_var,
            state="readonly", width=22)
        self.secretaria_combo.grid(row=0, column=0, sticky=(tk.W, tk.E))
        self.secretaria_combo.bind("<MouseWheel>", lambda e: "break")
        self.secretaria_combo.bind("<Button-4>", lambda e: "break")
        self.secretaria_combo.bind("<Button-5>", lambda e: "break")
        ttk.Button(sec_frame, text="🔄",
                   style='Refresh.TButton', width=3,
                   command=self._recargar_secretarias).grid(
            row=0, column=1, padx=(4, 0))
        row += 1

        _label("Ubicación:", row)
        self.ubicacion_var = tk.StringVar()
        _entry(self.ubicacion_var, row)
        row += 1

        _label("Oficina:", row)
        self.oficina_var = tk.StringVar()
        _entry(self.oficina_var, row)
        row += 1

        _label("Piso:", row)
        self.piso_var = tk.StringVar()
        _entry(self.piso_var, row, hint="Solo número")
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: ESTADO Y USO
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  ESTADO Y USO", row)

        _label("Usabilidad:", row)
        self.usabilidad_var = tk.StringVar()
        _combo(self.usabilidad_var, USABILIDAD_OPCIONES, row)
        row += 1

        _label("Estado Físico:", row)
        self.estado_fisico_var = tk.StringVar()
        _combo(self.estado_fisico_var, ESTADO_FISICO, row)
        row += 1

        _label("Uso del Equipo:", row)
        self.uso_equipo_var = tk.StringVar()
        _combo(self.uso_equipo_var, USO_EQUIPO, row)
        row += 1

        _label("Criticidad:", row)
        self.criticidad_var = tk.StringVar()
        _combo(self.criticidad_var, CRITICIDAD, row)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: CONECTIVIDAD
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  CONECTIVIDAD", row)

        _label("En Dominio:", row)
        self.dominio_var = tk.StringVar()
        _combo(self.dominio_var, Dominio, row)
        row += 1

        _label("Conectividad:", row)
        self.conectividad_var = tk.StringVar()
        _combo(self.conectividad_var, CONECTIVIDAD, row)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: OTROS DATOS
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  OTROS DATOS", row)

        _label("Fecha Fabricación:", row)
        fecha_frame = ttk.Frame(sf, style='White.TFrame')
        fecha_frame.grid(row=row, column=1, sticky=tk.W, pady=3)
        self.fecha_dia = tk.StringVar()
        self.fecha_mes = tk.StringVar()
        self.fecha_anio = tk.StringVar()
        ttk.Entry(fecha_frame, textvariable=self.fecha_dia, width=4).pack(side=tk.LEFT)
        ttk.Label(fecha_frame, text="/", style='TLabel').pack(side=tk.LEFT)
        ttk.Entry(fecha_frame, textvariable=self.fecha_mes, width=4).pack(side=tk.LEFT)
        ttk.Label(fecha_frame, text="/", style='TLabel').pack(side=tk.LEFT)
        ttk.Entry(fecha_frame, textvariable=self.fecha_anio, width=6).pack(side=tk.LEFT)
        ttk.Label(fecha_frame, text=" DD/MM/AAAA",
                  style='Hint.TLabel').pack(side=tk.LEFT, padx=4)
        row += 1

        # ═══════════════════════════════════════════════════════════════
        # SECCIÓN: PROPIEDAD
        # ═══════════════════════════════════════════════════════════════
        row = _section("▸  PROPIEDAD", row)

        _label("Pertenece a la Alcaldía:", row)
        self.pertenece_alcaldia_var = tk.StringVar()
        self.pertenece_alcaldia_combo = ttk.Combobox(
            sf, textvariable=self.pertenece_alcaldia_var,
            values=PERTENECE_ALCALDIA, state="readonly", width=24)
        self.pertenece_alcaldia_combo.grid(
            row=row, column=1, sticky=(tk.W, tk.E), pady=3, padx=(0, 4))
        self.pertenece_alcaldia_combo.bind(
            '<<ComboboxSelected>>', self._on_pertenece_alcaldia_change)
        self.pertenece_alcaldia_combo.bind("<MouseWheel>", lambda e: "break")
        self.pertenece_alcaldia_combo.bind("<Button-4>", lambda e: "break")
        self.pertenece_alcaldia_combo.bind("<Button-5>", lambda e: "break")
        row += 1

        # Campo condicional "Pertenece a"
        self.pertenece_a_label = ttk.Label(sf, text="Pertenece a:", style='TLabel')
        self.pertenece_a_var = tk.StringVar()
        self.pertenece_a_entry = ttk.Entry(sf, textvariable=self.pertenece_a_var, width=26)
        self.pertenece_a_row = row
        row += 1

        _label("Observaciones:", row)
        self.observaciones_text = tk.Text(sf, width=26, height=4,
                                          font=('Segoe UI', 9),
                                          relief='solid', bd=1,
                                          bg=C['entry_bg'],
                                          fg=C['text'],
                                          insertbackground=C['text'])
        self.observaciones_text.grid(row=row, column=1, sticky=(tk.W, tk.E),
                                     pady=3, padx=(0, 4))
        row += 1

        # ── Botones de acción ──────────────────────────────────────────
        tk.Frame(sf, bg=C['bg_dark'], height=1).grid(
            row=row, column=0, columnspan=3,
            sticky=(tk.W, tk.E), pady=(12, 6))
        row += 1

        btn_frame = ttk.Frame(sf, style='White.TFrame')
        btn_frame.grid(row=row, column=0, columnspan=3, pady=(0, 14), padx=8)

        self._btn_limpiar_visual = ttk.Button(
            btn_frame,
            text="🧹  Limpiar vista",
            style='Secondary.TButton',
            command=self.limpiar_formulario
        )
        self._btn_limpiar_visual.pack(side=tk.LEFT, padx=4)

        # Cargar listas en background
        self._cargar_listas()
        self._deshabilitar_formulario_visualizacion()

    def _mensaje_solo_lectura(self):
        return MENSAJE_SOLO_LECTURA

    def _mostrar_aviso_solo_lectura(self):
        messagebox.showinfo("Solo visualización", self._mensaje_solo_lectura())

    def _actualizar_texto_bloqueado(self, widget, contenido=''):
        try:
            widget.config(state=tk.NORMAL)
        except Exception:
            pass
        widget.delete('1.0', tk.END)
        if contenido:
            widget.insert('1.0', contenido)
        try:
            widget.config(state=tk.DISABLED)
        except Exception:
            pass

    def _set_estado_recursivo_visual(self, widget, excepciones=None):
        excepciones = excepciones or set()
        for child in widget.winfo_children():
            if child in excepciones:
                continue
            try:
                if isinstance(child, ttk.Entry):
                    child.configure(state='readonly')
                elif isinstance(child, ttk.Combobox):
                    child.configure(state='disabled')
                elif isinstance(child, ttk.Button):
                    child.state(['disabled'])
                elif isinstance(child, tk.Text):
                    child.configure(state=tk.DISABLED)
                elif isinstance(child, tk.Listbox):
                    child.configure(state=tk.DISABLED)
                elif isinstance(child, tk.Button):
                    child.configure(state=tk.DISABLED, cursor='')
            except Exception:
                pass
            self._set_estado_recursivo_visual(child, excepciones)

    def _deshabilitar_formulario_visualizacion(self):
        if not getattr(self, 'modo_visualizacion', False):
            return
        contenedor = getattr(self, '_form_scrollable_frame', None)
        if not contenedor:
            return
        excepciones = {w for w in [getattr(self, '_btn_limpiar_visual', None)] if w is not None}
        self._set_estado_recursivo_visual(contenedor, excepciones)

    def _crear_lista_equipos(self):
        """Crea la tabla de equipos con selector de columnas"""
        C = self.COLORS

        lista_frame = ttk.LabelFrame(self.main_frame, text="📊  Equipos Registrados",
                                     padding="8", style='Card.TLabelframe')
        lista_frame.grid(row=0, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(6, 0))

        # ── Barra de búsqueda ──────────────────────────────────────────
        search_bar = tk.Frame(lista_frame, bg=C['bg_dark'], pady=5, padx=8)
        search_bar.pack(fill=tk.X, pady=(0, 4))

        tk.Label(search_bar, text="🔍  Buscar:",
                 bg=C['bg_dark'], fg=C['primary'],
                 font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(0, 5))

        self._busqueda_var = tk.StringVar()
        self._busqueda_entry = ttk.Entry(search_bar, textvariable=self._busqueda_var, width=35)
        self._busqueda_entry.pack(side=tk.LEFT, padx=(0, 5))
        self._busqueda_var.trace_add('write', self._on_busqueda_change)

        ttk.Button(search_bar, text="✕  Limpiar",
                   style='Secondary.TButton',
                   command=self._limpiar_busqueda).pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(search_bar, text="Busca en todas las columnas",
                 bg=C['bg_dark'], fg=C['text_secondary'],
                 font=('Segoe UI', 8, 'italic')).pack(side=tk.LEFT)

        # ── Barra de info (solo contador) ──────────────────────────────
        info_bar = tk.Frame(lista_frame, bg=C['bg_dark'], pady=4, padx=8)
        info_bar.pack(fill=tk.X, pady=(0, 6))

        self.contador_label = tk.Label(
            info_bar,
            text="Total: 0 equipos",
            font=('Segoe UI', 9, 'bold'),
            fg=C['primary'],
            bg=C['bg_dark'])
        self.contador_label.pack(side=tk.LEFT)

        # Botón Ver Detalles junto al contador (acción específica de la tabla)
        tk.Button(
            info_bar,
            text="🔍  Ver Detalles del seleccionado",
            command=self.ver_detalles,
            bg=C['toolbar_btn'],
            fg=C['toolbar_text'],
            font=('Segoe UI', 8),
            relief='flat', bd=0,
            padx=8, pady=2,
            cursor='hand2',
            activebackground=C['toolbar_btn_hover'],
            activeforeground=C['toolbar_text']
        ).pack(side=tk.RIGHT)

        # ── Treeview ───────────────────────────────────────────────────
        tree_frame = tk.Frame(lista_frame, bg=C['border'], bd=1, relief='flat')
        tree_frame.pack(fill=tk.BOTH, expand=True)
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical")
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal")

        self.todas_columnas = {
            # ── Siempre visible ────────────────────────────────────────
            'num':           {'text': '#',                    'width': 50,  'minwidth': 40,  'anchor': 'center'},
            # ── Predeterminadas (True) ─────────────────────────────────
            'placa':         {'text': 'Placa',                'width': 90,  'minwidth': 70,  'anchor': 'center'},
            'responsable':   {'text': 'Responsable',          'width': 210, 'minwidth': 140, 'anchor': 'w'},
            'tipo':          {'text': 'Tipo de Equipo',       'width': 185, 'minwidth': 140, 'anchor': 'w'},
            'marca':         {'text': 'Marca',                'width': 130, 'minwidth': 90,  'anchor': 'w'},
            'secretaria':    {'text': 'Secretaría',           'width': 260, 'minwidth': 180, 'anchor': 'w'},
            'ubicacion':     {'text': 'Ubicación',            'width': 170, 'minwidth': 110, 'anchor': 'w'},
            # ── Opcionales (False por defecto) ─────────────────────────
            'tipo_usuario':  {'text': 'Tipo Usuario',         'width': 130, 'minwidth': 90,  'anchor': 'center'},
            'so':            {'text': 'Sistema Operativo',    'width': 130, 'minwidth': 90,  'anchor': 'w'},
            'conectividad':  {'text': 'Conectividad',         'width': 120, 'minwidth': 90,  'anchor': 'center'},
            'estado_fisico': {'text': 'Estado Físico',        'width': 150, 'minwidth': 110, 'anchor': 'w'},
            'tiene_placa':   {'text': 'Tiene Placa',          'width': 100, 'minwidth': 80,  'anchor': 'center'},
            'nombre_equipo': {'text': 'Nombre Equipo',        'width': 150, 'minwidth': 110, 'anchor': 'w'},
            'serial':        {'text': 'Serial',               'width': 140, 'minwidth': 100, 'anchor': 'w'},
            'usuario':       {'text': 'Usuario',              'width': 190, 'minwidth': 130, 'anchor': 'w'},
            'procesador':    {'text': 'Procesador',           'width': 180, 'minwidth': 120, 'anchor': 'w'},
            'ram':           {'text': 'RAM',                  'width': 80,  'minwidth': 60,  'anchor': 'center'},
            'almacenamiento':{'text': 'Almacenamiento',       'width': 150, 'minwidth': 100, 'anchor': 'w'},
            'grafica':       {'text': 'Gráfica',              'width': 130, 'minwidth': 90,  'anchor': 'w'},
            'mac':           {'text': 'Dirección MAC',        'width': 140, 'minwidth': 100, 'anchor': 'w'},
            'capacidades':   {'text': 'Capacidades',          'width': 160, 'minwidth': 110, 'anchor': 'w'},
            'windows_lic':   {'text': 'Windows Lic.',         'width': 110, 'minwidth': 80,  'anchor': 'center'},
            'version_office':{'text': 'Versión Office',       'width': 120, 'minwidth': 90,  'anchor': 'w'},
            'office_lic':    {'text': 'Office Lic.',          'width': 100, 'minwidth': 80,  'anchor': 'center'},
            'antivirus':     {'text': 'Antivirus',            'width': 90,  'minwidth': 70,  'anchor': 'center'},
            'software':      {'text': 'Software Instalado',   'width': 220, 'minwidth': 140, 'anchor': 'w'},
            'oficina':       {'text': 'Oficina',              'width': 130, 'minwidth': 90,  'anchor': 'w'},
            'piso':          {'text': 'Piso',                 'width': 70,  'minwidth': 50,  'anchor': 'center'},
            'usabilidad':    {'text': 'Usabilidad',           'width': 150, 'minwidth': 100, 'anchor': 'w'},
            'uso_equipo':    {'text': 'Uso del Equipo',       'width': 110, 'minwidth': 80,  'anchor': 'center'},
            'criticidad':    {'text': 'Criticidad',           'width': 100, 'minwidth': 70,  'anchor': 'center'},
            'dominio':       {'text': 'En Dominio',           'width': 100, 'minwidth': 70,  'anchor': 'center'},
            'fecha_fab':     {'text': 'Fecha Fabricación',    'width': 130, 'minwidth': 100, 'anchor': 'center'},
            'pertenece':     {'text': 'Pertenece a',          'width': 140, 'minwidth': 100, 'anchor': 'w'},
            'observaciones': {'text': 'Observaciones',        'width': 200, 'minwidth': 130, 'anchor': 'w'},
        }

        columnas_ids = list(self.todas_columnas.keys())
        self.tree = ttk.Treeview(
            tree_frame,
            columns=columnas_ids,
            show="headings",
            yscrollcommand=vsb.set,
            xscrollcommand=hsb.set,
            selectmode='browse')

        # Colores alternados en filas
        self.tree.tag_configure('odd',  background=C['row_odd'])
        self.tree.tag_configure('even', background=C['row_even'])

        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)

        for col_id, col_info in self.todas_columnas.items():
            self.tree.heading(col_id, text=col_info['text'],
                              command=lambda c=col_id: self.ordenar_por_columna(c))
            self.tree.column(col_id,
                             width=col_info['width'],
                             minwidth=col_info['minwidth'],
                             anchor=col_info['anchor'],
                             stretch=True)

        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        vsb.grid(row=0, column=1, sticky=(tk.N, tk.S))
        hsb.grid(row=1, column=0, sticky=(tk.E, tk.W))

        # Eventos
        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)
        self.tree.bind('<Double-1>', lambda e: self.ver_detalles())

        # Variables para ordenamiento
        self.columna_ordenada = None
        self.orden_inverso = False

    def _cargar_listas(self):
        """Carga las listas de secretarías, software y procesadores en segundo plano"""

        def cargar_en_hilo():
            try:
                secretarias  = self.db.obtener_secretarias()
                software     = self.db.obtener_software()
                procesadores = self.db.obtener_procesadores_unicos()
                self.root.after(0, lambda: self._actualizar_listas_ui(
                    secretarias, software, procesadores))
            except Exception as e:
                logger.error(f"Error al cargar listas: {e}")

        threading.Thread(target=cargar_en_hilo, daemon=True).start()

    def _actualizar_listas_ui(self, secretarias, software, procesadores=None):
        """Actualiza las listas de UI con los datos obtenidos (hilo principal)"""
        try:
            # Actualizar secretarías
            self.secretarias_dict = {s[0]: s[1] for s in secretarias}
            self.secretaria_combo['values'] = [s[1] for s in secretarias]

            # Actualizar software
            self.software_dict = {s[0]: s[1] for s in software}
            self.software_ids_ordenados = [s[0] for s in software]
            self.software_disponible_lb.delete(0, tk.END)
            self.software_listbox.delete(0, tk.END)
            for soft_id, nombre in software:
                self.software_disponible_lb.insert(tk.END, nombre)

            # Actualizar procesadores para el autocompletado
            if procesadores is not None:
                self._procesadores_lista = procesadores
                self.procesador_entry.set_sugerencias(procesadores)

            self._deshabilitar_formulario_visualizacion()

        except Exception as e:
            logger.error(f"Error al actualizar listas UI: {e}")

    def _actualizar_software_ui(self, software, mostrar_confirmacion=False):
        """Actualiza la lista de software en la UI (hilo principal)"""
        try:
            # Obtener nombres actualmente en la lista "instalados"
            instalados_actuales = list(self.software_listbox.get(0, tk.END))

            self.software_dict = {s[0]: s[1] for s in software}
            self.software_ids_ordenados = [s[0] for s in software]

            # Repoblar lista disponible (solo los que no están ya instalados)
            self.software_disponible_lb.delete(0, tk.END)
            for soft_id, nombre in software:
                if nombre not in instalados_actuales:
                    self.software_disponible_lb.insert(tk.END, nombre)
                else:
                    self.software_listbox.insert(tk.END, nombre)

            if mostrar_confirmacion:
                messagebox.showinfo("✓ Actualizado",
                    f"Lista de software actualizada. {len(software)} programas cargados.")
            self._deshabilitar_formulario_visualizacion()
        except Exception as e:
            logger.error(f"Error al actualizar software UI: {e}")

    def _soft_agregar_seleccionado(self):
        """Mueve el software seleccionado en 'disponible' hacia 'instalado'"""
        if getattr(self, 'modo_visualizacion', False):
            return
        seleccionados = list(self.software_disponible_lb.curselection())
        if not seleccionados:
            return
        # Recorrer de atrás hacia delante para no afectar índices
        for idx in reversed(seleccionados):
            nombre = self.software_disponible_lb.get(idx)
            # Agregar a instalados si no está ya
            instalados = list(self.software_listbox.get(0, tk.END))
            if nombre not in instalados:
                self.software_listbox.insert(tk.END, nombre)
            # Quitar de disponibles
            self.software_disponible_lb.delete(idx)

    def _soft_quitar_seleccionado(self):
        """Mueve el software seleccionado en 'instalado' de vuelta a 'disponible'"""
        if getattr(self, 'modo_visualizacion', False):
            return
        seleccionados = list(self.software_listbox.curselection())
        if not seleccionados:
            return
        for idx in reversed(seleccionados):
            nombre = self.software_listbox.get(idx)
            disponibles = list(self.software_disponible_lb.get(0, tk.END))
            if nombre not in disponibles:
                self.software_disponible_lb.insert(tk.END, nombre)
            self.software_listbox.delete(idx)
        # Re-ordenar disponibles
        items = sorted(self.software_disponible_lb.get(0, tk.END))
        self.software_disponible_lb.delete(0, tk.END)
        for item in items:
            self.software_disponible_lb.insert(tk.END, item)

    def _recargar_software(self):
        """Recarga la lista de software desde la base de datos (forzando caché)"""
        def _cargar():
            try:
                software = self.db.obtener_software(forzar_recarga=True)
                self.root.after(0, lambda sw=software: self._actualizar_software_ui(sw, mostrar_confirmacion=True))
            except Exception as e:
                logger.error(f"Error al recargar software: {e}")
                self.root.after(0, lambda: messagebox.showwarning(
                    "Aviso", f"No se pudo recargar el software:\n{e}"))
        threading.Thread(target=_cargar, daemon=True).start()

    def _recargar_secretarias(self):
        """Recarga la lista de secretarías desde la base de datos (forzando caché)"""
        def _cargar():
            try:
                secretarias = self.db.obtener_secretarias(forzar_recarga=True)
                self.root.after(0, lambda s=secretarias: self._actualizar_secretarias_ui(s, mostrar_confirmacion=True))
            except Exception as e:
                logger.error(f"Error al recargar secretarías: {e}")
                self.root.after(0, lambda: messagebox.showwarning(
                    "Aviso", f"No se pudo recargar las secretarías:\n{e}"))
        threading.Thread(target=_cargar, daemon=True).start()

    def _actualizar_secretarias_ui(self, secretarias, mostrar_confirmacion=False):
        """Actualiza solo el combobox de secretarías en el hilo principal"""
        try:
            self.secretarias_dict = {s[0]: s[1] for s in secretarias}
            self.secretaria_combo['values'] = [s[1] for s in secretarias]
            if mostrar_confirmacion:
                messagebox.showinfo("✓ Actualizado",
                    f"Lista de secretarías actualizada. {len(secretarias)} secretarías cargadas.")
            self._deshabilitar_formulario_visualizacion()
        except Exception as e:
            logger.error(f"Error al actualizar secretarías UI: {e}")

    def _actualizar_procesadores_ui(self, procesadores):
        """Actualiza el AutocompleteEntry de procesador con la lista recibida"""
        try:
            self._procesadores_lista = procesadores
            self.procesador_entry.set_sugerencias(procesadores)
            self._deshabilitar_formulario_visualizacion()
        except Exception as e:
            logger.error(f"Error al actualizar procesadores UI: {e}")

    def _obtener_letra_columna(self, col):
        """Convierte un número de columna a letra de Excel (1=A, 27=AA, etc)"""
        resultado = ""
        while col > 0:
            col -= 1
            resultado = chr(65 + (col % 26)) + resultado
            col //= 26
        return resultado

    # ──────────────────────────────────────────────────────────────────
    # PLANTILLAS DE EQUIPO
    # ──────────────────────────────────────────────────────────────────

    def _abrir_ventana_plantillas(self):
        """Abre la ventana de gestión de plantillas de equipo"""
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return
        C = self.COLORS

        win = tk.Toplevel(self.root)
        win.title("📋  Plantillas de Equipo")
        win.geometry("920x520")
        win.minsize(720, 400)
        win.transient(self.root)
        self._aplicar_icono(win)

        win.update_idletasks()
        x = (win.winfo_screenwidth() // 2) - 460
        y = (win.winfo_screenheight() // 2) - 260
        win.geometry(f"920x520+{x}+{y}")

        # ── Cabecera ──────────────────────────────────────────────────
        hdr = tk.Frame(win, bg=C['primary'], pady=10, padx=14)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="📋  Plantillas de Equipo",
                 bg=C['primary'], fg='#FFFFFF',
                 font=('Segoe UI', 12, 'bold')).pack(side=tk.LEFT)
        tk.Label(hdr,
                 text="  —  Doble clic o botón Aplicar para cargar en el formulario"
                      "  (no modifica Identificación ni Ubicación)",
                 bg=C['primary'], fg='#B0C4DE',
                 font=('Segoe UI', 8)).pack(side=tk.LEFT)

        # ── Nota informativa ──────────────────────────────────────────
        nota = tk.Frame(win, bg=C['bg_dark'], pady=4, padx=12)
        nota.pack(fill=tk.X)
        tk.Label(nota,
                 text="ℹ  Campos guardados en plantilla: Tipo · Marca · Procesador · RAM"
                      " · Almacenamiento · Gráfica · S.O. · Fecha Fabricación",
                 bg=C['bg_dark'], fg=C['text_secondary'],
                 font=('Segoe UI', 8, 'italic')).pack(anchor='w')
        tk.Label(nota,
                 text="   Los campos de Identificación (Placa, Serial, MAC, Nombre equipo)"
                      " y Ubicación (Secretaría, Ubicación, Oficina, Piso) NO se modifican.",
                 bg=C['bg_dark'], fg=C['text_secondary'],
                 font=('Segoe UI', 8, 'italic')).pack(anchor='w')

        # ── Tabla ─────────────────────────────────────────────────────
        tf = tk.Frame(win, bg=C['bg'], padx=10, pady=8)
        tf.pack(fill=tk.BOTH, expand=True)
        tf.columnconfigure(0, weight=1)
        tf.rowconfigure(0, weight=1)

        cols   = ('nombre', 'tipo', 'marca', 'procesador', 'ram',
                  'almacenamiento', 'grafica', 'so', 'fecha_fab')
        hdrs   = ('Nombre de plantilla', 'Tipo', 'Marca', 'Procesador',
                  'RAM', 'Almacenamiento', 'Gráfica', 'S.O.', 'Fecha Fabricación')
        widths = (170, 130, 100, 155, 60, 115, 110, 110, 110)

        vsb = ttk.Scrollbar(tf, orient='vertical')
        hsb = ttk.Scrollbar(tf, orient='horizontal')
        tree_pl = ttk.Treeview(tf, columns=cols, show='headings',
                               yscrollcommand=vsb.set, xscrollcommand=hsb.set,
                               selectmode='browse', height=12)
        for c, h, w in zip(cols, hdrs, widths):
            tree_pl.heading(c, text=h)
            tree_pl.column(c, width=w, minwidth=50, anchor='w')
        vsb.config(command=tree_pl.yview)
        hsb.config(command=tree_pl.xview)
        tree_pl.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        tree_pl.tag_configure('odd',  background=C['row_odd'])
        tree_pl.tag_configure('even', background=C['row_even'])

        _plantillas = {}

        def _cargar():
            for item in tree_pl.get_children():
                tree_pl.delete(item)
            _plantillas.clear()
            try:
                for idx, p in enumerate(self.db.obtener_plantillas(), 1):
                    ram_str  = f"{p['ram']} GB" if p['ram'] else '—'
                    fecha_str = (p['fecha_fabricacion'].strftime('%d/%m/%Y')
                                 if p.get('fecha_fabricacion') else '—')
                    tag = 'odd' if idx % 2 else 'even'
                    iid = tree_pl.insert('', tk.END,
                        tags=(str(p['id']), tag),
                        values=(p['nombre'],
                                p['tipo'] or '—',
                                p['marca'] or '—',
                                p['procesador'] or '—',
                                ram_str,
                                p['capacidad_almacenamiento'] or '—',
                                p['grafica'] or '—',
                                p['sistema_operativo'] or '—',
                                fecha_str))
                    _plantillas[iid] = p
            except Exception as err:
                messagebox.showerror("Error",
                    f"No se pudieron cargar las plantillas:\n{err}", parent=win)

        _cargar()

        # ── Botones ───────────────────────────────────────────────────
        bb = tk.Frame(win, bg=C['bg'], padx=10, pady=8)
        bb.pack(fill=tk.X, side=tk.BOTTOM)

        # Separador visual
        tk.Frame(win, bg=C['border'], height=1).pack(fill=tk.X, side=tk.BOTTOM)

        def _aplicar():
            sel = tree_pl.selection()
            if not sel:
                messagebox.showwarning("Aviso", "Seleccione una plantilla.", parent=win)
                return
            p = _plantillas.get(sel[0])
            if p:
                self._aplicar_plantilla(p)
                win.destroy()

        def _nueva():
            self._dialogo_nueva_plantilla(win, C, _cargar)

        def _eliminar():
            sel = tree_pl.selection()
            if not sel:
                messagebox.showwarning("Aviso", "Seleccione una plantilla.", parent=win)
                return
            p = _plantillas.get(sel[0])
            if p and messagebox.askyesno("Confirmar",
                    f"¿Eliminar la plantilla «{p['nombre']}»?", parent=win):
                try:
                    self.db.eliminar_plantilla(p['id'])
                    _cargar()
                except Exception as err:
                    messagebox.showerror("Error", f"No se pudo eliminar:\n{err}", parent=win)

        ttk.Button(bb, text="✅  Aplicar al formulario",
                   style='Success.TButton',
                   command=_aplicar).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bb, text="➕  Nueva plantilla",
                   style='Primary.TButton',
                   command=_nueva).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bb, text="🗑  Eliminar",
                   style='Danger.TButton',
                   command=_eliminar).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bb, text="Cerrar",
                   style='Secondary.TButton',
                   command=win.destroy).pack(side=tk.RIGHT)

        tree_pl.bind('<Double-1>', lambda e: _aplicar())
        win.bind('<Return>', lambda e: _aplicar())
        win.bind('<Escape>', lambda e: win.destroy())

    def _dialogo_nueva_plantilla(self, parent_win, C, callback_recargar):
        """
        Diálogo para crear una nueva plantilla.
        Solo guarda: nombre, tipo, marca, procesador, ram,
                     capacidad_almacenamiento, grafica, sistema_operativo, fecha_fabricacion.
        """
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return
        # ── Ventana ────────────────────────────────────────────────────
        nw = tk.Toplevel(parent_win)
        nw.title("➕  Nueva Plantilla de Equipo")
        nw.geometry("480x560")
        nw.minsize(420, 500)
        nw.transient(parent_win)
        nw.configure(bg=C['bg'])
        self._aplicar_icono(nw)
        nw.update_idletasks()
        nw.geometry(f"480x560+{(nw.winfo_screenwidth()//2)-240}+{(nw.winfo_screenheight()//2)-280}")

        # Liberar grab del padre y tomarlo aquí; restaurar al cerrar
        try:
            parent_win.grab_release()
        except Exception:
            pass
        nw.grab_set()

        def _al_cerrar():
            nw.destroy()
            try:
                parent_win.grab_set()
            except Exception:
                pass

        nw.protocol("WM_DELETE_WINDOW", _al_cerrar)

        # ══════════════════════════════════════════════════════════════
        # BOTONES — se empaquetan PRIMERO con side=BOTTOM para
        # reservar su espacio antes que el formulario.
        # La función _guardar se asigna después de crear los campos.
        # ══════════════════════════════════════════════════════════════
        bf = tk.Frame(nw, bg=C['bg'], padx=14, pady=10)
        bf.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Frame(nw, bg=C['border'], height=1).pack(side=tk.BOTTOM, fill=tk.X)

        btn_guardar = ttk.Button(bf, text="💾  Guardar plantilla",
                                 style='Success.TButton')
        btn_guardar.pack(side=tk.LEFT, padx=(0, 8))
        btn_cancelar = ttk.Button(bf, text="Cancelar",
                                  style='Secondary.TButton', command=_al_cerrar)
        btn_cancelar.pack(side=tk.LEFT)

        # ── Cabecera ───────────────────────────────────────────────────
        hdr2 = tk.Frame(nw, bg=C['primary'], pady=8, padx=12)
        hdr2.pack(fill=tk.X)
        tk.Label(hdr2, text="➕  Nueva Plantilla",
                 bg=C['primary'], fg='#FFFFFF',
                 font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)

        # ── Opción: tomar datos del formulario actual ──────────────────
        opt_frame = tk.Frame(nw, bg=C['bg_dark'], pady=6, padx=12)
        opt_frame.pack(fill=tk.X)
        tomar_del_form = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            opt_frame,
            text="Copiar especificaciones técnicas del formulario actual",
            variable=tomar_del_form
        ).pack(anchor='w')
        tk.Label(opt_frame,
                 text="(solo: Tipo, Marca, Procesador, RAM, Almacenamiento,"
                      " Gráfica, S.O., Fecha Fabricación)",
                 bg=C['bg_dark'], fg=C['text_secondary'],
                 font=('Segoe UI', 7, 'italic')).pack(anchor='w')

        # ── Formulario de campos ───────────────────────────────────────
        form = tk.Frame(nw, bg=C['bg'], padx=14, pady=10)
        form.pack(fill=tk.BOTH, expand=True)
        form.columnconfigure(1, weight=1)

        def _lbl(texto, fila):
            tk.Label(form, text=texto, bg=C['bg'], fg=C['text'],
                     font=('Segoe UI', 9), anchor='e').grid(
                row=fila, column=0, sticky='e', padx=(0, 8), pady=3)

        def _ent(var, fila, width=28):
            e = ttk.Entry(form, textvariable=var, width=width)
            e.grid(row=fila, column=1, sticky='ew', pady=3)
            return e

        def _cmb(var, valores, fila, width=26):
            cb = ttk.Combobox(form, textvariable=var, values=valores,
                              state='readonly', width=width)
            cb.grid(row=fila, column=1, sticky='ew', pady=3)
            cb.bind('<MouseWheel>', lambda e: 'break')
            return cb

        _d = self._obtener_datos_plantilla_formulario()

        _lbl("Nombre de la plantilla: *", 0)
        nv = tk.StringVar()
        en_nombre = _ent(nv, 0)
        en_nombre.focus()

        _lbl("Tipo:", 1)
        tipo_v = tk.StringVar(value=_d['tipo'])
        _cmb(tipo_v, TIPOS_EQUIPO, 1)

        _lbl("Marca:", 2)
        marca_v = tk.StringVar(value=_d['marca'])
        _ent(marca_v, 2)

        _lbl("Procesador:", 3)
        proc_v = tk.StringVar(value=_d['procesador'])
        _ent(proc_v, 3)

        _lbl("RAM (GB):", 4)
        ram_v = tk.StringVar(value=_d['ram'])
        _ent(ram_v, 4)

        _lbl("Almacenamiento:", 5)
        alm_v = tk.StringVar(value=_d['capacidad_almacenamiento'])
        _ent(alm_v, 5)

        _lbl("Gráfica:", 6)
        graf_v = tk.StringVar(value=_d['grafica'])
        _ent(graf_v, 6)

        _lbl("Sistema Operativo:", 7)
        so_v = tk.StringVar(value=_d['sistema_operativo'])
        _cmb(so_v, SISTEMAS_OPERATIVOS, 7)

        _lbl("Fecha Fabricación:", 8)
        fecha_frame2 = tk.Frame(form, bg=C['bg'])
        fecha_frame2.grid(row=8, column=1, sticky='w', pady=3)
        f_dia  = tk.StringVar(value=_d['fecha_dia'])
        f_mes  = tk.StringVar(value=_d['fecha_mes'])
        f_anio = tk.StringVar(value=_d['fecha_anio'])
        ttk.Entry(fecha_frame2, textvariable=f_dia,  width=4).pack(side=tk.LEFT)
        tk.Label(fecha_frame2, text="/", bg=C['bg'], fg=C['text']).pack(side=tk.LEFT)
        ttk.Entry(fecha_frame2, textvariable=f_mes,  width=4).pack(side=tk.LEFT)
        tk.Label(fecha_frame2, text="/", bg=C['bg'], fg=C['text']).pack(side=tk.LEFT)
        ttk.Entry(fecha_frame2, textvariable=f_anio, width=6).pack(side=tk.LEFT)
        tk.Label(fecha_frame2, text=" DD/MM/AAAA",
                 bg=C['bg'], fg=C['text_secondary'],
                 font=('Segoe UI', 7)).pack(side=tk.LEFT, padx=4)

        # -- Callback del checkbox --
        def _on_tomar_change(*_):
            if tomar_del_form.get():
                datos = self._obtener_datos_plantilla_formulario()
                tipo_v.set(datos['tipo'])
                marca_v.set(datos['marca'])
                proc_v.set(datos['procesador'])
                ram_v.set(datos['ram'])
                alm_v.set(datos['capacidad_almacenamiento'])
                graf_v.set(datos['grafica'])
                so_v.set(datos['sistema_operativo'])
                f_dia.set(datos['fecha_dia'])
                f_mes.set(datos['fecha_mes'])
                f_anio.set(datos['fecha_anio'])
            else:
                for v in (tipo_v, marca_v, proc_v, ram_v, alm_v,
                          graf_v, so_v, f_dia, f_mes, f_anio):
                    v.set('')

        tomar_del_form.trace_add('write', _on_tomar_change)

        # ── Asignar comando al botón guardar ───────────────────────────
        def _guardar():
            nombre = nv.get().strip()
            if not nombre:
                messagebox.showwarning("Aviso", "El nombre de la plantilla es obligatorio.", parent=nw)
                return

            fecha_fab = None
            try:
                dia = f_dia.get().strip()
                mes = f_mes.get().strip()
                anio = f_anio.get().strip()
                if dia and mes and anio:
                    fecha_fab = f"{anio}-{mes.zfill(2)}-{dia.zfill(2)}"
            except Exception:
                pass

            ram_str = ram_v.get().strip()
            ram_val = int(ram_str) if ram_str else None

            plantilla_datos = {
                'nombre':                  nombre,
                'tipo':                    tipo_v.get() or None,
                'marca':                   marca_v.get().strip() or None,
                'procesador':              proc_v.get().strip() or None,
                'ram':                     ram_val,
                'capacidad_almacenamiento': alm_v.get().strip() or None,
                'grafica':                 graf_v.get().strip() or None,
                'sistema_operativo':       so_v.get() or None,
                'fecha_fabricacion':       fecha_fab,
            }
            try:
                self.db.crear_plantilla(plantilla_datos)
                _al_cerrar()
                callback_recargar()
                messagebox.showinfo("✓ Creada",
                    f"Plantilla «{nombre}» guardada exitosamente.", parent=parent_win)
            except Exception as err:
                messagebox.showerror("Error", f"No se pudo crear la plantilla:\n{err}", parent=nw)

        btn_guardar.configure(command=_guardar)
        en_nombre.bind('<Return>', lambda e: _guardar())

    def _obtener_datos_plantilla_formulario(self):
        """
        Extrae del formulario SOLO los campos que se guardan en una plantilla:
        tipo, marca, procesador, ram, capacidad_almacenamiento, grafica,
        sistema_operativo y fecha_fabricacion (como dia/mes/anio separados).
        """
        try:
            alm_val = self.alm_widget.get_value() or ''
        except Exception:
            alm_val = ''
        return {
            'tipo':                    self.tipo_var.get(),
            'marca':                   self.marca_var.get().strip(),
            'procesador':              self.procesador_var.get().strip(),
            'ram':                     self.ram_var.get().strip(),
            'capacidad_almacenamiento': alm_val,
            'grafica':                 self.grafica_var.get().strip(),
            'sistema_operativo':       self.so_var.get() or None,
            'fecha_dia':               self.fecha_dia.get().strip(),
            'fecha_mes':               self.fecha_mes.get().strip(),
            'fecha_anio':              self.fecha_anio.get().strip(),
        }

    def _aplicar_plantilla(self, p):
        """
        Rellena el formulario con los datos de la plantilla.
        SOLO modifica especificaciones técnicas:
          Tipo, Marca, Procesador, RAM, Almacenamiento, Gráfica, S.O., Fecha Fabricación.
        NO modifica: Placa, Serial, MAC, Nombre equipo, Responsable, Usuario,
                     Secretaría, Ubicación, Oficina, Piso, ni ningún otro campo.
        """
        try:
            # Tipo de equipo
            if p.get('tipo'):
                self.tipo_var.set(p['tipo'])

            # Marca
            if p.get('marca'):
                self.marca_var.set(p['marca'])

            # Procesador
            if p.get('procesador'):
                self.procesador_var.set(p['procesador'])

            # RAM
            if p.get('ram') is not None:
                self.ram_var.set(str(p['ram']))

            # Almacenamiento
            if p.get('capacidad_almacenamiento'):
                self.alm_widget.set_value(p['capacidad_almacenamiento'])

            # Gráfica
            if p.get('grafica'):
                self.grafica_var.set(p['grafica'])

            # Sistema Operativo
            if p.get('sistema_operativo'):
                self.so_var.set(p['sistema_operativo'])

            # Fecha de Fabricación
            if p.get('fecha_fabricacion'):
                fecha = p['fecha_fabricacion']
                self.fecha_dia.set(str(fecha.day).zfill(2))
                self.fecha_mes.set(str(fecha.month).zfill(2))
                self.fecha_anio.set(str(fecha.year))

            logger.info(f"Plantilla '{p['nombre']}' aplicada al formulario"
                        " (campos de identificación y ubicación sin cambios)")
        except Exception as e:
            logger.error(f"Error al aplicar plantilla: {e}")
            messagebox.showerror("Error", f"No se pudo aplicar la plantilla:\n{e}")


    def _confirmar_almacenamiento(self):
        """
        Valida el widget de almacenamiento antes de guardar.
        - Sin errores          → True (continuar)
        - Con errores          → pregunta si desea guardar sin almacenamiento
                                 o volver a corregir.
          · "Guardar sin alm." → True  (se guardará None en la BD)
          · "Corregir"         → False (el usuario regresa al formulario)
        """
        errores = self.alm_widget.get_errores()
        if not errores:
            return True

        detalle = '\n'.join(f'  • {e}' for e in errores)
        mensaje = (
            "Se encontraron datos incompletos en el almacenamiento:\n\n"
            f"{detalle}\n\n"
            "¿Desea guardar el equipo sin datos de almacenamiento,\n"
            "o prefiere volver a corregirlo?"
        )
        respuesta = messagebox.askyesno(
            "⚠️  Almacenamiento incompleto",
            mensaje,
            icon='warning',
            default='no'   # botón "No" (Corregir) seleccionado por defecto
        )
        if respuesta:
            # El usuario eligió guardar sin almacenamiento → limpiar el widget
            self.alm_widget.limpiar()
        return respuesta

    def _on_pertenece_alcaldia_change(self, event=None):
        """Maneja el cambio en el combobox de Pertenece a la Alcaldía"""
        valor = self.pertenece_alcaldia_var.get()

        if valor == "No":
            # Mostrar el campo "Pertenece a"
            self.pertenece_a_label.grid(row=self.pertenece_a_row, column=0, sticky=tk.W, pady=5)
            self.pertenece_a_entry.grid(row=self.pertenece_a_row, column=1, sticky=tk.W, pady=5)
        else:
            # Ocultar el campo "Pertenece a"
            self.pertenece_a_label.grid_forget()
            self.pertenece_a_entry.grid_forget()
            # Limpiar el valor
            self.pertenece_a_var.set("")

    def configurar_columnas(self):
        """Diálogo para seleccionar qué columnas mostrar"""
        C = self.COLORS
        dialog = tk.Toplevel(self.root)
        dialog.title("⚙️ Configurar Columnas Visibles")
        dialog.geometry("520x680")
        dialog.transient(self.root)
        dialog.grab_set()
        self._aplicar_icono(dialog)
        dialog.configure(bg=C['bg'])

        # Centrar el diálogo
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - 260
        y = (dialog.winfo_screenheight() // 2) - 340
        dialog.geometry(f'520x680+{x}+{y}')

        # Título
        hdr = tk.Frame(dialog, bg=C['primary'], pady=10, padx=14)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="⚙️  Columnas visibles en la tabla",
                 bg=C['primary'], fg='#FFFFFF',
                 font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)
        tk.Label(hdr, text="  (# siempre visible)",
                 bg=C['primary'], fg='#B0C4DE',
                 font=('Segoe UI', 8)).pack(side=tk.LEFT)

        # Frame con scroll para las opciones
        canvas_frame = tk.Frame(dialog, bg=C['bg'])
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(8, 4))

        canvas = tk.Canvas(canvas_frame, bg=C['white'],
                           highlightthickness=1, highlightbackground=C['border'])
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=C['white'])

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        canvas_win = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind('<Configure>', lambda e: canvas.itemconfig(canvas_win, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        def _mwheel(e):
            canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
        canvas.bind('<Enter>', lambda e: canvas.bind_all('<MouseWheel>', _mwheel))
        canvas.bind('<Leave>', lambda e: canvas.unbind_all('<MouseWheel>'))

        # Variables para los checkboxes
        columnas_vars = {}

        # Grupos de columnas
        grupos = [
            ("📋  Identificación", ['placa', 'tiene_placa', 'nombre_equipo', 'serial']),
            ("👤  Responsable", ['responsable', 'usuario', 'tipo_usuario']),
            ("🖥  Tipo y Marca", ['tipo', 'marca']),
            ("💻  Especificaciones", ['procesador', 'ram', 'almacenamiento', 'grafica', 'mac', 'capacidades']),
            ("🛠  Software", ['so', 'windows_lic', 'version_office', 'office_lic', 'antivirus', 'software']),
            ("📍  Ubicación", ['secretaria', 'ubicacion', 'oficina', 'piso']),
            ("⚙️  Estado y Uso", ['tipo_usuario', 'usabilidad', 'estado_fisico', 'uso_equipo', 'criticidad']),
            ("🌐  Conectividad", ['dominio', 'conectividad']),
            ("📅  Fechas / Otros", ['fecha_fab', 'pertenece', 'observaciones']),
        ]
        # Evitar duplicados entre grupos (tipo_usuario aparece en 2 grupos)
        ya_mostrados = set()

        for grupo_nombre, cols_grupo in grupos:
            # Encabezado del grupo
            g_hdr = tk.Frame(scrollable_frame, bg=C['bg_dark'], pady=3)
            g_hdr.pack(fill=tk.X, padx=0, pady=(6, 2))
            tk.Label(g_hdr, text=grupo_nombre,
                     bg=C['bg_dark'], fg=C['primary'],
                     font=('Segoe UI', 8, 'bold'),
                     padx=10).pack(side=tk.LEFT)

            for col_id in cols_grupo:
                if col_id == 'num' or col_id not in self.todas_columnas:
                    continue
                if col_id in ya_mostrados:
                    continue
                ya_mostrados.add(col_id)
                col_info = self.todas_columnas[col_id]

                var = tk.BooleanVar(value=self.columnas_visibles.get(col_id, False))
                columnas_vars[col_id] = var

                cb_frame = tk.Frame(scrollable_frame, bg=C['white'])
                cb_frame.pack(fill=tk.X, padx=20, pady=2)

                cb = ttk.Checkbutton(cb_frame, text=col_info['text'], variable=var)
                cb.pack(anchor='w')

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Botones de ayuda
        helper_frame = tk.Frame(dialog, bg=C['bg'])
        helper_frame.pack(fill=tk.X, padx=12, pady=(2, 4))

        ttk.Button(helper_frame, text="✓ Seleccionar Todas",
                   style='Secondary.TButton',
                   command=lambda: [v.set(True) for v in columnas_vars.values()]).pack(
            side=tk.LEFT, padx=(0, 6))
        ttk.Button(helper_frame, text="✗ Quitar Todas",
                   style='Secondary.TButton',
                   command=lambda: [v.set(False) for v in columnas_vars.values()]).pack(
            side=tk.LEFT, padx=(0, 6))
        ttk.Button(helper_frame, text="↩  Predeterminadas",
                   style='Secondary.TButton',
                   command=lambda: [v.set(self.columnas_visibles.get(c, False))
                                    for c, v in columnas_vars.items()]).pack(side=tk.LEFT)

        # Botones principales
        btn_frame = tk.Frame(dialog, bg=C['bg'])
        btn_frame.pack(fill=tk.X, padx=12, pady=(0, 12))

        def aplicar():
            for col_id, var in columnas_vars.items():
                self.columnas_visibles[col_id] = var.get()
            self._aplicar_filtro_tabla()
            dialog.destroy()

        ttk.Button(btn_frame, text="✓  Aplicar y Cerrar",
                   style='Success.TButton',
                   command=aplicar).pack(side=tk.LEFT, padx=(0, 8), expand=True, fill=tk.X)
        ttk.Button(btn_frame, text="✗  Cancelar",
                   style='Secondary.TButton',
                   command=dialog.destroy).pack(side=tk.LEFT, expand=True, fill=tk.X)

        dialog.bind('<Return>', lambda e: aplicar())
        dialog.bind('<Escape>', lambda e: dialog.destroy())


    def ordenar_por_columna(self, columna):
        """Ordena la tabla por la columna seleccionada"""
        # Si es la misma columna, invertir el orden
        if self.columna_ordenada == columna:
            self.orden_inverso = not self.orden_inverso
        else:
            self.columna_ordenada = columna
            self.orden_inverso = False

        # Obtener todos los items
        items = [(self.tree.set(item, columna), item) for item in self.tree.get_children('')]

        # Ordenar
        try:
            # Intentar ordenar numéricamente
            items.sort(key=lambda x: float(x[0]) if x[0] and x[0] != 'Sin placa' else 0, reverse=self.orden_inverso)
        except ValueError:
            # Si falla, ordenar alfabéticamente
            items.sort(key=lambda x: x[0].lower() if x[0] else '', reverse=self.orden_inverso)

        # Reordenar items en el tree
        for index, (val, item) in enumerate(items):
            self.tree.move(item, '', index)

    def agregar_software(self):
        """Diálogo para agregar nuevo software"""
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return
        dialog = tk.Toplevel(self.root)
        dialog.title("Agregar Software")
        dialog.geometry("300x100")
        dialog.transient(self.root)
        dialog.grab_set()
        self._aplicar_icono(dialog)

        ttk.Label(dialog, text="Nombre del software:").pack(pady=10)
        nombre_var = tk.StringVar()
        entry = ttk.Entry(dialog, textvariable=nombre_var, width=40)
        entry.pack(pady=5)
        entry.focus()

        def guardar():
            nombre = nombre_var.get().strip()
            if nombre:
                try:
                    self.db.agregar_software(nombre)
                    self._recargar_software()
                    messagebox.showinfo("Éxito", f"Software '{nombre}' agregado correctamente")
                    dialog.destroy()
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo agregar el software: {e}")
            else:
                messagebox.showwarning("Advertencia", "Ingrese un nombre válido")

        ttk.Button(dialog, text="Guardar", command=guardar).pack(pady=10)
        entry.bind('<Return>', lambda e: guardar())

    def guardar_equipo(self):
        """Guarda un nuevo equipo con reconexión automática"""
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return

        # Validar campos requeridos
        if not self.responsable_var.get().strip():
            messagebox.showwarning("Advertencia", "El campo Responsable es obligatorio")
            return

        if not self.tipo_var.get():
            messagebox.showwarning("Advertencia", "Debe seleccionar un Tipo de equipo")
            return

        try:
            # ── Validar almacenamiento antes de preparar datos ────────
            if not self._confirmar_almacenamiento():
                return

            # Preparar datos
            datos = self._obtener_datos_formulario()

            # ── Verificar duplicados antes de guardar (v2.3) ──────────
            if not self._confirmar_duplicados(datos):
                return  # El usuario canceló

            # Log para depuración
            logger.info(f"Guardando equipo con {len(datos.get('software_ids', []))} programas de software")
            logger.debug(f"Software IDs: {datos.get('software_ids', [])}")

            # Guardar (con reintentos automáticos)
            equipo_id = self.db.agregar_equipo(datos)

            messagebox.showinfo("Éxito", f"Equipo guardado correctamente con ID: {equipo_id}")
            self.cargar_equipos()
            self._recargar_procesadores()  # actualizar sugerencias

        except psycopg2.OperationalError as e:
            logger.error(f"Error de conexión al guardar equipo: {e}")
            messagebox.showerror(
                "Error de Conexión",
                "Se perdió la conexión con la base de datos.\n\n"
                "El sistema intentó reconectar automáticamente pero falló.\n"
                "Por favor, verifica tu conexión a internet y vuelve a intentarlo.\n\n"
                "TUS DATOS NO SE PERDIERON: están guardados en el formulario."
            )
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el equipo: {e}")
            logger.error(f"Error al guardar equipo: {e}")

    def actualizar_equipo(self):
        """Actualiza el equipo seleccionado with reconexión automática"""
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return

        if not self.equipo_seleccionado:
            messagebox.showwarning("Advertencia", "Seleccione un equipo de la lista para actualizar")
            return

        # Validar campos requeridos
        if not self.responsable_var.get().strip():
            messagebox.showwarning("Advertencia", "El campo Responsable es obligatorio")
            return

        if not self.tipo_var.get():
            messagebox.showwarning("Advertencia", "Debe seleccionar un Tipo de equipo")
            return

        try:
            # ── Validar almacenamiento antes de preparar datos ────────
            if not self._confirmar_almacenamiento():
                return

            # Preparar datos
            datos = self._obtener_datos_formulario()

            # ── Verificar duplicados antes de actualizar (v2.3) ───────
            if not self._confirmar_duplicados(datos, excluir_id=self.equipo_seleccionado):
                return  # El usuario canceló

            # Actualizar
            self.db.actualizar_equipo(self.equipo_seleccionado, datos)

            messagebox.showinfo("Éxito", f"Equipo {self.equipo_seleccionado} actualizado correctamente")
            self.cargar_equipos()
            self._recargar_procesadores()  # actualizar sugerencias

        except Exception as e:
            messagebox.showerror("Error", f"No se pudo actualizar el equipo: {e}")
            logger.error(f"Error al actualizar equipo: {e}")

    def eliminar_equipo(self):
        """Elimina el equipo seleccionado"""
        if getattr(self, 'modo_visualizacion', False):
            self._mostrar_aviso_solo_lectura()
            return

        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Advertencia", "Seleccione un equipo para eliminar")
            return

        item = self.tree.item(selected[0])
        # Obtener el ID real desde los tags
        equipo_id = int(item['tags'][0])
        placa = item['values'][1]

        respuesta = messagebox.askyesno(
            "Confirmar eliminación",
            f"¿Está seguro de eliminar el equipo con placa {placa}?"
        )

        if respuesta:
            try:
                self.db.eliminar_equipo(equipo_id)
                messagebox.showinfo("Éxito", "Equipo eliminado correctamente")
                self.cargar_equipos()
                self.limpiar_formulario()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar el equipo: {e}")

    def cargar_equipos(self):
        """Carga todos los equipos en la tabla con columnas configurables (sin bloquear la UI)"""


        # Mostrar mensaje de carga
        self.contador_label.config(text="⏳ Cargando equipos...")

        def cargar_en_hilo():
            """Función que se ejecuta en un hilo separado"""
            try:
                # Esta operación puede tomar tiempo
                equipos = self.db.obtener_equipos()

                # Una vez obtenidos los datos, actualizar la UI en el hilo principal
                self.root.after(0, lambda: self._actualizar_tabla_equipos(equipos))

            except Exception as error:
                logger.error(f"Error al cargar equipos: {error}")
                error_msg = str(error)
                self.root.after(0, lambda msg=error_msg: self._mostrar_error_carga(msg))

        # Ejecutar en un hilo separado
        threading.Thread(target=cargar_en_hilo, daemon=True).start()

    def _actualizar_tabla_equipos(self, equipos):
        """Actualiza la tabla con los equipos obtenidos (se ejecuta en el hilo principal)"""
        try:
            # Guardar caché completo para filtrado
            self._equipos_cache = equipos
            # Aplicar el filtro de búsqueda actual
            self._aplicar_filtro_tabla()
        except Exception as e:
            logger.error(f"Error al actualizar tabla: {e}")
            messagebox.showerror("Error", f"No se pudo actualizar la tabla: {e}")

    def _aplicar_filtro_tabla(self):
        """Filtra y muestra los equipos en la tabla según el texto de búsqueda"""
        try:
            texto = self._busqueda_texto.strip().lower()
            equipos = self._equipos_cache

            # Filtrar si hay texto de búsqueda
            if texto:
                def _equipo_coincide(eq):
                    # Construir string buscable con todos los campos
                    campos = [
                        str(eq.get('placa', '') or ''),
                        str(eq.get('responsable', '') or ''),
                        str(eq.get('tipo', '') or ''),
                        str(eq.get('marca', '') or ''),
                        str(eq.get('secretaria', '') or ''),
                        str(eq.get('ubicacion', '') or ''),
                        str(eq.get('tiene_placa', '') or ''),
                        str(eq.get('nombre_equipo', '') or ''),
                        str(eq.get('serial', '') or ''),
                        str(eq.get('usuario', '') or ''),
                        str(eq.get('tipo_usuario', '') or ''),
                        str(eq.get('procesador', '') or ''),
                        str(eq.get('ram', '') or ''),
                        str(eq.get('capacidad_almacenamiento', '') or ''),
                        str(eq.get('grafica', '') or ''),
                        str(eq.get('mac', '') or ''),
                        str(eq.get('capacidades', '') or ''),
                        str(eq.get('sistema_operativo', '') or ''),
                        str(eq.get('windows_licenciado', '') or ''),
                        str(eq.get('version_office', '') or ''),
                        str(eq.get('office_licenciado', '') or ''),
                        str(eq.get('antivirus', '') or ''),
                        ', '.join(eq.get('software', []) or []),
                        str(eq.get('oficina', '') or ''),
                        str(eq.get('piso', '') or ''),
                        str(eq.get('usabilidad', '') or ''),
                        str(eq.get('estado_fisico', '') or ''),
                        str(eq.get('uso_equipo', '') or ''),
                        str(eq.get('criticidad', '') or ''),
                        str(eq.get('dominio', '') or ''),
                        str(eq.get('conectividad', '') or ''),
                        str(eq.get('pertenece_alcaldia', '') or ''),
                        str(eq.get('pertenece_a', '') or ''),
                        str(eq.get('observaciones', '') or ''),
                    ]
                    busqueda_str = ' '.join(campos).lower()
                    return texto in busqueda_str
                equipos = [eq for eq in equipos if _equipo_coincide(eq)]

            # Limpiar tabla
            for item in self.tree.get_children():
                self.tree.delete(item)

            total_general = len(self._equipos_cache)
            total_mostrados = len(equipos)

            if texto:
                self.contador_label.config(
                    text=f"Mostrando: {total_mostrados} de {total_general} equipos  (filtro activo)")
            else:
                self.contador_label.config(text=f"Total: {total_general} equipos")

            # Ocultar columnas no seleccionadas
            for col_id in self.todas_columnas.keys():
                if col_id == 'num':
                    self.tree.column(col_id,
                                     width=self.todas_columnas[col_id]['width'],
                                     minwidth=self.todas_columnas[col_id]['minwidth'])
                    continue
                if self.columnas_visibles.get(col_id, False):
                    col_info = self.todas_columnas[col_id]
                    self.tree.column(col_id,
                                     width=col_info['width'],
                                     minwidth=col_info['minwidth'],
                                     anchor=col_info['anchor'])
                else:
                    self.tree.column(col_id, width=0, minwidth=0)

            # Ordenar por placa (equipos sin placa al final)
            equipos_ordenados = sorted(equipos, key=lambda x: (
                x['placa'] == 'Sin placa',
                int(x['placa']) if x['placa'] != 'Sin placa' else 0
            ))

            # Insertar con número secuencial
            for idx, equipo in enumerate(equipos_ordenados, start=1):
                # Formatear datos para las nuevas columnas
                ram_str = f"{equipo.get('ram')} GB" if equipo.get('ram') else 'N/A'
                software_str = ', '.join(equipo.get('software', []) or []) or 'Ninguno'
                fecha_fab_str = (equipo['fecha_fabricacion'].strftime('%d/%m/%Y')
                                 if equipo.get('fecha_fabricacion') else 'N/A')

                datos = {
                    'num':           idx,
                    'placa':         equipo['placa'],
                    'responsable':   equipo['responsable'],
                    'tipo':          equipo['tipo'],
                    'marca':         equipo.get('marca') or 'N/A',
                    'secretaria':    equipo.get('secretaria') or 'N/A',
                    'ubicacion':     equipo.get('ubicacion') or 'N/A',
                    'tipo_usuario':  equipo.get('tipo_usuario') or 'N/A',
                    'so':            equipo.get('sistema_operativo') or 'N/A',
                    'conectividad':  equipo.get('conectividad') or 'N/A',
                    'estado_fisico': equipo.get('estado_fisico') or 'N/A',
                    'tiene_placa':   equipo.get('tiene_placa') or 'N/A',
                    'nombre_equipo': equipo.get('nombre_equipo') or 'N/A',
                    'serial':        equipo.get('serial') or 'N/A',
                    'usuario':       equipo.get('usuario') or 'N/A',
                    'procesador':    equipo.get('procesador') or 'N/A',
                    'ram':           ram_str,
                    'almacenamiento':equipo.get('capacidad_almacenamiento') or 'N/A',
                    'grafica':       equipo.get('grafica') or 'Integrada',
                    'mac':           equipo.get('mac') or 'N/A',
                    'capacidades':   equipo.get('capacidades') or 'N/A',
                    'windows_lic':   equipo.get('windows_licenciado') or 'N/A',
                    'version_office':equipo.get('version_office') or 'N/A',
                    'office_lic':    equipo.get('office_licenciado') or 'N/A',
                    'antivirus':     equipo.get('antivirus') or 'N/A',
                    'software':      software_str,
                    'oficina':       equipo.get('oficina') or 'N/A',
                    'piso':          str(equipo.get('piso')) if equipo.get('piso') else 'N/A',
                    'usabilidad':    equipo.get('usabilidad') or 'N/A',
                    'uso_equipo':    equipo.get('uso_equipo') or 'N/A',
                    'criticidad':    equipo.get('criticidad') or 'N/A',
                    'dominio':       equipo.get('dominio') or 'N/A',
                    'fecha_fab':     fecha_fab_str,
                    'pertenece':     equipo.get('pertenece_alcaldia') or 'N/A',
                    'observaciones': equipo.get('observaciones') or 'N/A',
                }

                valores_ordenados = tuple(datos[col] for col in self.todas_columnas.keys())
                tag = 'odd' if idx % 2 else 'even'
                self.tree.insert("", tk.END, values=valores_ordenados,
                                 tags=(str(equipo['id']), tag))

        except Exception as e:
            logger.error(f"Error al aplicar filtro tabla: {e}")
            messagebox.showerror("Error", f"No se pudo actualizar la tabla: {e}")

    def _on_busqueda_change(self, *args):
        """Callback cuando cambia el texto del buscador"""
        self._busqueda_texto = self._busqueda_var.get()
        # Solo filtrar si ya tenemos datos en caché
        if self._equipos_cache:
            self._aplicar_filtro_tabla()

    def _limpiar_busqueda(self):
        """Limpia el campo de búsqueda y muestra todos los equipos"""
        self._busqueda_var.set("")
        self._busqueda_texto = ""
        if self._equipos_cache:
            self._aplicar_filtro_tabla()

    def _mostrar_error_carga(self, error_msg):
        """Muestra un error de carga"""
        self.contador_label.config(text="Error al cargar")
        messagebox.showerror("Error", f"No se pudieron cargar los equipos: {error_msg}")

    def on_tree_select(self, event):
        """Maneja la selección de un equipo en la tabla"""

        selected = self.tree.selection()
        if selected:
            item = self.tree.item(selected[0])
            # Obtener el ID real desde los tags
            equipo_id = int(item['tags'][0])
            self.equipo_seleccionado = equipo_id
            self._cargar_equipo_en_formulario(equipo_id)

    def _cargar_equipo_en_formulario(self, equipo_id):
        """Carga los datos de un equipo en el formulario (sin bloquear la UI)"""

        def cargar_en_hilo():
            """Función que se ejecuta en un hilo separado"""
            try:
                equipos = self.db.obtener_equipos()
                equipo = next((e for e in equipos if e['id'] == equipo_id), None)

                if equipo:
                    # Software del equipo
                    software_ids = self.db.obtener_software_equipo(equipo_id)

                    # Actualizar UI en el hilo principal
                    self.root.after(0, lambda: self._actualizar_formulario_con_equipo(equipo, software_ids))

            except Exception as e:
                logger.error(f"Error al cargar equipo en formulario: {e}")

        # Ejecutar en un hilo separado
        threading.Thread(target=cargar_en_hilo, daemon=True).start()

    def _actualizar_formulario_con_equipo(self, equipo, software_ids):
        """Actualiza el formulario con los datos del equipo (se ejecuta en el hilo principal)"""
        try:
            # Placa
            if equipo['placa'] != 'Sin placa':
                self.placa_var.set(equipo['placa'])
            else:
                self.placa_var.set("")

            # Tiene Placa
            if equipo.get('tiene_placa'):
                self.tiene_placa_var.set(equipo['tiene_placa'])
            else:
                self.tiene_placa_var.set("")

            # Nombre del Equipo
            if equipo.get('nombre_equipo'):
                self.nombre_equipo_var.set(equipo['nombre_equipo'])
            else:
                self.nombre_equipo_var.set("")

            # Serial
            if equipo.get('serial'):
                self.serial_var.set(equipo['serial'])
            else:
                self.serial_var.set("")

            # Responsable y Usuario
            self.responsable_var.set(equipo['responsable'])
            if equipo.get('usuario'):
                self.usuario_var.set(equipo['usuario'])
            else:
                self.usuario_var.set("")

            # Tipo Usuario
            if equipo.get('tipo_usuario'):
                self.tipo_usuario_var.set(equipo['tipo_usuario'])
            else:
                self.tipo_usuario_var.set("")

            # Tipo
            self.tipo_var.set(equipo['tipo'])

            # Especificaciones técnicas
            if equipo.get('marca'):
                self.marca_var.set(equipo['marca'])
            else:
                self.marca_var.set("")

            if equipo.get('procesador'):
                self.procesador_var.set(equipo['procesador'])
            else:
                self.procesador_var.set("")

            if equipo.get('ram'):
                self.ram_var.set(str(equipo['ram']))
            else:
                self.ram_var.set("")

            if equipo.get('capacidad_almacenamiento'):
                self.alm_widget.set_value(equipo['capacidad_almacenamiento'])
            else:
                self.alm_widget.limpiar()

            if equipo.get('grafica'):
                self.grafica_var.set(equipo['grafica'])
            else:
                self.grafica_var.set("")

            if equipo.get('mac'):
                self.mac_var.set(equipo['mac'])
            else:
                self.mac_var.set("")

            # Capacidades
            self._actualizar_texto_bloqueado(self.capacidades_text, equipo.get('capacidades') or '')

            # Software
            if equipo.get('sistema_operativo'):
                self.so_var.set(equipo['sistema_operativo'])
            else:
                self.so_var.set("")

            if equipo.get('windows_licenciado'):
                self.windows_licenciado_var.set(equipo['windows_licenciado'])
            else:
                self.windows_licenciado_var.set("")

            if equipo.get('version_office'):
                self.version_office_var.set(equipo['version_office'])
            else:
                self.version_office_var.set("")

            if equipo.get('office_licenciado'):
                self.office_licenciado_var.set(equipo['office_licenciado'])
            else:
                self.office_licenciado_var.set("")

            if equipo.get('antivirus'):
                self.antivirus_var.set(equipo['antivirus'])
            else:
                self.antivirus_var.set("")

            # Software — reconstruir el dual-list para este equipo
            self.software_listbox.delete(0, tk.END)
            self.software_disponible_lb.delete(0, tk.END)
            for soft_id in self.software_ids_ordenados:
                nombre = self.software_dict.get(soft_id, "")
                if nombre:
                    if soft_id in software_ids:
                        self.software_listbox.insert(tk.END, nombre)
                    else:
                        self.software_disponible_lb.insert(tk.END, nombre)

            # Ubicación
            if equipo.get('secretaria'):
                self.secretaria_var.set(equipo['secretaria'])
            else:
                self.secretaria_var.set("")

            if equipo.get('ubicacion'):
                self.ubicacion_var.set(equipo['ubicacion'])
            else:
                self.ubicacion_var.set("")

            if equipo.get('oficina'):
                self.oficina_var.set(equipo['oficina'])
            else:
                self.oficina_var.set("")

            if equipo.get('piso'):
                self.piso_var.set(str(equipo['piso']))
            else:
                self.piso_var.set("")

            # Estado y Uso
            if equipo.get('usabilidad'):
                self.usabilidad_var.set(equipo['usabilidad'])
            else:
                self.usabilidad_var.set("")

            if equipo.get('estado_fisico'):
                self.estado_fisico_var.set(equipo['estado_fisico'])
            else:
                self.estado_fisico_var.set("")

            if equipo.get('uso_equipo'):
                self.uso_equipo_var.set(equipo['uso_equipo'])
            else:
                self.uso_equipo_var.set("")

            if equipo.get('criticidad'):
                self.criticidad_var.set(equipo['criticidad'])
            else:
                self.criticidad_var.set("")

            # Conectividad
            if equipo.get('dominio'):
                self.dominio_var.set(equipo['dominio'])
            else:
                self.dominio_var.set("")

            if equipo.get('conectividad'):
                self.conectividad_var.set(equipo['conectividad'])
            else:
                self.conectividad_var.set("")

            # Fecha
            if equipo.get('fecha_fabricacion'):
                fecha = equipo['fecha_fabricacion']
                self.fecha_dia.set(str(fecha.day).zfill(2))
                self.fecha_mes.set(str(fecha.month).zfill(2))
                self.fecha_anio.set(str(fecha.year))
            else:
                self.fecha_dia.set("")
                self.fecha_mes.set("")
                self.fecha_anio.set("")

            # Propiedad
            if equipo.get('pertenece_alcaldia'):
                self.pertenece_alcaldia_var.set(equipo['pertenece_alcaldia'])
                # Trigger el evento para mostrar/ocultar campo
                self._on_pertenece_alcaldia_change()

                if equipo.get('pertenece_alcaldia') == "No" and equipo.get('pertenece_a'):
                    self.pertenece_a_var.set(equipo['pertenece_a'])
            else:
                self.pertenece_alcaldia_var.set("")
                self.pertenece_a_var.set("")

            # Observaciones
            self._actualizar_texto_bloqueado(self.observaciones_text, equipo.get('observaciones') or '')
            self._deshabilitar_formulario_visualizacion()

        except Exception as e:
            logger.error(f"Error al actualizar formulario con equipo: {e}")

    def ver_detalles(self):
        """Muestra los detalles completos del equipo seleccionado"""

        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Advertencia", "Seleccione un equipo para ver detalles")
            return

        item = self.tree.item(selected[0])
        # Obtener el ID real desde los tags
        equipo_id = int(item['tags'][0])

        try:
            equipos = self.db.obtener_equipos()
            equipo = next((e for e in equipos if e['id'] == equipo_id), None)

            if equipo:
                # Crear ventana de detalles
                dialog = tk.Toplevel(self.root)
                dialog.title(f"Detalles del Equipo ID: {equipo_id}")
                dialog.geometry("500x600")
                dialog.transient(self.root)
                self._aplicar_icono(dialog)

                # Texto con detalles
                text = scrolledtext.ScrolledText(dialog, wrap=tk.WORD, width=60, height=35)
                text.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)

                # Formatear información
                info = f"""
╔════════════════════════════════════════════════════════════╗
║              DETALLES DEL EQUIPO ID: {equipo_id}
╚════════════════════════════════════════════════════════════╝

📋 INFORMACIÓN GENERAL
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Placa: {equipo['placa']}
• Tiene Placa: {equipo.get('tiene_placa') or 'No especificado'}
• Nombre del Equipo: {equipo.get('nombre_equipo') or 'No especificado'}
• Serial: {equipo.get('serial') or 'No especificado'}
• Responsable: {equipo['responsable']}
• Usuario: {equipo.get('usuario') or 'No especificado'}
• Tipo Usuario: {equipo.get('tipo_usuario') or 'No especificado'}
• Tipo: {equipo['tipo']}

💻 ESPECIFICACIONES TÉCNICAS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Marca: {equipo.get('marca') or 'No especificada'}
• Procesador: {equipo.get('procesador') or 'No especificado'}
• RAM: {str(equipo.get('ram')) + ' GB' if equipo.get('ram') else 'No especificada'}
• Almacenamiento: {equipo.get('capacidad_almacenamiento') or 'No especificado'}
• Gráfica: {equipo.get('grafica') or 'Integrada'}
• MAC: {equipo.get('mac') or 'No especificada'}
• Capacidades Adicionales: {equipo.get('capacidades') or 'No especificadas'}

🖥️ SOFTWARE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Sistema Operativo: {equipo.get('sistema_operativo') or 'No especificado'}
• Windows Licenciado: {equipo.get('windows_licenciado') or 'No especificado'}
• Versión Office: {equipo.get('version_office') or 'No especificada'}
• Office Licenciado: {equipo.get('office_licenciado') or 'No especificado'}
• Antivirus: {equipo.get('antivirus') or 'No especificado'}

🛠️ SOFTWARE INSTALADO
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
{chr(10).join('• ' + s for s in equipo['software']) if equipo['software'] else '• Ninguno registrado'}

📍 UBICACIÓN
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Secretaría: {equipo.get('secretaria') or 'No asignada'}
• Ubicación: {equipo.get('ubicacion') or 'No especificada'}
• Oficina: {equipo.get('oficina') or 'No especificada'}
• Piso: {equipo.get('piso') or 'No especificado'}

🏢 PROPIEDAD
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Pertenece a la Alcaldía: {equipo.get('pertenece_alcaldia') or 'No especificado'}
• Pertenece a: {equipo.get('pertenece_a') or 'N/A'}
⚙️ ESTADO Y USO
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Usabilidad: {equipo.get('usabilidad') or 'No especificada'}
• Estado Físico: {equipo.get('estado_fisico') or 'No especificado'}
• Uso del Equipo: {equipo.get('uso_equipo') or 'No especificado'}
• Criticidad: {equipo.get('criticidad') or 'No especificada'}

🌐 CONECTIVIDAD
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• En Dominio: {equipo.get('dominio') or 'No especificado'}
• Conectividad: {equipo.get('conectividad') or 'No especificada'}

📅 FECHAS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Fecha de Fabricación: {equipo.get('fecha_fabricacion') or 'No especificada'}
• Fecha de Registro: {equipo['fecha_registro'].strftime('%Y-%m-%d %H:%M:%S') if equipo.get('fecha_registro') else 'N/A'}

📝 OBSERVACIONES
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
{equipo.get('observaciones') or 'Sin observaciones'}
"""

                text.insert('1.0', info)
                text.config(state=tk.DISABLED)

                ttk.Button(dialog, text="Cerrar", command=dialog.destroy).pack(pady=10)

        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los detalles: {e}")

    def exportar_excel(self):
        """Exporta los equipos a un archivo Excel"""

        try:
            # Obtener todos los equipos
            equipos = self.db.obtener_equipos()

            if not equipos:
                messagebox.showwarning("Advertencia", "No hay equipos para exportar")
                return

            # Pedir al usuario dónde guardar el archivo
            archivo = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                initialfile=f"Inventario_Equipos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            if not archivo:
                return  # Usuario canceló

            # Crear el libro de Excel
            wb = Workbook()
            ws = wb.active
            ws.title = "Inventario de Equipos"

            # Definir encabezados
            encabezados = [
                "Placa", "Tiene Placa", "Nombre Equipo", "Serial", "Responsable", "Usuario",
                "Tipo Usuario", "Tipo", "Marca", "Procesador", "RAM", "Almacenamiento",
                "Gráfica", "MAC", "Capacidades Adicionales", "Sistema Operativo",
                "Windows Licenciado", "Versión Office", "Office Licenciado", "Antivirus", "Software Utilizado",
                "Secretaría", "Ubicación", "Oficina", "Piso", "Usabilidad", "Estado Físico",
                "Uso Equipo", "Criticidad", "Dominio", "Conectividad", "Pertenece a la Alcaldía",
                "Pertenece a", "Fecha Fabricación", "Observaciones", "Fecha Registro"
            ]

            # Estilo para encabezados
            header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Escribir encabezados
            for col, encabezado in enumerate(encabezados, start=1):
                cell = ws.cell(row=1, column=col)
                cell.value = encabezado
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_alignment

            # Ajustar ancho de columnas
            anchos = [12, 12, 20, 20, 25, 25, 20, 25, 20, 25, 10, 18, 25, 18, 30, 18, 18, 18, 18, 12, 40, 35, 25, 25, 8, 20, 20, 15, 12, 12, 18, 20, 25, 18, 40, 20]
            for col, ancho in enumerate(anchos, start=1):
                columna_letra = self._obtener_letra_columna(col)
                ws.column_dimensions[columna_letra].width = ancho

            # Ordenar equipos por placa
            equipos_ordenados = sorted(equipos, key=lambda x: (
                x['placa'] == 'Sin placa',
                int(x['placa']) if x['placa'] != 'Sin placa' else 0
            ))

            # Escribir datos
            for row, equipo in enumerate(equipos_ordenados, start=2):
                # Software separado por comas con espacio
                software_str = ", ".join(equipo['software']) if equipo['software'] else "Ninguno"

                # Formatear fecha de fabricación
                fecha_fab = equipo.get('fecha_fabricacion').strftime('%d/%m/%Y') if equipo.get('fecha_fabricacion') else "No especificada"

                # Formatear fecha de registro
                fecha_reg = equipo.get('fecha_registro').strftime('%d/%m/%Y %H:%M') if equipo.get('fecha_registro') else "N/A"

                # Formatear RAM con "GB"
                ram_str = f"{equipo.get('ram')} GB" if equipo.get('ram') else 'No especificada'

                datos_fila = [
                    equipo['placa'],
                    equipo.get('tiene_placa') or "No especificado",
                    equipo.get('nombre_equipo') or "No especificado",
                    equipo.get('serial') or "No especificado",
                    equipo['responsable'],
                    equipo.get('usuario') or "No especificado",
                    equipo.get('tipo_usuario') or "No especificado",
                    equipo['tipo'],
                    equipo.get('marca') or "No especificada",
                    equipo.get('procesador') or "No especificado",
                    ram_str,
                    equipo.get('capacidad_almacenamiento') or "No especificado",
                    equipo.get('grafica') or "Integrada",
                    equipo.get('mac') or "No especificada",
                    equipo.get('capacidades') or "No especificadas",
                    equipo.get('sistema_operativo') or "No especificado",
                    equipo.get('windows_licenciado') or "No especificado",
                    equipo.get('version_office') or "No especificada",
                    equipo.get('office_licenciado') or "No especificado",
                    equipo.get('antivirus') or "No especificado",
                    software_str,
                    equipo.get('secretaria') or "No asignada",
                    equipo.get('ubicacion') or "No especificada",
                    equipo.get('oficina') or "No especificada",
                    equipo.get('piso') or "No especificado",
                    equipo.get('usabilidad') or "No especificada",
                    equipo.get('estado_fisico') or "No especificado",
                    equipo.get('uso_equipo') or "No especificado",
                    equipo.get('criticidad') or "No especificada",
                    equipo.get('dominio') or "No especificado",
                    equipo.get('conectividad') or "No especificada",
                    equipo.get('pertenece_alcaldia') or "No especificado",
                    equipo.get('pertenece_a') or "N/A",
                    fecha_fab,
                    equipo.get('observaciones') or "Sin observaciones",
                    fecha_reg
                ]

                for col, valor in enumerate(datos_fila, start=1):
                    cell = ws.cell(row=row, column=col)
                    cell.value = valor
                    cell.alignment = Alignment(vertical="top", wrap_text=True)

            # Ajustar altura de filas
            ws.row_dimensions[1].height = 30
            for row in range(2, len(equipos_ordenados) + 2):
                ws.row_dimensions[row].height = 40

            # Guardar archivo
            wb.save(archivo)

            messagebox.showinfo(
                "Éxito",
                f"Archivo exportado exitosamente:\n{archivo}\n\nTotal de equipos: {len(equipos_ordenados)}"
            )
            logger.info(f"Equipos exportados a Excel: {archivo}")

        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar a Excel: {e}")
            logger.error(f"Error al exportar a Excel: {e}")

    def limpiar_formulario(self):
        """Limpia todos los campos del formulario"""

        self.placa_var.set("")
        self.tiene_placa_var.set("")
        self.nombre_equipo_var.set("")
        self.serial_var.set("")
        self.responsable_var.set("")
        self.usuario_var.set("")
        self.tipo_usuario_var.set("")
        self.tipo_var.set("")

        # Especificaciones
        self.marca_var.set("")
        self.procesador_var.set("")
        self.ram_var.set("")
        self.alm_widget.limpiar()
        self.grafica_var.set("")
        self.mac_var.set("")
        self._actualizar_texto_bloqueado(self.capacidades_text, '')

        # Software — restaurar dual-list: mover instalados de vuelta a disponibles
        self.so_var.set("")
        self.windows_licenciado_var.set("")
        self.version_office_var.set("")
        self.office_licenciado_var.set("")
        self.antivirus_var.set("")
        self.software_listbox.delete(0, tk.END)
        self.software_disponible_lb.delete(0, tk.END)
        for soft_id in self.software_ids_ordenados:
            nombre = self.software_dict.get(soft_id, "")
            if nombre:
                self.software_disponible_lb.insert(tk.END, nombre)

        # Ubicación
        self.secretaria_var.set("")
        self.ubicacion_var.set("")
        self.oficina_var.set("")
        self.piso_var.set("")

        # Estado y Uso
        self.usabilidad_var.set("")
        self.estado_fisico_var.set("")
        self.uso_equipo_var.set("")
        self.criticidad_var.set("")

        # Conectividad
        self.dominio_var.set("")
        self.conectividad_var.set("")

        # Fecha
        self.fecha_dia.set("")
        self.fecha_mes.set("")
        self.fecha_anio.set("")

        # Propiedad
        self.pertenece_alcaldia_var.set("")
        self.pertenece_a_var.set("")
        # Ocultar campo "Pertenece a"
        self.pertenece_a_label.grid_forget()
        self.pertenece_a_entry.grid_forget()

        # Observaciones
        self._actualizar_texto_bloqueado(self.observaciones_text, '')

        self.equipo_seleccionado = None
        self._deshabilitar_formulario_visualizacion()

    def _obtener_datos_formulario(self):
        """Obtiene los datos del formulario en formato de diccionario"""

        datos = {}

        # Placa (puede ser None)
        placa_str = self.placa_var.get().strip()
        datos['placa'] = int(placa_str) if placa_str else None

        # Tiene Placa
        datos['tiene_placa'] = self.tiene_placa_var.get() or None

        # Nombre del Equipo
        datos['nombre_equipo'] = self.nombre_equipo_var.get().strip() or None

        # Serial
        datos['serial'] = self.serial_var.get().strip() or None

        # Responsable
        datos['responsable'] = self.responsable_var.get().strip()

        # Usuario
        datos['usuario'] = self.usuario_var.get().strip() or None

        # Tipo Usuario
        datos['tipo_usuario'] = self.tipo_usuario_var.get() or None

        # Tipo
        datos['tipo'] = self.tipo_var.get()

        # Especificaciones técnicas
        datos['marca'] = self.marca_var.get().strip() or None
        datos['procesador'] = normalizar_procesador(self.procesador_var.get().strip()) or None

        # RAM (solo guardar número)
        ram_str = self.ram_var.get().strip()
        datos['ram'] = int(ram_str) if ram_str else None

        datos['capacidad_almacenamiento'] = self.alm_widget.get_value() or None
        datos['grafica'] = self.grafica_var.get().strip() or 'Integrada'
        datos['mac'] = self.mac_var.get().strip() or None

        # Capacidades (campo de texto adicional)
        datos['capacidades'] = self.capacidades_text.get('1.0', tk.END).strip() or None

        # Software
        datos['sistema_operativo'] = self.so_var.get() or None
        datos['windows_licenciado'] = self.windows_licenciado_var.get() or None
        datos['version_office'] = self.version_office_var.get() or None
        datos['office_licenciado'] = self.office_licenciado_var.get() or None
        datos['antivirus'] = self.antivirus_var.get() or None

        # Software instalado (todos los items de la lista "Instalado en equipo")
        nombres_instalados = list(self.software_listbox.get(0, tk.END))
        # Construir reverse-dict nombre -> id para buscar rápido
        nombre_a_id = {v: k for k, v in self.software_dict.items()}
        datos['software_ids'] = [nombre_a_id[nombre] for nombre in nombres_instalados if nombre in nombre_a_id]

        # Ubicación
        secretaria_nombre = self.secretaria_var.get()
        datos['secretaria_id'] = next(
            (k for k, v in self.secretarias_dict.items() if v == secretaria_nombre),
            None
        )
        datos['ubicacion'] = self.ubicacion_var.get().strip() or None
        datos['oficina'] = self.oficina_var.get().strip() or None

        # Piso (solo número)
        piso_str = self.piso_var.get().strip()
        datos['piso'] = int(piso_str) if piso_str else None

        # Estado y Uso
        datos['usabilidad'] = self.usabilidad_var.get() or None
        datos['estado_fisico'] = self.estado_fisico_var.get() or None
        datos['uso_equipo'] = self.uso_equipo_var.get() or None
        datos['criticidad'] = self.criticidad_var.get() or None

        # Conectividad
        datos['dominio'] = self.dominio_var.get() or None
        datos['conectividad'] = self.conectividad_var.get() or None

        # Fecha
        try:
            dia = self.fecha_dia.get().strip()
            mes = self.fecha_mes.get().strip()
            anio = self.fecha_anio.get().strip()

            if dia and mes and anio:
                datos['fecha_fabricacion'] = f"{anio}-{mes.zfill(2)}-{dia.zfill(2)}"
            else:
                datos['fecha_fabricacion'] = None
        except:
            datos['fecha_fabricacion'] = None

        # Propiedad
        pertenece_alcaldia_valor = self.pertenece_alcaldia_var.get()
        if pertenece_alcaldia_valor == "Sí":
            datos['pertenece_alcaldia'] = 'Alcaldia'
            datos['pertenece_a'] = None
        elif pertenece_alcaldia_valor == "No":
            datos['pertenece_alcaldia'] = self.pertenece_a_var.get().strip() or 'No especificado'
            datos['pertenece_a'] = self.pertenece_a_var.get().strip() or None
        else:
            datos['pertenece_alcaldia'] = None
            datos['pertenece_a'] = None

        # Observaciones
        datos['observaciones'] = self.observaciones_text.get('1.0', tk.END).strip() or None

        return datos
