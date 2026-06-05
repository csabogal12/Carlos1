# -*- coding: utf-8 -*-
"""
============================================================================
  ALIMENTADOR DE LA HOJA "Plan_Real"
  Archivo: AC_Tenaris_5.56MWP  (y compatibles con la misma estructura)
============================================================================

Programa con interfaz grafica (Tkinter) para agregar registros a la hoja
"Plan_Real" de forma facil y sin tener que rellenar a mano las ~362
columnas diarias.

QUE HACE
--------
1. Abre el archivo Excel y lee la hoja "Plan_Real".
2. Muestra un formulario con todos los campos (FRENTE, Capitulo, Actividad,
   Naturaleza, Proveedor, Valor unitario, fechas, etc.). Los campos con
   valores conocidos aparecen como listas desplegables que se llenan
   automaticamente con lo que ya existe en la hoja.
3. Usted indica una FECHA INICIO, una FECHA FIN y una CANTIDAD DIARIA, y el
   programa rellena solo todas las columnas de dias correspondientes.
4. Calcula automaticamente:
       Cantidad Total = suma de las cantidades diarias
       Costo Total    = Valor unitario  x  Cantidad Total
       Duracion       = numero de dias del rango
5. Agrega el registro como una fila nueva al final de los datos.
6. Antes de guardar crea una copia de seguridad del Excel (.bak).

REQUISITOS
----------
- Python 3.8 o superior (Tkinter viene incluido con Python).
- La libreria openpyxl. Si no la tiene, instale con:
       pip install openpyxl

COMO USARLO
-----------
       python alimentar_plan_real.py

Luego seleccione el archivo Excel cuando se lo pida (o use el boton
"Abrir Excel...").

NOTA IMPORTANTE
---------------
openpyxl reescribe todo el libro al guardar. Las formulas se conservan,
pero algunos elementos avanzados (graficos, tablas dinamicas) podrian
perderse. Por eso el programa SIEMPRE crea una copia .bak antes de guardar.
Trabaje sobre una copia si el archivo original es critico.
============================================================================
"""

import os
import sys
import shutil
import datetime as dt

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: falta la libreria 'openpyxl'.")
    print("Instalela con:  pip install openpyxl")
    sys.exit(1)

# Tkinter se importa de forma diferida (solo se necesita para la interfaz
# grafica). Asi el "motor" (clase LibroPlanReal) puede usarse o probarse en
# entornos sin Tkinter. La GUI se carga al llamar a main().
tk = ttk = filedialog = messagebox = None


def _cargar_tkinter():
    global tk, ttk, filedialog, messagebox
    import tkinter as _tk
    from tkinter import ttk as _ttk, filedialog as _fd, messagebox as _mb
    tk, ttk, filedialog, messagebox = _tk, _ttk, _fd, _mb


# Intentamos cargar Tkinter al importar. Si no esta disponible (por ejemplo en
# un servidor sin entorno grafico), el motor LibroPlanReal sigue funcionando y
# App usara una clase base ficticia; la GUI solo se exige al ejecutar main().
try:
    _cargar_tkinter()
    _BaseTk = tk.Tk
except Exception:
    _BaseTk = object


# ---------------------------------------------------------------------------
# Constantes de la estructura de la hoja "Plan_Real"
# ---------------------------------------------------------------------------
SHEET_NAME = "Plan_Real"
HEADER_ROW = 4          # fila con los encabezados
FIRST_DATA_ROW = 5      # primera fila de datos
DATE_ROW = 1            # fila 1: fechas reales (datetime) por columna
FIRST_DATE_COL = 23     # primera columna de dias
CUTOFF_LABEL_ROW = 2    # fila 2: "Fecha CORTE" + fecha

# Columnas de metadatos (numero de columna -> nombre del campo)
META_COLUMNS = {
    1:  "FRENTE",
    2:  "Capitulo General",
    3:  "F6",
    4:  "Actividad",
    5:  "Clase de coste",
    6:  "Naturaleza",
    7:  "Descr. Naturaleza",
    8:  "Descrip.clases coste",
    9:  "Texto breve ampliado",
    10: "UM",
    11: "Valor unit",
    12: "Servicio Suministrador",
    13: "F6 Suministrador",
    14: "Proveedor",
    15: "Duracion",
    16: "Fecha de Ingreso",
    17: "Fecha de Retiro",
    18: "Fecha Inicio",
    19: "Fecha Corte",
    20: "Cant_Total",
    21: "Cantidad_Consumo",
    22: "Columna1",
}

# Columnas de totales (a la derecha de las columnas de dias)
COL_CANTIDAD_TOTAL = 385
COL_COSTO_TOTAL = 386

# Campos que se muestran como lista desplegable (combobox)
COMBO_FIELDS = {1, 2, 3, 4, 5, 6, 7, 8, 10, 14}

# Campos que son fechas
DATE_FIELDS = {16, 17, 18, 19}

# Campos numericos
NUMERIC_FIELDS = {11, 15, 20, 21}


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def parse_fecha(texto):
    """Convierte un texto a datetime. Acepta dd/mm/aaaa, d/m/aaaa, aaaa-mm-dd."""
    texto = (texto or "").strip()
    if not texto:
        return None
    formatos = ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y")
    for fmt in formatos:
        try:
            return dt.datetime.strptime(texto, fmt)
        except ValueError:
            continue
    raise ValueError("Fecha invalida: '%s'. Use el formato dd/mm/aaaa." % texto)


def fecha_a_texto(valor):
    """Convierte un datetime/date a 'dd/mm/aaaa' para mostrar."""
    if isinstance(valor, (dt.datetime, dt.date)):
        return valor.strftime("%d/%m/%Y")
    return "" if valor is None else str(valor)


def solo_fecha(valor):
    """Normaliza a date (sin hora) para comparar."""
    if isinstance(valor, dt.datetime):
        return valor.date()
    if isinstance(valor, dt.date):
        return valor
    return None


# ---------------------------------------------------------------------------
# Logica del libro de Excel
# ---------------------------------------------------------------------------
class LibroPlanReal:
    """Encapsula la lectura/escritura de la hoja Plan_Real."""

    def __init__(self, ruta):
        self.ruta = ruta
        self.wb = openpyxl.load_workbook(ruta, data_only=False)
        if SHEET_NAME not in self.wb.sheetnames:
            raise ValueError(
                "El archivo no tiene la hoja '%s'. Hojas: %s"
                % (SHEET_NAME, ", ".join(self.wb.sheetnames))
            )
        self.ws = self.wb[SHEET_NAME]
        self.fecha_a_col = {}     # date -> numero de columna
        self.col_a_fecha = {}     # numero de columna -> date
        self._mapear_fechas()
        self.ultima_fila_datos = self._detectar_ultima_fila()

    def _mapear_fechas(self):
        """Lee la fila 1 y construye el mapa fecha <-> columna."""
        col = FIRST_DATE_COL
        while True:
            v = self.ws.cell(row=DATE_ROW, column=col).value
            if v is None:
                # algunos archivos pueden tener huecos; cortamos al primer hueco
                # despues de haber encontrado al menos una fecha
                if self.fecha_a_col:
                    break
                col += 1
                if col > 2000:
                    break
                continue
            f = solo_fecha(v)
            if f is not None:
                self.fecha_a_col[f] = col
                self.col_a_fecha[col] = f
            col += 1
            if col > 5000:
                break
        if not self.fecha_a_col:
            raise ValueError(
                "No se encontraron fechas en la fila 1 a partir de la columna %d."
                % FIRST_DATE_COL
            )
        self.primera_fecha = min(self.fecha_a_col)
        self.ultima_fecha = max(self.fecha_a_col)
        self.primera_col_fecha = min(self.col_a_fecha)
        self.ultima_col_fecha = max(self.col_a_fecha)

    def _detectar_ultima_fila(self):
        """Encuentra la ultima fila con datos (columna 1 no vacia)."""
        ultima = HEADER_ROW
        for fila in range(FIRST_DATA_ROW, self.ws.max_row + 1):
            if self.ws.cell(row=fila, column=1).value not in (None, ""):
                ultima = fila
        return ultima

    def fecha_corte_global(self):
        """Lee la 'Fecha CORTE' global de la fila 2."""
        for c in range(1, 6):
            v = self.ws.cell(row=CUTOFF_LABEL_ROW, column=c).value
            if isinstance(v, (dt.datetime, dt.date)):
                return solo_fecha(v)
        return None

    def valores_unicos(self, col):
        """Devuelve los valores distintos existentes en una columna (para combos)."""
        vistos = []
        seen = set()
        for fila in range(FIRST_DATA_ROW, self.ultima_fila_datos + 1):
            v = self.ws.cell(row=fila, column=col).value
            if v not in (None, ""):
                s = str(v)
                if s not in seen:
                    seen.add(s)
                    vistos.append(s)
        return sorted(vistos)

    def columnas_para_rango(self, fecha_ini, fecha_fin):
        """Lista de columnas de dias entre dos fechas (inclusive)."""
        cols = []
        actual = fecha_ini
        un_dia = dt.timedelta(days=1)
        while actual <= fecha_fin:
            c = self.fecha_a_col.get(actual)
            if c is not None:
                cols.append(c)
            actual += un_dia
        return cols

    def agregar_registro(self, datos, fecha_ini, fecha_fin, cantidad_diaria):
        """
        Escribe una fila nueva.
          datos: dict {num_columna: valor} para los metadatos.
          fecha_ini, fecha_fin: date (rango de dias a rellenar).
          cantidad_diaria: numero a poner en cada dia del rango.
        Devuelve (fila, cantidad_total, costo_total, dias_rellenados).
        """
        fila = self.ultima_fila_datos + 1

        # 1) Escribir metadatos
        for col, valor in datos.items():
            self.ws.cell(row=fila, column=col, value=valor)

        # 2) Rellenar columnas de dias
        cols_dias = self.columnas_para_rango(fecha_ini, fecha_fin)
        for c in cols_dias:
            self.ws.cell(row=fila, column=c, value=cantidad_diaria)

        # 3) Totales
        cantidad_total = round(cantidad_diaria * len(cols_dias), 6)
        valor_unit = datos.get(11) or 0
        try:
            costo_total = round(float(valor_unit) * cantidad_total, 6)
        except (TypeError, ValueError):
            costo_total = 0
        self.ws.cell(row=fila, column=COL_CANTIDAD_TOTAL, value=cantidad_total)
        self.ws.cell(row=fila, column=COL_COSTO_TOTAL, value=costo_total)

        self.ultima_fila_datos = fila
        return fila, cantidad_total, costo_total, len(cols_dias)

    def guardar(self, hacer_backup=True):
        """Guarda el libro (creando copia .bak antes)."""
        if hacer_backup and os.path.exists(self.ruta):
            base, ext = os.path.splitext(self.ruta)
            sello = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup = "%s_backup_%s%s" % (base, sello, ext)
            shutil.copy2(self.ruta, backup)
        else:
            backup = None
        self.wb.save(self.ruta)
        return backup


# ---------------------------------------------------------------------------
# Interfaz grafica
# ---------------------------------------------------------------------------
class App(_BaseTk):
    def __init__(self):
        super().__init__()
        self.title("Alimentador  -  Hoja 'Plan_Real'")
        self.geometry("760x820")
        self.libro = None
        self.entradas = {}   # num_columna -> widget
        self._construir_ui()

    # -- construccion de la interfaz ----------------------------------------
    def _construir_ui(self):
        # Barra superior: archivo
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        ttk.Button(top, text="Abrir Excel...", command=self.abrir_archivo).pack(side="left")
        self.lbl_archivo = ttk.Label(top, text="(ningun archivo abierto)", foreground="gray")
        self.lbl_archivo.pack(side="left", padx=10)

        # Zona con scroll para el formulario
        cont = ttk.Frame(self)
        cont.pack(fill="both", expand=True, padx=10)
        self.canvas = tk.Canvas(cont, highlightthickness=0)
        scroll = ttk.Scrollbar(cont, orient="vertical", command=self.canvas.yview)
        self.form = ttk.Frame(self.canvas)
        self.form.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        # scroll con la rueda del mouse
        self.canvas.bind_all("<MouseWheel>", self._rueda)
        self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))

        # Barra inferior: acciones
        bot = ttk.Frame(self, padding=10)
        bot.pack(fill="x")
        self.btn_agregar = ttk.Button(
            bot, text="Agregar registro y guardar",
            command=self.agregar, state="disabled"
        )
        self.btn_agregar.pack(side="left")
        ttk.Button(bot, text="Limpiar campos", command=self.limpiar).pack(side="left", padx=8)
        self.lbl_estado = ttk.Label(bot, text="", foreground="green")
        self.lbl_estado.pack(side="left", padx=10)

        self._mensaje_inicial()

    def _rueda(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _mensaje_inicial(self):
        for w in self.form.winfo_children():
            w.destroy()
        ttk.Label(
            self.form,
            text="\n  Abra el archivo Excel para empezar.\n\n"
                 "  Use el boton 'Abrir Excel...' arriba.\n",
            font=("Segoe UI", 11),
        ).pack(anchor="w")

    # -- abrir archivo ------------------------------------------------------
    def abrir_archivo(self):
        ruta = filedialog.askopenfilename(
            title="Seleccione el archivo Excel",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
        )
        if not ruta:
            return
        self.lbl_estado.config(text="Cargando archivo, espere...", foreground="blue")
        self.update_idletasks()
        try:
            self.libro = LibroPlanReal(ruta)
        except Exception as e:
            messagebox.showerror("Error al abrir", str(e))
            self.lbl_estado.config(text="")
            return
        self.lbl_archivo.config(
            text=os.path.basename(ruta) + "   (filas con datos: %d)" % (
                self.libro.ultima_fila_datos - FIRST_DATA_ROW + 1
            ),
            foreground="black",
        )
        self.lbl_estado.config(text="Archivo cargado.", foreground="green")
        self.btn_agregar.config(state="normal")
        self._construir_formulario()

    # -- formulario dinamico ------------------------------------------------
    def _construir_formulario(self):
        for w in self.form.winfo_children():
            w.destroy()
        self.entradas = {}

        info = (
            "Rango de fechas del plan: %s  a  %s\n"
            "Fecha CORTE global de la hoja: %s"
            % (
                fecha_a_texto(self.libro.primera_fecha),
                fecha_a_texto(self.libro.ultima_fecha),
                fecha_a_texto(self.libro.fecha_corte_global()) or "(no definida)",
            )
        )
        ttk.Label(self.form, text=info, foreground="#555").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(4, 10)
        )

        fila = 1
        # Campos de metadatos
        for col, nombre in META_COLUMNS.items():
            etiqueta = "%s" % nombre
            ttk.Label(self.form, text=etiqueta).grid(
                row=fila, column=0, sticky="w", pady=3, padx=(0, 8)
            )
            if col in COMBO_FIELDS:
                valores = self.libro.valores_unicos(col)
                w = ttk.Combobox(self.form, values=valores, width=52)
            else:
                w = ttk.Entry(self.form, width=55)
            w.grid(row=fila, column=1, sticky="w", pady=3)
            self.entradas[col] = w
            fila += 1

        # Separador
        ttk.Separator(self.form, orient="horizontal").grid(
            row=fila, column=0, columnspan=2, sticky="ew", pady=10
        )
        fila += 1

        ttk.Label(
            self.form,
            text="RELLENO DE DIAS  (el programa llena las columnas diarias)",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=fila, column=0, columnspan=2, sticky="w", pady=(0, 6))
        fila += 1

        # Fecha inicio del relleno (por defecto = Fecha Inicio col 18)
        ttk.Label(self.form, text="Fecha INICIO relleno (dd/mm/aaaa)").grid(
            row=fila, column=0, sticky="w", pady=3, padx=(0, 8)
        )
        self.e_relleno_ini = ttk.Entry(self.form, width=55)
        self.e_relleno_ini.grid(row=fila, column=1, sticky="w", pady=3)
        fila += 1

        # Fecha fin del relleno (por defecto = Fecha Corte col 19 o corte global)
        ttk.Label(self.form, text="Fecha FIN relleno (dd/mm/aaaa)").grid(
            row=fila, column=0, sticky="w", pady=3, padx=(0, 8)
        )
        self.e_relleno_fin = ttk.Entry(self.form, width=55)
        self.e_relleno_fin.grid(row=fila, column=1, sticky="w", pady=3)
        fila += 1

        # Cantidad diaria
        ttk.Label(self.form, text="Cantidad por dia").grid(
            row=fila, column=0, sticky="w", pady=3, padx=(0, 8)
        )
        self.e_cant_diaria = ttk.Entry(self.form, width=55)
        self.e_cant_diaria.insert(0, "1")
        self.e_cant_diaria.grid(row=fila, column=1, sticky="w", pady=3)
        fila += 1

        # Ayudas: copiar fechas a los campos de relleno
        ayuda = ttk.Frame(self.form)
        ayuda.grid(row=fila, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Button(
            ayuda, text="Usar 'Fecha Inicio' y 'Fecha Corte' para el relleno",
            command=self._autocompletar_relleno,
        ).pack(side="left")
        fila += 1

        ttk.Label(
            self.form,
            text="Sugerencia: complete 'Fecha Inicio' y 'Fecha Corte' arriba y pulse\n"
                 "el boton para copiarlas al rango de relleno automaticamente.",
            foreground="#777",
        ).grid(row=fila, column=0, columnspan=2, sticky="w", pady=(4, 12))

    def _autocompletar_relleno(self):
        """Copia Fecha Inicio (col18) y Fecha Corte (col19) al rango de relleno."""
        ini = self.entradas[18].get().strip()
        fin = self.entradas[19].get().strip()
        if not fin:
            fc = self.libro.fecha_corte_global()
            if fc:
                fin = fecha_a_texto(fc)
        self.e_relleno_ini.delete(0, "end")
        self.e_relleno_ini.insert(0, ini)
        self.e_relleno_fin.delete(0, "end")
        self.e_relleno_fin.insert(0, fin)

    # -- limpiar ------------------------------------------------------------
    def limpiar(self):
        if not self.libro:
            return
        for col, w in self.entradas.items():
            if isinstance(w, ttk.Combobox):
                w.set("")
            else:
                w.delete(0, "end")
        self.e_relleno_ini.delete(0, "end")
        self.e_relleno_fin.delete(0, "end")
        self.e_cant_diaria.delete(0, "end")
        self.e_cant_diaria.insert(0, "1")
        self.lbl_estado.config(text="Campos limpiados.", foreground="green")

    # -- agregar registro ---------------------------------------------------
    def agregar(self):
        if not self.libro:
            return
        try:
            datos = self._recolectar_datos()
            fini = parse_fecha(self.e_relleno_ini.get())
            ffin = parse_fecha(self.e_relleno_fin.get())
            if fini is None or ffin is None:
                raise ValueError(
                    "Debe indicar la Fecha INICIO y la Fecha FIN del relleno."
                )
            fini = fini.date()
            ffin = ffin.date()
            if ffin < fini:
                raise ValueError("La Fecha FIN no puede ser anterior a la Fecha INICIO.")

            cant_txt = self.e_cant_diaria.get().strip().replace(",", ".")
            try:
                cant_diaria = float(cant_txt) if cant_txt else 1.0
            except ValueError:
                raise ValueError("La 'Cantidad por dia' debe ser un numero.")

            # Verificar que el rango cae dentro del calendario de la hoja
            cols = self.libro.columnas_para_rango(fini, ffin)
            if not cols:
                raise ValueError(
                    "El rango %s a %s no coincide con ninguna columna de dias.\n"
                    "El plan va de %s a %s."
                    % (
                        fecha_a_texto(fini), fecha_a_texto(ffin),
                        fecha_a_texto(self.libro.primera_fecha),
                        fecha_a_texto(self.libro.ultima_fecha),
                    )
                )
        except ValueError as e:
            messagebox.showerror("Datos incompletos", str(e))
            return

        # Confirmacion
        resumen = (
            "Se agregara una fila nueva con:\n\n"
            "  FRENTE: %s\n  Actividad: %s\n  Descripcion: %s\n"
            "  Valor unit: %s\n\n"
            "  Relleno: %s a %s  (%d dias)\n"
            "  Cantidad por dia: %s\n"
            "  Cantidad Total: %s\n\n"
            "Se creara una copia de seguridad antes de guardar.\n¿Continuar?"
            % (
                datos.get(1, ""), datos.get(4, ""), datos.get(8, ""),
                datos.get(11, ""),
                fecha_a_texto(fini), fecha_a_texto(ffin), len(cols),
                cant_diaria, round(cant_diaria * len(cols), 4),
            )
        )
        if not messagebox.askyesno("Confirmar", resumen):
            return

        try:
            fila, ctotal, costo, ndias = self.libro.agregar_registro(
                datos, fini, ffin, cant_diaria
            )
            backup = self.libro.guardar(hacer_backup=True)
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))
            return

        msg = (
            "Registro agregado en la fila %d.\n"
            "Dias rellenados: %d\n"
            "Cantidad Total: %s\n"
            "Costo Total: %s\n"
            % (fila, ndias, ctotal, costo)
        )
        if backup:
            msg += "\nCopia de seguridad:\n%s" % os.path.basename(backup)
        messagebox.showinfo("Listo", msg)
        self.lbl_estado.config(
            text="Guardado. Fila %d agregada." % fila, foreground="green"
        )
        self.lbl_archivo.config(
            text=os.path.basename(self.libro.ruta)
            + "   (filas con datos: %d)"
            % (self.libro.ultima_fila_datos - FIRST_DATA_ROW + 1)
        )

    def _recolectar_datos(self):
        """Lee los widgets y devuelve {num_columna: valor} listo para escribir."""
        datos = {}
        for col, w in self.entradas.items():
            valor = w.get().strip()
            if valor == "":
                continue
            if col in DATE_FIELDS:
                f = parse_fecha(valor)
                datos[col] = f  # datetime; Excel lo formatea como fecha
            elif col in NUMERIC_FIELDS:
                v = valor.replace(",", ".")
                try:
                    num = float(v)
                    datos[col] = int(num) if num.is_integer() else num
                except ValueError:
                    raise ValueError(
                        "El campo '%s' debe ser numerico (valor dado: %s)."
                        % (META_COLUMNS[col], valor)
                    )
            else:
                datos[col] = valor
        if 1 not in datos:
            raise ValueError("El campo 'FRENTE' es obligatorio.")
        return datos


def main():
    if tk is None:
        print("ERROR: Tkinter no esta disponible en este Python.")
        print("Instale el soporte de Tkinter o use un Python que lo incluya.")
        sys.exit(1)
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
