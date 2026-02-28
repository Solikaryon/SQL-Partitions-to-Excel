import threading
import queue
from typing import Iterable, List, Tuple, Callable, Optional
import re
from datetime import date, datetime, time
import os
import shutil

import pyodbc
import xlsxwriter

import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText

# Code created by/ Código creado por: Luis Fernando Monjaraz Briseño

# ==============================
# General Configuration/Configuración general
# ==============================

MAX_ROWS = 1_000_000      # Maximum data rows per block/Máximo de filas de datos por bloque
MAX_COLS = 16_000         # Maximum columns per sheet/Máximo de columnas por hoja
COL_SEPARATOR = 1         # Empty columns between blocks/Columnas vacías entre bloques
FETCH_SIZE = 10_000       # Rows fetched per chunk/Número de filas leídas por chunk


# Adjust according to environment (installed driver name)/Ajustar según el entorno (nombre del driver instalado)
DEFAULT_ODBC_DRIVER = "ODBC Driver 17 for SQL Server"


# Server and credentials configuration/Configuración de servidores y credenciales
BASES = [
	{"SERVER": "...", "DATABASE": "...", "UID": "...", "PWD": "..."},
	{"SERVER": "...", "DATABASE": "...", "UID": "...", "PWD": "..."},
	{"SERVER": "...", "DATABASE": "...", "UID": "...", "PWD": "..."},
]

CREDENTIALS_SETUP_MESSAGE = (
	"Reminder: Replace the placeholder values ('...') with your own "
	"SERVER, DATABASE, UID, and PWD before using this app."
)


def get_config_for_server(server: str) -> Optional[dict]:
	"""Returns config (SERVER, DATABASE, UID, PWD) for a server/Devuelve la configuración (SERVER, DATABASE, UID, PWD) para un servidor dado."""

	for cfg in BASES:
		if cfg["SERVER"].lower() == server.lower():
			return cfg
	return None


# ==============================
# UI logging utilities/Funciones de utilidad para logging en la UI
# ==============================

def make_logger(log_queue: "queue.Queue[str]") -> Callable[[str], None]:
	"""Returns a logger function that sends messages to the debug queue/Devuelve una función logger que envía mensajes a la cola de debug."""

	def _log(message: str) -> None:
		log_queue.put(message)

	return _log


def set_status_async(root: tk.Tk, status_var: tk.StringVar, text: str) -> None:
	"""Safely updates status text from any thread/Actualiza el texto de estado desde cualquier hilo de forma segura."""

	def _update() -> None:
		status_var.set(text)

	root.after(0, _update)


# ==============================
# Database connection/Conexión a base de datos
# ==============================

def _build_connection_string(
    server: str,
    database: str,
    driver: str = DEFAULT_ODBC_DRIVER,
    uid: Optional[str] = None,
    pwd: Optional[str] = None,
) -> str:
	parts = [
		f"DRIVER={{{driver}}};",
		f"SERVER={server};",
		f"DATABASE={database};",
	]

	if uid and pwd:
		parts.append(f"UID={uid};PWD={pwd};")
	else:
		parts.append("Trusted_Connection=yes;")

	return "".join(parts)



def connect_to_server(
	server: str,
	driver: str = DEFAULT_ODBC_DRIVER,
	uid: Optional[str] = None,
	pwd: Optional[str] = None,
) -> pyodbc.Connection:
	"""Connects to server (master database)/Conecta al servidor (base de datos master).

	Uses UID/PWD if provided, otherwise Trusted_Connection/Usa UID/PWD si se proporcionan, de lo contrario Trusted_Connection.
	"""

	conn_str = _build_connection_string(server=server, database="master", driver=driver, uid=uid, pwd=pwd)
	return pyodbc.connect(conn_str)


def database_exists(server: str, database: str, uid: Optional[str] = None, pwd: Optional[str] = None) -> bool:
	"""Checks if the database exists on the specified server/Verifica si la base de datos existe en el servidor especificado."""

	with connect_to_server(server, uid=uid, pwd=pwd) as conn:
		with conn.cursor() as cursor:
			cursor.execute("SELECT database_id FROM sys.databases WHERE name = ?", database)
			row = cursor.fetchone()
			return row is not None


def connect_to_database(
	server: str,
	database: str,
	driver: str = DEFAULT_ODBC_DRIVER,
	uid: Optional[str] = None,
	pwd: Optional[str] = None,
) -> pyodbc.Connection:
	"""Connects directly to the given database/Conecta directamente a la base de datos indicada.

	Raises pyodbc.Error if the connection fails/Lanza pyodbc.Error si la conexión falla.
	"""

	conn_str = _build_connection_string(server=server, database=database, driver=driver, uid=uid, pwd=pwd)
	return pyodbc.connect(conn_str)


def split_sql_batches(sql: str) -> List[str]:
	"""Split a SQL script into batches separated by GO/Divide un script SQL en batches separados por la palabra GO en una línea.

	This mimics basic SSMS/SQLCMD behavior, ignoring case and spaces/Esto emula el comportamiento básico de SSMS/SQLCMD, ignorando mayúsculas/minúsculas y espacios.
	Does not handle GO inside strings but is sufficient for admin scripts/No tiene en cuenta GO dentro de cadenas, pero es suficiente para la mayoría de scripts administrativos.
	"""

	lines = sql.splitlines()
	batches: List[str] = []
	current: List[str] = []

	for line in lines:
		if line.strip().upper() == "GO":
			if current:
				batches.append("\n".join(current))
				current = []
		else:
			current.append(line)

	if current:
		batches.append("\n".join(current))

	# Filtrar batches vacíos
	return [b for b in batches if b.strip()]


# ==============================
# Chunked reading from database/Lectura por chunks desde la base de datos
# ==============================

def stream_table_rows(cursor: pyodbc.Cursor, fetch_size: int = FETCH_SIZE) -> Iterable[List[Tuple]]:
	"""Generator yielding row lists via fetchmany/Generador que devuelve listas de filas usando fetchmany.

	Avoids loading entire table; delivers blocks of fetch_size/No carga toda la tabla en memoria; entrega bloques de tamaño fetch_size.
	"""

	while True:
		rows = cursor.fetchmany(fetch_size)
		if not rows:
			break
		yield rows


# ==============================
# Write to Excel with table partitioning/Escritura a Excel con particionado de tabla
# ==============================

def write_table_to_excel(
    rows_iter: Iterable[List[Tuple]],
    column_count: int,
    output_path: str,
    sheet_base_name: str,
    logger: Callable[[str], None] | None = None,
    headers: Optional[List[str]] | None = None,
) -> None:
	"""Write rows to an Excel file applying partition logic/Escribe filas en un archivo Excel aplicando la lógica de partición.

	Rules/Reglas:
	- Max MAX_ROWS rows per data block/Máx. MAX_ROWS filas por bloque de datos.
	- Max MAX_COLS columns per sheet/Máx. MAX_COLS columnas por hoja.
	- Leave COL_SEPARATOR empty columns between blocks/Deja COL_SEPARATOR columnas vacías entre bloques.
	- Create new sheets dynamically (Sheet_1, Sheet_2, ...)/Crea nuevas hojas dinámicamente (Sheet_1, Sheet_2, ...).
	"""

	if logger is None:
		logger = lambda msg: None  # type: ignore[assignment]

	# Enable ZIP64 to allow very large .xlsx files/Activar ZIP64 para permitir archivos .xlsx muy grandes
	workbook = xlsxwriter.Workbook(output_path, {"use_zip64": True})

	try:
		if column_count > MAX_COLS:
			raise ValueError(
				f"The number of columns ({column_count}) exceeds the maximum allowed ({MAX_COLS}).",
			)

		sheet_index = 1
		worksheet = workbook.add_worksheet(f"{sheet_base_name}_{sheet_index}")

		row = 0
		total_rows = 0

		def start_block() -> None:
			"""Initialize a new sheet and write headers if applicable/Inicializa una nueva hoja y escribe encabezados si aplica."""

			nonlocal row
			row = 0
			if headers:
				for col_idx, header in enumerate(headers):
					worksheet.write(row, col_idx, header)
				row = 1

		logger(f"Starting Excel write: {output_path}")
		logger(f"Table column count: {column_count}")

		# Iniciar primer bloque (hoja/segmento)
		start_block()

		for chunk in rows_iter:
			for record in chunk:
				# Si se alcanzó el máximo de filas en la hoja, se crea una nueva hoja
				if row >= MAX_ROWS:
					sheet_index += 1
					worksheet = workbook.add_worksheet(f"{sheet_base_name}_{sheet_index}")
					logger(f"Creating new sheet: {sheet_base_name}_{sheet_index}")

					# Iniciar nueva hoja (incluye encabezados)
					start_block()

				# Escribir la fila en la posición actual
				for col_idx, value in enumerate(record):
					# Respect original format for dates and datetimes writing as readable text/Respetar formato original para fechas y fechas-hora escribiéndolas como texto legible
					if isinstance(value, datetime):
						display_value = value.strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
					elif isinstance(value, date):
						display_value = value.isoformat()
					elif isinstance(value, time):
						# Incluir milisegundos solo si existen
						if value.microsecond:
							display_value = value.strftime("%H:%M:%S.%f")[:-3]
						else:
							display_value = value.strftime("%H:%M:%S")
					else:
						display_value = value

					worksheet.write(row, col_idx, display_value)

				row += 1
				total_rows += 1

				# Progress messages every certain number of rows/Mensajes de progreso cada cierto número de filas
				if total_rows % 100_000 == 0:
					logger(f"Rows processed: {total_rows}")

		logger(f"Write completed. Total rows: {total_rows}")

	finally:
		workbook.close()


# ==============================
# Export logic (worker thread)/Lógica de exportación (hilo de trabajo)
# ==============================

def export_table_to_excel(
	root: tk.Tk,
	status_var: tk.StringVar,
	log_queue: "queue.Queue[str]",
	server: str,
	database: str,
	table: str,
	output_path: str,
	progress_bar: Optional[ttk.Progressbar] = None,
	uid: Optional[str] = None,
	pwd: Optional[str] = None,
) -> None:
	"""Runs on a separate thread to export the table to Excel/Función que corre en un hilo separado para exportar la tabla a Excel."""

	logger = make_logger(log_queue)

	try:
		# Start progress bar (indeterminate mode)/Iniciar barra de progreso (modo indeterminado)
		if progress_bar is not None:
			def _start_progress() -> None:
				progress_bar.configure(mode="indeterminate")
				progress_bar.start(50)

			root.after(0, _start_progress)
		set_status_async(root, status_var, "Connecting to server...")
		logger("Connecting to SQL Server...")

		# Verify database exists/Verificar que la base de datos exista
		if not database_exists(server, database, uid=uid, pwd=pwd):
			raise RuntimeError(f"The database '{database}' does not exist on server '{server}'.")

		logger("Database found. Connecting to selected database...")
		set_status_async(root, status_var, "Connecting to database...")

		with connect_to_database(server, database, uid=uid, pwd=pwd) as conn:
			cursor = conn.cursor()

			# Validate simple table name (schema optional: schema.table)/Validar nombre de tabla simple (permitimos esquema opcional: schema.tabla)
			table_name = table.strip()
			if not table_name:
				raise ValueError("The table name cannot be empty.")

			# NOTE: assumes table_name comes from a trusted user/NOTA: este ejemplo asume que table_name viene de un usuario confiable.
			# For more security, validate allowed characters/Si necesitas más seguridad, valida los caracteres permitidos.
			query = f"SELECT * FROM {table_name}"

			logger(f"Executing query: {query}")
			set_status_async(root, status_var, "Executing query...")

			cursor.execute(query)

			# Number of table columns/Número de columnas de la tabla
			if not cursor.description:
				raise RuntimeError("The table has no columns or the query returned no metadata.")

			column_count = len(cursor.description)
			headers = [col[0] for col in cursor.description]
			logger(f"Detected column count: {column_count}")

			set_status_async(root, status_var, "Generating Excel file...")

			# Escribir datos en Excel por streaming
			rows_iter = stream_table_rows(cursor, FETCH_SIZE)
			write_table_to_excel(
				rows_iter,
				column_count,
				output_path,
				sheet_base_name=table_name.replace(" ", "_").replace(".", "_") or "Hoja",
				logger=logger,
				headers=headers,
			)

		set_status_async(root, status_var, "Completed")
		logger("Process finished successfully.")
		logger(f"File generated: {output_path}")

	except Exception as exc:  # noqa: BLE001
		err_msg = f"ERROR: {exc}"
		logger(err_msg)
		set_status_async(root, status_var, "Error")

		def _show_error() -> None:
			messagebox.showerror("Export Error", err_msg)

		root.after(0, _show_error)

	finally:
		# Stop progress bar/Detener la barra de progreso
		if progress_bar is not None:
			def _stop_progress() -> None:
				progress_bar.stop()

			root.after(0, _stop_progress)


def export_query_to_excel(
	root: tk.Tk,
	status_var: tk.StringVar,
	log_queue: "queue.Queue[str]",
	server: str,
	database: str,
	sql: str,
	output_path: str,
	progress_bar: Optional[ttk.Progressbar] = None,
	uid: Optional[str] = None,
	pwd: Optional[str] = None,
) -> None:
	"""Export result of an arbitrary SQL query to Excel/Exporta el resultado de una consulta SQL arbitraria a Excel.

	Streaming read (fetchmany) applying same partition logic as write_table_to_excel/La lectura se hace en streaming (fetchmany) y se aplica la misma lógica de particionado de write_table_to_excel.
	"""

	logger = make_logger(log_queue)

	try:
		# Start progress bar (indeterminate mode)/Iniciar barra de progreso (modo indeterminado)
		if progress_bar is not None:
			def _start_progress() -> None:
				progress_bar.configure(mode="indeterminate")
				progress_bar.start(50)

			root.after(0, _start_progress)
		set_status_async(root, status_var, "Connecting to server...")
		logger("Connecting to SQL Server (advanced query)...")

		# Verify database exists/Verificar que la base de datos exista
		if not database_exists(server, database, uid=uid, pwd=pwd):
			raise RuntimeError(f"The database '{database}' does not exist on server '{server}'.")

		logger("Database found. Connecting to selected database...")
		set_status_async(root, status_var, "Connecting to database...")

		with connect_to_database(server, database, uid=uid, pwd=pwd) as conn:
			cursor = conn.cursor()

			query = sql.strip()
			if not query:
				raise ValueError("SQL query cannot be empty.")

			logger("Splitting script into batches by 'GO'...")
			batches = split_sql_batches(query)
			if not batches:
				raise ValueError("The SQL script contains no executable statements.")

			logger(f"Total batches detected: {len(batches)}")
			set_status_async(root, status_var, "Executing advanced query...")

			found_result_set = False
			column_count = 0

			for idx, batch in enumerate(batches, start=1):
				logger(f"Executing batch {idx}/{len(batches)}...")
				cursor.execute(batch)

				# Para cada batch, buscar el primer result set con columnas
				while True:
					if cursor.description is not None:
						column_count = len(cursor.description)
						logger(
							f"Result set with columns found in batch {idx}. "
							f"Columns: {column_count}",
						)
						found_result_set = True
						break

					# Si no hay más result sets en este batch, salir del while
					if not cursor.nextset():
						break

				if found_result_set:
					break

			if not found_result_set:
				# Try to detect target table of a SELECT ... INTO and do SELECT */Intentar detectar la tabla destino de un SELECT ... INTO y hacer SELECT * de ella
				matches = re.findall(r"INTO\s+([a-zA-Z0-9_\.\[\]]+)", query, flags=re.IGNORECASE)
				if matches:
					target_table = matches[-1]
					logger(
						"No direct SELECT result set found. "
						f"Trying 'SELECT * FROM {target_table}' to export the resulting table...",
					)
					cursor.execute(f"SELECT * FROM {target_table}")
					if cursor.description is not None:
						column_count = len(cursor.description)
						headers = [col[0] for col in cursor.description]
						logger(
							f"SELECT * FROM {target_table} returned columns. "
							f"Columns: {column_count}",
						)
						found_result_set = True
					else:
						logger(
							f"SELECT * FROM {target_table} returned no columns; "
							"no data to export.",
						)

			if not found_result_set:
				raise RuntimeError(
					"The advanced query returned no SELECT result set to export, "
					"nor could a target table be determined for SELECT *.",
				)

			logger(f"Detected column count in advanced query result: {column_count}")

			set_status_async(root, status_var, "Generating Excel file...")

			rows_iter = stream_table_rows(cursor, FETCH_SIZE)
			# Encabezados a partir de la descripción actual del cursor
			headers = [col[0] for col in cursor.description]
			write_table_to_excel(
				rows_iter,
				column_count,
				output_path,
				sheet_base_name="BusquedaAvanzada",
				logger=logger,
				headers=headers,
			)

		set_status_async(root, status_var, "Completed")
		logger("Advanced query process finished successfully.")
		logger(f"File generated: {output_path}")

	except Exception as exc:  # noqa: BLE001
		err_msg = f"ERROR in advanced query: {exc}"
		logger(err_msg)
		set_status_async(root, status_var, "Error")

		def _show_error() -> None:
			messagebox.showerror("Advanced Query Error", err_msg)

		root.after(0, _show_error)

	finally:
		# Detener la barra de progreso
		if progress_bar is not None:
			def _stop_progress() -> None:
				progress_bar.stop()

			root.after(0, _stop_progress)


# ==============================
# Graphical Interface (Tkinter)/Interfaz gráfica (Tkinter)
# ==============================

def create_app() -> None:
	root = tk.Tk()
	root.title("Excel Table Exporter (Partitioned)")

	# Debug message queue/Cola para mensajes de debug
	log_queue: "queue.Queue[str]" = queue.Queue()
	ui_logger = make_logger(log_queue)
	ui_logger(CREDENTIALS_SETUP_MESSAGE)

	# UI variables/Variables de la UI
	server_var = tk.StringVar()
	database_var = tk.StringVar()
	table_var = tk.StringVar()
	status_var = tk.StringVar(value="Ready")

	# Selected server config (for credential reuse)/Configuración de servidor seleccionado (para reutilizar credenciales)
	current_server_cfg: Optional[dict] = None

	# Full lists for combobox autocomplete/Listas completas para autocompletado en combobox
	server_all_values = [cfg["SERVER"] for cfg in BASES]
	db_all_values: List[str] = []
	table_all_values: List[str] = []

	def setup_autocomplete(combo: ttk.Combobox, all_values_ref: List[str]) -> None:
		"""Setup startswith filter autocomplete on a Combobox/Configura autocompletado tipo filtro (startswith) en un Combobox.

		While typing, filter options that start with current text/Al escribir, se filtran las opciones que comienzan con el texto actual.
		"""

		def on_key_release(event: tk.Event) -> None:  # type: ignore[type-arg]
			# Ignore navigation keys/Ignorar teclas de navegación
			if event.keysym in {"Up", "Down", "Left", "Right", "Return", "Escape", "Tab"}:
				return

			value = combo.get().strip().lower()
			if not value:
				combo["values"] = all_values_ref[:]
				return

			filtered = [item for item in all_values_ref if item.lower().startswith(value)]
			combo["values"] = filtered

		combo.bind("<KeyRelease>", on_key_release, add="+")

	# ----- Layout -----
	frame = tk.Frame(root, padx=10, pady=10)
	frame.pack(fill=tk.BOTH, expand=True)

	# Server (combobox)/Servidor (combobox)
	tk.Label(frame, text="Server:").grid(row=0, column=0, sticky="w")
	server_combo = ttk.Combobox(
		frame,
		textvariable=server_var,
		values=server_all_values,
		state="normal",
		width=38,
	)
	server_combo.grid(row=0, column=1, sticky="we", pady=2)
	setup_autocomplete(server_combo, server_all_values)

	# Database (combobox, enabled only after successful connection)/Base de datos (combobox)
	tk.Label(frame, text="Database:").grid(row=1, column=0, sticky="w")
	db_combo = ttk.Combobox(frame, textvariable=database_var, width=38, state="disabled")
	db_combo.grid(row=1, column=1, sticky="we", pady=2)
	setup_autocomplete(db_combo, db_all_values)

	# Table (combobox, populated from selected database)/Tabla (combobox)
	tk.Label(frame, text="Table (schema.table or table):").grid(row=2, column=0, sticky="w")
	table_combo = ttk.Combobox(frame, textvariable=table_var, width=38, state="disabled")
	table_combo.grid(row=2, column=1, sticky="we", pady=2)
	setup_autocomplete(table_combo, table_all_values)

	def on_server_selected(event: object | None = None) -> None:  # noqa: ARG001
		"""Callback when a server is selected/Callback cuando se selecciona un servidor."""

		selected_server = server_var.get().strip()
		cfg = get_config_for_server(selected_server)
		nonlocal current_server_cfg
		current_server_cfg = cfg

		# On server select, clear DB and table, disable DB combobox/Al seleccionar servidor, limpiar base de datos y tabla, y deshabilitar combobox de BD
		database_var.set("")
		db_combo.configure(state="disabled")
		db_combo["values"] = []

		# On server change, clear tables and disable table combobox/Al cambiar de servidor, limpiar tablas y deshabilitar combobox de tablas.
		table_var.set("")
		table_combo.configure(state="disabled")
		table_combo["values"] = []

		# On server change, disable advanced query button/Al cambiar de servidor, deshabilitar el botón de consulta avanzada
		advanced_btn.configure(state="disabled")

		# Test connection to selected server on a separate thread/Probar conexión al servidor seleccionado en un hilo aparte
		if cfg is not None:
			def test_connection() -> None:
				try:
					set_status_async(root, status_var, "Testing server connection...")
					ui_logger(f"Testing connection to server {selected_server}...")
					with connect_to_server(
						selected_server,
						uid=cfg.get("UID"),
						pwd=cfg.get("PWD"),
					) as conn:
						cur = conn.cursor()
						cur.execute("SELECT name FROM sys.databases ORDER BY name;")
						db_names = [row[0] for row in cur.fetchall()]
				except Exception as exc:  # noqa: BLE001
					ui_logger(f"Server connection ERROR {selected_server}: {exc}")
					def _show_error() -> None:
						set_status_async(root, status_var, "Server connection error")
						db_combo.configure(state="disabled")
						db_combo["values"] = []
						database_var.set("")
						table_combo.configure(state="disabled")
						table_combo["values"] = []
						table_var.set("")
						messagebox.showerror(
							"Connection Error",
							f"Could not connect to server '{selected_server}'.\n{exc}",
						)
					root.after(0, _show_error)
				else:
					ui_logger(f"Successful connection to server {selected_server}.")
					def _show_ok() -> None:
						set_status_async(root, status_var, "Server connected")
						db_all_values.clear()
						db_all_values.extend(db_names)
						db_combo["values"] = db_all_values[:]
						# Seleccionar base de datos por defecto (la configurada si existe, si no la primera)
						default_db = cfg.get("DATABASE")
						if default_db in db_names:
							database_var.set(default_db)
						elif db_names:
							database_var.set(db_names[0])
						db_combo.configure(state="normal")
						# Habilitar botón de consulta avanzada al tener servidor funcional
						advanced_btn.configure(state="normal")
						messagebox.showinfo(
							"Connection Successful",
							f"Successfully connected to server '{selected_server}'.",
						)
					root.after(0, _show_ok)

			threading.Thread(target=test_connection, daemon=True).start()

	server_combo.bind("<<ComboboxSelected>>", on_server_selected)

	def on_database_selected(event: object | None = None) -> None:  # noqa: ARG001
		"""Load tables only when a database is selected/Carga tablas sólo cuando se selecciona una base en el combobox."""

		db_name = database_var.get().strip()
		server = server_var.get().strip()
		cfg = current_server_cfg

		# If no database, clear and disable tables/Si no hay base de datos, limpiar y deshabilitar tablas
		if not db_name or not server or cfg is None:
			table_var.set("")
			table_combo.configure(state="disabled")
			table_combo["values"] = []
			return

		def load_tables() -> None:
			try:
				set_status_async(root, status_var, "Loading tables...")
				ui_logger(f"Loading tables from database '{db_name}' on server {server}...")
				with connect_to_database(
					server,
					db_name,
					uid=cfg.get("UID"),
					pwd=cfg.get("PWD"),
				) as conn:
					cur = conn.cursor()
					cur.execute(
						"SELECT TABLE_SCHEMA + '.' + TABLE_NAME "
						"FROM INFORMATION_SCHEMA.TABLES "
						"WHERE TABLE_TYPE = 'BASE TABLE' "
						"ORDER BY TABLE_SCHEMA, TABLE_NAME;",
					)
					table_names = [row[0] for row in cur.fetchall()]
			except Exception as exc:  # noqa: BLE001
				ui_logger(f"ERROR loading tables from '{db_name}' on {server}: {exc}")
				def _show_error() -> None:
					set_status_async(root, status_var, "Error loading tables")
					table_var.set("")
					table_combo.configure(state="disabled")
					table_combo["values"] = []
					messagebox.showerror(
						"Error loading tables",
						f"Could not retrieve tables from '{db_name}'.\n{exc}",
					)
				root.after(0, _show_error)
			else:
				ui_logger(f"Tables loaded successfully. Total: {len(table_names)}")
				def _apply_tables() -> None:
					set_status_async(root, status_var, "Tables loaded")
					table_all_values.clear()
					table_all_values.extend(table_names)
					table_combo["values"] = table_all_values[:]
					if table_names:
						table_var.set(table_names[0])
						table_combo.configure(state="normal")
					else:
						table_var.set("")
						table_combo.configure(state="disabled")
				root.after(0, _apply_tables)

		threading.Thread(target=load_tables, daemon=True).start()

	db_combo.bind("<<ComboboxSelected>>", on_database_selected)

	# Export button/Botón de exportación
	def on_export() -> None:
		server = server_var.get().strip()
		database = database_var.get().strip()
		table = table_var.get().strip()

		if not server or not database or not table:
			messagebox.showwarning("Incomplete Data", "You must specify server, database, and table.")
			return

		cfg = get_config_for_server(server)
		if cfg is None:
			messagebox.showerror("Servidor no válido", "El servidor seleccionado no tiene configuración definida.")
			return

		# Ask user where to save the file before starting export/Preguntar al usuario dónde guardar el archivo antes de iniciar la exportación
		safe_db = database.replace(" ", "_")
		safe_table = table.replace(" ", "_").replace(".", "_") or "Hoja"
		default_name = f"{safe_db}_{safe_table}_export.xlsx"
		output_path = filedialog.asksaveasfilename(
			title="Save Excel file",
			defaultextension=".xlsx",
			filetypes=[("Archivos Excel", "*.xlsx")],
			initialfile=default_name,
		)
		if not output_path:
			return

		# Clear debug area/Limpiar el área de debug
		debug_text.configure(state="normal")
		debug_text.delete("1.0", tk.END)
		debug_text.configure(state="disabled")

		status_var.set("Starting...")

		# Lanzar hilo de trabajo
		worker = threading.Thread(
			target=export_table_to_excel,
			args=(
				root,
				status_var,
				log_queue,
				server,
				database,
				table,
				output_path,
				progress_bar,
				cfg.get("UID"),
				cfg.get("PWD"),
			),
			daemon=True,
		)
		worker.start()

	tk.Button(frame, text="Export to Excel", command=on_export).grid(row=3, column=0, pady=5, sticky="we")

	def open_advanced_query() -> None:
		"""Open a window to paste an advanced SQL query and export it/Abre una ventana para pegar una consulta SQL avanzada y exportarla."""

		server = server_var.get().strip()
		database = database_var.get().strip()
		cfg = current_server_cfg

		if not server or cfg is None:
			messagebox.showwarning("Server not selected", "You must select a valid server.")
			return

		if not database:
			messagebox.showwarning("Database not selected", "You must select a database for the advanced query.")
			return

		win = tk.Toplevel(root)
		win.title("Advanced SQL Query")
		win.geometry("700x400")

		info_frame = tk.Frame(win, padx=10, pady=5)
		info_frame.pack(fill=tk.X)
		tk.Label(info_frame, text=f"Server: {server}").pack(anchor="w")
		tk.Label(info_frame, text=f"Database: {database}").pack(anchor="w")
		tk.Label(info_frame, text="Paste a SELECT query here (read-only):").pack(anchor="w", pady=(5, 0))

		text = ScrolledText(win, height=15, width=80)
		text.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

		btn_frame = tk.Frame(win, padx=10, pady=5)
		btn_frame.pack(fill=tk.X)

		def run_query_and_export() -> None:
			sql = text.get("1.0", tk.END).strip()
			if not sql:
					messagebox.showwarning("Empty Query", "You must write or paste a SQL query.")
					return

			cfg_inner = get_config_for_server(server)
			if cfg_inner is None:
				messagebox.showerror("Servidor no válido", "El servidor actual ya no tiene configuración definida.")
				return

			# Ask user where to save the file before starting export/Preguntar al usuario dónde guardar el archivo antes de iniciar la exportación
			safe_db = database.replace(" ", "_")
			default_name = f"{safe_db}_advanced_query_export.xlsx"
			output_path = filedialog.asksaveasfilename(
				title="Save Excel file",
				defaultextension=".xlsx",
				filetypes=[("Archivos Excel", "*.xlsx")],
				initialfile=default_name,
			)
			if not output_path:
				return

			# Clear general debug/Limpiar debug general
			debug_text.configure(state="normal")
			debug_text.delete("1.0", tk.END)
			debug_text.configure(state="disabled")

			status_var.set("Starting advanced query...")

			worker = threading.Thread(
				target=export_query_to_excel,
				args=(
					root,
					status_var,
					log_queue,
					server,
					database,
					sql,
					output_path,
					progress_bar,
					cfg_inner.get("UID"),
					cfg_inner.get("PWD"),
				),
				daemon=True,
			)
			worker.start()
			win.destroy()

		tk.Button(btn_frame, text="Export query", command=run_query_and_export).pack(side=tk.LEFT)
		tk.Button(btn_frame, text="Cancel", command=win.destroy).pack(side=tk.RIGHT)

	# Advanced query button, initially disabled (enabled after server connects)/Botón de consulta avanzada
	advanced_btn = ttk.Button(frame, text="Advanced query", command=open_advanced_query, state="disabled")
	advanced_btn.grid(row=3, column=1, pady=5, sticky="we")

	# Status label ("Generating", etc.)/Etiqueta de estado
	status_frame = tk.Frame(frame)
	status_frame.grid(row=4, column=0, columnspan=2, sticky="we", pady=(5, 2))
	tk.Label(status_frame, text="Status:").pack(side=tk.LEFT)
	tk.Label(status_frame, textvariable=status_var, fg="blue").pack(side=tk.LEFT, padx=(5, 0))

	# Visual progress bar/Barra de progreso visual
	progress_bar = ttk.Progressbar(frame, mode="indeterminate")
	progress_bar.grid(row=5, column=0, columnspan=2, sticky="we", pady=(0, 5))

	# Debug area/Área de debug
	tk.Label(frame, text="Debug / Progress:").grid(row=6, column=0, columnspan=2, sticky="w", pady=(5, 0))
	debug_text = ScrolledText(frame, height=15, width=80, state="disabled")
	debug_text.grid(row=7, column=0, columnspan=2, sticky="nsew")

	# Allow text area to expand/Permitir que el área de texto se expanda
	frame.columnconfigure(1, weight=1)
	frame.rowconfigure(7, weight=1)

	# Process log queue periodically/Procesar la cola de log periódicamente
	def process_log_queue() -> None:
		while True:
			try:
				msg = log_queue.get_nowait()
			except queue.Empty:
				break
			else:
				debug_text.configure(state="normal")
				debug_text.insert(tk.END, msg + "\n")
				debug_text.see(tk.END)
				debug_text.configure(state="disabled")

		root.after(200, process_log_queue)

	process_log_queue()

	root.mainloop()


if __name__ == "__main__":
	create_app()

