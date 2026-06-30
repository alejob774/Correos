# -*- coding: utf-8 -*-
"""
Envía un mismo mensaje adjuntando uno o varios .zip según identificadores ↔ contacto.

- Persistencia SIN archivos: USA el Registro de Windows (HKCU\Software\EnvioZipUI)
- UI compacta con pestañas: Enviar | Contactos
- SOLO Outlook (COM) – sin SMTP
- Modo prueba (simulado)
- Importar contactos desde Excel (xlsx / xlsm / xls)
- Varios identificadores (.zip) por email, fusionando valores

Requisitos opcionales:
  - pywin32 (para Outlook):  pip install pywin32
  - pandas + openpyxl (para Excel): pip install pandas openpyxl
"""

import os
import re
import json
import threading
import traceback
from datetime import datetime
import sys
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# --- WinReg (persistencia sin archivos) ---
import winreg

REG_BASE_PATH = r"Software\EnvioZipUI"
REG_VALUE_CONTACTS = "Contacts"
REG_VALUE_SETTINGS = "Settings"

def _reg_open_or_create():
    try:
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_BASE_PATH)
        return key
    except Exception as e:
        print("Error creando clave de registro:", e)
        return None

def _reg_read_json(value_name: str, default):
    key = _reg_open_or_create()
    if not key:
        return default
    try:
        data, _ = winreg.QueryValueEx(key, value_name)
        return json.loads(data)
    except FileNotFoundError:
        return default
    except Exception:
        return default

def _reg_write_json(value_name: str, obj) -> bool:
    key = _reg_open_or_create()
    if not key:
        return False
    try:
        data = json.dumps(obj, ensure_ascii=False)
        winreg.SetValueEx(key, value_name, 0, winreg.REG_SZ, data)
        return True
    except Exception as e:
        print("Error escribiendo en el registro:", e)
        return False

# Intentar importar Outlook
HAS_OUTLOOK = False
try:
    import win32com.client as win32  # requiere: pip install pywin32
    import pythoncom

    HAS_OUTLOOK = True
except Exception:
    HAS_OUTLOOK = False

# Importar pandas para Excel (opcional)
try:
    import pandas as pd  # requiere: pip install pandas openpyxl
    HAS_PANDAS = True
except Exception:
    HAS_PANDAS = False

APP_TITLE = "Envía ZIP por Email"

EMAIL_REGEX = re.compile(r"^[^\@\s]+@[^\@\s]+\.[^\@\s]+$")

def validar_email(email: str) -> bool:
    return bool(EMAIL_REGEX.match((email or "").strip()))

def encontrar_zip_para_identificador(carpeta: str, identificador: str):
    """
    Devuelve la ruta del .zip que mejor coincida para el identificador:

      1) Coincidencia exacta (nombre sin extensión == identificador)
      2) Si no, primer .zip cuyo nombre contenga el identificador (case-insensitive)
    """
    if not carpeta or not os.path.isdir(carpeta):
        return None

    ident = (identificador or "").strip()
    if not ident:
        return None

    ident_lower = ident.lower()
    zips = [f for f in os.listdir(carpeta) if f.lower().endswith(".zip")]
    if not zips:
        return None

    # 1) Exacta
    for name in zips:
        base = os.path.splitext(name)[0]
        if base.lower() == ident_lower:
            return os.path.join(carpeta, name)

    # 2) Contenga
    for name in zips:
        base = os.path.splitext(name)[0]
        if ident_lower in base.lower():
            return os.path.join(carpeta, name)

    return None

def parsear_identificadores(raw_ident: str, email: str):
    """
    Convierte el campo 'identificador' en una lista de identificadores.

    - Admite separados por coma o punto y coma:  "1234,5678; 9012"
    - Si viene vacío, usa la parte antes de la @ del email.
    """
    raw_ident = (raw_ident or "").strip()
    if not raw_ident:
        base = (email or "").split("@")[0].strip()
        return [base] if base else []

    partes = re.split(r"[;,]", raw_ident)
    idents = [p.strip() for p in partes if p.strip()]
    return idents

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        # Algo más ancho y no tan alto para que todo quepa bien
        self.geometry("900x660")
        self.resizable(True, True)

        # Estado/persistencia
        self.contactos = _reg_read_json(REG_VALUE_CONTACTS, default=[])
        self.ajustes = _reg_read_json(REG_VALUE_SETTINGS, default={})

        self._build_ui()
        self._cargar_ajustes_en_ui()
        self._refrescar_tabla()

    # -------------------- UI --------------------
    def _build_ui(self):
        pad = 8

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=pad, pady=pad)

        # --- TAB ENVIAR ---
        self.tab_enviar = ttk.Frame(self.nb)
        self.nb.add(self.tab_enviar, text="Enviar")

        # Usamos un PanedWindow vertical para que todo entre mejor:
        pw_enviar = ttk.Panedwindow(self.tab_enviar, orient=tk.VERTICAL)
        pw_enviar.pack(fill=tk.BOTH, expand=True)

        frame_superior = ttk.Frame(pw_enviar)
        frame_inferior = ttk.Frame(pw_enviar)
        pw_enviar.add(frame_superior, weight=3)
        pw_enviar.add(frame_inferior, weight=2)

        # --- Parte superior: carpeta, asunto, cuerpo, opciones ---
        frm_path = ttk.Frame(frame_superior)
        frm_path.pack(fill=tk.X, padx=pad, pady=(pad, 4))
        ttk.Label(frm_path, text="Carpeta .zip:").pack(side=tk.LEFT)
        self.var_carpeta = tk.StringVar()
        ttk.Entry(frm_path, textvariable=self.var_carpeta).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=6
        )
        ttk.Button(frm_path, text="Seleccionar...", command=self._seleccionar_carpeta).pack(side=tk.LEFT)

        frm_asunto = ttk.Frame(frame_superior)
        frm_asunto.pack(fill=tk.X, padx=pad, pady=4)
        ttk.Label(frm_asunto, text="Asunto:").pack(side=tk.LEFT)
        self.var_asunto = tk.StringVar()
        ttk.Entry(frm_asunto, textvariable=self.var_asunto).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=6
        )

        frm_body = ttk.Frame(frame_superior)
        frm_body.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(0, 4))
        ttk.Label(frm_body, text="Mensaje:").pack(anchor="w")
        self.txt_body = tk.Text(frm_body, height=6, wrap="word")
        self.txt_body.pack(fill=tk.BOTH, expand=True)

        frm_opts = ttk.Frame(frame_superior)
        frm_opts.pack(fill=tk.X, padx=pad, pady=(0, 4))
        self.var_testmode = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frm_opts,
            text="Modo prueba (no envía)",
            variable=self.var_testmode
        ).pack(side=tk.LEFT)
        if not HAS_OUTLOOK:
            ttk.Label(
                frm_opts,
                text="⚠ Outlook no disponible (se requiere para enviar)",
                foreground="red"
            ).pack(side=tk.LEFT, padx=12)

        frm_actions = ttk.Frame(frame_superior)
        frm_actions.pack(fill=tk.X, padx=pad, pady=(0, 4))
        ttk.Button(frm_actions, text="Enviar (1 clic)", command=self._confirmar_y_enviar).pack(side=tk.LEFT)
        ttk.Button(
            frm_actions,
            text="Contactos",
            command=lambda: self.nb.select(self.tab_contactos)
        ).pack(side=tk.LEFT, padx=6)
        ttk.Button(frm_actions, text="Guardar ajustes", command=self._guardar_ajustes_desde_ui).pack(
            side=tk.LEFT, padx=6
        )

        # --- Parte inferior: log compacto ---
        frm_log = ttk.Labelframe(frame_inferior, text="Registro / Progreso")
        frm_log.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(0, pad))
        self.txt_log = tk.Text(frm_log, height=8, wrap="word", state="disabled")
        self.txt_log.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # --- TAB CONTACTOS ---
        self.tab_contactos = ttk.Frame(self.nb)
        self.nb.add(self.tab_contactos, text="Contactos")

        topc = ttk.Frame(self.tab_contactos)
        topc.pack(fill=tk.X, padx=pad, pady=(pad, 4))

        ttk.Label(topc, text="Email:").grid(row=0, column=0, sticky="w")
        self.var_email = tk.StringVar()
        ttk.Entry(topc, textvariable=self.var_email, width=35).grid(row=0, column=1, sticky="w", padx=6)

        ttk.Label(topc, text="Identificador:").grid(row=0, column=2, sticky="w")
        self.var_ident = tk.StringVar()
        ttk.Entry(topc, textvariable=self.var_ident, width=22).grid(row=0, column=3, sticky="w", padx=6)

        btns = ttk.Frame(self.tab_contactos)
        btns.pack(fill=tk.X, padx=pad, pady=(0, 4))
        ttk.Button(btns, text="Añadir / Actualizar", command=self._add_or_update_contact).pack(side=tk.LEFT)
        ttk.Button(btns, text="Eliminar seleccionado", command=self._delete_selected_contact).pack(
            side=tk.LEFT, padx=6
        )
        ttk.Button(btns, text="Guardar", command=self._save_contacts).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text="Importar Excel...", command=self._import_contacts_from_excel).pack(
            side=tk.LEFT, padx=6
        )

        frame_table = ttk.Frame(self.tab_contactos)
        frame_table.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(0, pad))

        cols = ("email", "identificador")
        self.tree = ttk.Treeview(frame_table, columns=cols, show="headings", selectmode="browse")

        for col, text, width in [
            ("email", "Email", 300),
            ("identificador", "Identificadores (.zip)", 320),
        ]:
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w")

        vsb = ttk.Scrollbar(frame_table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)

    # -------------------- Persistencia --------------------
    def _cargar_ajustes_en_ui(self):
        carpeta = self.ajustes.get("carpeta", "")
        asunto = self.ajustes.get("asunto", "")
        body = self.ajustes.get("body", "")
        testmode = self.ajustes.get("testmode", False)

        self.var_carpeta.set(carpeta)
        self.var_asunto.set(asunto)
        self.txt_body.delete("1.0", tk.END)
        self.txt_body.insert("1.0", body)
        self.var_testmode.set(testmode)

    def _guardar_ajustes_desde_ui(self):
        self.ajustes = {
            "carpeta": self.var_carpeta.get().strip(),
            "asunto": self.var_asunto.get().strip(),
            "body": self.txt_body.get("1.0", tk.END).strip(),
            "testmode": bool(self.var_testmode.get()),
        }
        ok = _reg_write_json(REG_VALUE_SETTINGS, self.ajustes)
        if ok:
            self._log("Ajustes guardados en Registro (HKCU).")
            messagebox.showinfo("Guardado", "Ajustes guardados.")
        else:
            messagebox.showerror("Error", "No se pudieron guardar los ajustes en el Registro.")

    # -------------------- Helpers UI --------------------
    def _log(self, msg: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert(tk.END, f"{datetime.now():%H:%M:%S}  {msg}\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state="disabled")

    def _seleccionar_carpeta(self):
        path = filedialog.askdirectory(title="Selecciona la carpeta con los .zip")
        if path:
            self.var_carpeta.set(path)
            self._log(f"Carpeta: {path}")

    # -------------------- Contactos --------------------
    def _refrescar_tabla(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for idx, c in enumerate(self.contactos):
            self.tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(c.get("email", ""), c.get("identificador", "")),
            )

    def _on_tree_select(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        c = self.contactos[idx]
        self.var_email.set(c.get("email", ""))
        self.var_ident.set(c.get("identificador", ""))

    def _add_or_update_contact(self):
        email = self.var_email.get().strip()
        ident_input = self.var_ident.get().strip()

        if not validar_email(email):
            messagebox.showerror("Email inválido", "Ingresa un correo válido.")
            return

        if not ident_input:
            ident_input = email.split("@")[0]

        nuevos_idents = set(parsear_identificadores(ident_input, email))

        updated = False
        for c in self.contactos:
            if c.get("email", "").lower() == email.lower():
                existentes_raw = c.get("identificador", "")
                existentes_idents = set(parsear_identificadores(existentes_raw, email))
                todos = existentes_idents.union(nuevos_idents)

                if not todos:
                    base = email.split("@")[0]
                    if base:
                        todos.add(base)

                c["identificador"] = ", ".join(sorted(todos))
                updated = True
                break

        if not updated:
            if not nuevos_idents:
                base = email.split("@")[0]
                if base:
                    nuevos_idents.add(base)
            ident_str = ", ".join(sorted(nuevos_idents))
            self.contactos.append({"email": email, "identificador": ident_str})

        if _reg_write_json(REG_VALUE_CONTACTS, self.contactos):
            self._refrescar_tabla()
            self._log(f"Contacto guardado/actualizado: {email}")
            messagebox.showinfo("Guardado", "Contacto guardado en Registro.")
        else:
            messagebox.showerror("Error", "No se pudo guardar el contacto en el Registro.")

    def _delete_selected_contact(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Selecciona", "Selecciona un contacto para eliminar.")
            return

        idx = int(sel[0])
        c = self.contactos[idx]
        if messagebox.askyesno("Confirmar", f"¿Eliminar '{c.get('email')}'?"):
            del self.contactos[idx]
            if _reg_write_json(REG_VALUE_CONTACTS, self.contactos):
                self._refrescar_tabla()
                self._log(f"Eliminado: {c.get('email')}")
            else:
                messagebox.showerror("Error", "No se pudo actualizar el Registro.")

    def _save_contacts(self):
        if _reg_write_json(REG_VALUE_CONTACTS, self.contactos):
            self._refrescar_tabla()
            self._log("Registro de contactos guardado en HKCU.")
            messagebox.showinfo("Guardado", "Registro de contactos guardado.")
        else:
            messagebox.showerror("Error", "No se pudo guardar en el Registro.")

    def _import_contacts_from_excel(self):
        """
        Importa contactos desde un Excel.

        Formato esperado:
          - Columna 'email'         (obligatoria)
          - Columna 'identificador' (opcional, se espera 1 identificador por fila)

        Cada fila = un (email, identificador).
        Si un email aparece en varias filas, sus identificadores se agrupan.
        Si el email ya existe en contactos, se fusionan identificadores.
        """
        if not HAS_PANDAS:
            messagebox.showerror(
                "Error",
                "pandas no está instalado.\nInstala con:\n  pip install pandas openpyxl"
            )
            return

        path = filedialog.askopenfilename(
            title="Selecciona archivo Excel de contactos",
            filetypes=[("Excel", "*.xlsx;*.xlsm;*.xls"), ("Todos los archivos", "*.*")]
        )
        if not path:
            return

        try:
            df = pd.read_excel(path)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el Excel:\n{e}")
            return

        df.columns = [str(c).strip().lower() for c in df.columns]

        if "email" not in df.columns:
            messagebox.showerror("Error", "El Excel debe tener una columna 'email'.")
            return

        acumulado = {}  # email_lower -> {"email": email_original, "idents": set(...)}

        for _, row in df.iterrows():
            email = str(row.get("email", "")).strip()
            if not email or not validar_email(email):
                continue

            email_lower = email.lower()

            if email_lower not in acumulado:
                acumulado[email_lower] = {
                    "email": email,
                    "idents": set(),
                }

            ident_raw = ""
            if "identificador" in df.columns:
                ident_raw = str(row.get("identificador", "")).strip()

            if ident_raw:
                for ident in parsear_identificadores(ident_raw, email):
                    if ident:
                        acumulado[email_lower]["idents"].add(ident)

        existentes_map = {}
        for c in self.contactos:
            em = (c.get("email") or "").strip().lower()
            if em:
                existentes_map[em] = c

        nuevos = 0
        actualizados = 0

        for email_lower, data in acumulado.items():
            email = data["email"]
            nuevos_idents = data["idents"]

            existente = existentes_map.get(email_lower)

            if existente:
                ident_existente_raw = existente.get("identificador", "")
                idents_existentes = set(parsear_identificadores(ident_existente_raw, email))
                todos = idents_existentes.union(nuevos_idents)

                if not todos:
                    base = email.split("@")[0]
                    if base:
                        todos.add(base)

                existente["identificador"] = ", ".join(sorted(todos))
                actualizados += 1
            else:
                if nuevos_idents:
                    ident_str = ", ".join(sorted(nuevos_idents))
                else:
                    ident_str = email.split("@")[0]

                self.contactos.append({
                    "email": email,
                    "identificador": ident_str,
                })
                nuevos += 1

        if _reg_write_json(REG_VALUE_CONTACTS, self.contactos):
            self._refrescar_tabla()
            self._log(f"Importación desde Excel: {nuevos} nuevos, {actualizados} actualizados.")
            messagebox.showinfo(
                "Importación completada",
                f"Se importaron {nuevos} nuevos contactos y se actualizaron {actualizados}."
            )
        else:
            messagebox.showerror("Error", "No se pudieron guardar los contactos en el Registro.")

    # -------------------- Envío --------------------
    def _confirmar_y_enviar(self):
        if not self.contactos:
            messagebox.showwarning("Sin contactos", "Agrega al menos un contacto.")
            return

        if not HAS_OUTLOOK:
            messagebox.showerror(
                "Outlook no disponible",
                "No se detecta pywin32/Outlook.\nInstala pywin32 y asegúrate de tener Outlook configurado."
            )
            return

        carpeta = self.var_carpeta.get().strip()
        if not carpeta or not os.path.isdir(carpeta):
            messagebox.showwarning("Carpeta inválida", "Selecciona una carpeta válida con .zip.")
            return

        asunto = self.var_asunto.get().strip()
        body = self.txt_body.get("1.0", tk.END).strip()
        if not asunto:
            messagebox.showwarning("Asunto vacío", "Escribe un asunto.")
            return

        if not messagebox.askyesno("Confirmar", "¿Iniciar envío ahora usando Outlook?"):
            return

        self._guardar_ajustes_desde_ui()
        threading.Thread(target=self._enviar_todo, daemon=True).start()

    def _enviar_todo(self):
        t_total0 = time.perf_counter()
        self._log("Iniciando proceso de envío (Outlook).")

        carpeta = self.var_carpeta.get().strip()
        asunto = self.var_asunto.get().strip()
        body = self.txt_body.get("1.0", tk.END).strip()
        testmode = bool(self.var_testmode.get())

        if not HAS_OUTLOOK:
            self._log("⚠️ Outlook no disponible. Aborta envío.")
            return

        com_inicializado = False
        try:
            pythoncom.CoInitialize()
            com_inicializado = True
        except Exception as e:
            self._log(f"⚠️ No se pudo inicializar COM para Outlook: {e}")
            return

        try:
            outlook = win32.Dispatch("Outlook.Application")
            session = outlook.GetNamespace("MAPI")
        except Exception as e:
            self._log(f"⚠️ No se pudo iniciar Outlook: {e}")
            if com_inicializado:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            return

        default_from = ""
        try:
            if session.Accounts and session.Accounts.Count > 0:
                default_from = session.Accounts.Item(1).SmtpAddress
        except Exception:
            default_from = ""

        total = len(self.contactos)
        enviados = 0
        omitidos = 0
        errores = 0

        for idx, c in enumerate(self.contactos, start=1):
            email = (c.get("email") or "").strip()
            raw_ident = (c.get("identificador") or "").strip()

            if not email or not validar_email(email):
                self._log(f"[{idx}/{total}] Omitido (email inválido): {email!r}")
                omitidos += 1
                continue

            ident_list = parsear_identificadores(raw_ident, email)

            attach_paths = []
            for ident in ident_list:
                zip_path = encontrar_zip_para_identificador(carpeta, ident)
                if not zip_path:
                    self._log(f"[{idx}/{total}] Aviso: sin .zip para '{ident}' → {email}")
                    continue
                attach_paths.append(zip_path)

            if not attach_paths:
                self._log(f"[{idx}/{total}] Omitido (ningún .zip válido para {raw_ident!r}) → {email}")
                omitidos += 1
                continue

            try:
                if testmode:
                    nombres = ", ".join(os.path.basename(p) for p in attach_paths)
                    self._log(f"[{idx}/{total}] (Simulado) {email} ← {nombres}")
                else:
                    t_send0 = time.perf_counter()

                    mail = outlook.CreateItem(0)  # 0 = olMailItem
                    mail.To = email
                    mail.Subject = asunto
                    mail.Body = body

                    for attach_path in attach_paths:
                        if attach_path and os.path.isfile(attach_path):
                            mail.Attachments.Add(Source=attach_path)

                    mail.Save()
                    entry_id = ""
                    try:
                        entry_id = mail.EntryID or ""
                    except Exception:
                        entry_id = ""

                    mail.Send()

                    elapsed_send = time.perf_counter() - t_send0
                    nombres = ", ".join(os.path.basename(p) for p in attach_paths)
                    from_info = default_from or "(remitente Outlook por defecto)"

                    if entry_id:
                        self._log(
                            f"[{idx}/{total}] ✅ Enviado a {email} (adjuntos: {nombres}) "
                            f"en {elapsed_send:.2f}s  Remitente: {from_info}  EntryID: {entry_id}"
                        )
                    else:
                        self._log(
                            f"[{idx}/{total}] ✅ Enviado a {email} (adjuntos: {nombres}) "
                            f"en {elapsed_send:.2f}s  Remitente: {from_info}"
                        )

                enviados += 1
            except Exception as e:
                errores += 1
                self._log(f"[{idx}/{total}] ❌ Error con {email}: {e}")
                self._log(traceback.format_exc())

        total_elapsed = time.perf_counter() - t_total0
        self._log(
            f"Finalizado. Enviados: {enviados}, Omitidos: {omitidos}, Errores: {errores}. "
            f"Tiempo total: {total_elapsed:.2f}s"
        )

        if com_inicializado:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

if __name__ == "__main__":
    if sys.platform.startswith("win"):
        try:
            from ctypes import windll

            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    app = App()
    app.mainloop()