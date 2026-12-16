#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
clickup_governance_export.py
============================
Extrae la configuracion de un Workspace de ClickUp (API v2 + Docs v3) y la guarda
en formatos estructurados para gobernanza de datos.

Requisitos: Python 3.9+ (solo libreria estandar). Si openpyxl esta instalado,
ademas genera un Excel consolidado.

Uso rapido
----------
  1) Exporta CLICKUP_API_TOKEN y, opcionalmente, CLICKUP_WORKSPACE_ID
  python clickup_governance_export.py                       # todo el Workspace
  python clickup_governance_export.py --space-ids 123,456   # solo ciertos Espacios
  python clickup_governance_export.py --include-tasks       # + tareas y uso de campos
  python clickup_governance_export.py --include-archived    # + elementos archivados

Salida (carpeta clickup_export_<workspace>_<fecha>/)
----------------------------------------------------
  raw/         JSON crudo de cada endpoint (respaldo / auditoria)
  tables/      CSV normalizados (UTF-8 con BOM, listos para Excel / Power BI)
               Incluye plantillas de tarea, lista y carpeta, y quien creo cada vista,
               doc, etiqueta, grupo, webhook y meta (id, nombre, email, si sigue activo)
  governance/  Reportes: campos duplicados, variantes de estados, hallazgos,
               resumen de creadores
  manifest.json  Conteos, parametros y errores de la corrida
  clickup_governance.xlsx (opcional, si hay openpyxl)

Solo hace llamadas GET: no modifica nada en ClickUp.
"""
import argparse
import csv
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path

# Personal access token; read it only from the environment.
CLICKUP_API_TOKEN = os.getenv("CLICKUP_API_TOKEN", "")
# Workspace a exportar (deja "" para usar el unico Workspace que vea el token)
WORKSPACE_ID = os.getenv("CLICKUP_WORKSPACE_ID", "")
# True = consulta tambien los miembros con acceso a cada lista (1 llamada extra por lista)
INCLUDE_LIST_MEMBERS = True

BASE_V2 = "https://api.clickup.com/api/v2"
BASE_V3 = "https://api.clickup.com/api/v3"
ROLES = {1: "owner", 2: "admin", 3: "member", 4: "guest"}


# --------------------------------------------------------------------------- #
# Cliente HTTP con limite de velocidad y reintentos
# --------------------------------------------------------------------------- #
class ClickUpClient:
    def __init__(self, token, max_rpm=90, retries=5):
        self.token = token
        self.min_interval = 60.0 / max_rpm
        self.retries = retries
        self.last_call = 0.0
        self.calls = 0
        self.errors = []

    def _throttle(self):
        wait = self.min_interval - (time.monotonic() - self.last_call)
        if wait > 0:
            time.sleep(wait)
        self.last_call = time.monotonic()

    def get(self, path, params=None, base=BASE_V2):
        """GET que devuelve dict, o None si el endpoint no esta disponible (se registra el error)."""
        url = base + path + ("?" + urllib.parse.urlencode(params) if params else "")
        last = ""
        for attempt in range(self.retries):
            self._throttle()
            req = urllib.request.Request(
                url, headers={"Authorization": self.token, "Accept": "application/json"})
            try:
                with urllib.request.urlopen(req, timeout=60) as resp:
                    self.calls += 1
                    return json.loads(resp.read().decode("utf-8") or "{}")
            except urllib.error.HTTPError as e:
                self.calls += 1
                body = e.read().decode("utf-8", errors="replace")[:300]
                last = f"HTTP {e.code}: {body}"
                if e.code == 401:
                    sys.exit("ERROR 401: token invalido o sin acceso. Revisa CLICKUP_API_TOKEN.")
                if e.code == 429:
                    reset = e.headers.get("X-RateLimit-Reset")
                    retry_after = e.headers.get("Retry-After")
                    if reset and reset.isdigit():
                        wait = max(1.0, int(reset) - time.time() + 1)
                    elif retry_after and retry_after.isdigit():
                        wait = int(retry_after)
                    else:
                        wait = 30
                    wait = min(wait, 120)
                    log(f"  limite de velocidad alcanzado, esperando {wait:.0f}s...")
                    time.sleep(wait)
                    continue
                if e.code >= 500:
                    time.sleep(2 ** attempt)
                    continue
                break  # 400/403/404: no tiene sentido reintentar
            except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
                last = f"red: {e}"
                time.sleep(2 ** attempt)
        self.errors.append({"endpoint": path, "params": params or {}, "error": last})
        log(f"  aviso: {path} no disponible ({last[:90]})")
        return None


# --------------------------------------------------------------------------- #
# Utilidades
# --------------------------------------------------------------------------- #
def log(msg):
    print(msg, flush=True)


def ts(value):
    """Epoch en milisegundos (str/int) -> ISO 8601 UTC. Vacio si no aplica."""
    try:
        if value in (None, "", 0, "0"):
            return ""
        return datetime.fromtimestamp(int(value) / 1000, tz=timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    except (ValueError, TypeError, OverflowError, OSError):
        return str(value)


def norm(text):
    """Normaliza nombres para comparar: sin tildes, minusculas, sin signos."""
    text = unicodedata.normalize("NFKD", str(text or ""))
    text = "".join(c for c in text if not unicodedata.combining(c)).lower()
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", text)).strip()


def similarity(a, b):
    """Similitud 0-1 entre dos nombres normalizados (tolera palabras en otro orden)."""
    if a == b:
        return 1.0
    sm = SequenceMatcher(None, a, b)
    best = sm.ratio() if sm.quick_ratio() >= 0.6 else 0.0
    sa, sb = " ".join(sorted(a.split())), " ".join(sorted(b.split()))
    if (sa, sb) != (a, b):
        best = max(best, SequenceMatcher(None, sa, sb).ratio())
    return best


def cell(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def write_csv(path, rows):
    cols = []
    for r in rows:
        for k in r:
            if k not in cols:
                cols.append(k)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            w.writerow([cell(r.get(c)) for c in cols])


def write_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def user_label(u):
    u = u or {}
    return u.get("email") or u.get("username") or str(u.get("id") or "")


# --------------------------------------------------------------------------- #
# Extraccion
# --------------------------------------------------------------------------- #
class Extractor:
    def __init__(self, client, args):
        self.c = client
        self.a = args
        self.raw = defaultdict(list)       # nombre -> respuestas crudas
        self.t = defaultdict(list)         # nombre de tabla -> filas
        self.fields = {}                   # field_id -> definicion
        self.field_locs = defaultdict(dict)  # field_id -> {(nivel, id): fila}
        self.usage = defaultdict(lambda: [0, 0])  # field_id -> [tareas vistas, con valor]
        self.users = {}                    # user_id -> (nombre, email) de los miembros actuales

    # -- personas ----------------------------------------------------------- #
    def who(self, value, prefix="creator"):
        """Convierte un ID o un objeto de usuario en columnas id / nombre / email / sigue en el Workspace."""
        uid, name, email = "", "", ""
        if isinstance(value, dict):
            value = value.get("user") if isinstance(value.get("user"), dict) else value
            uid = value.get("id") or ""
            name, email = value.get("username") or "", value.get("email") or ""
        elif value not in (None, "", 0):
            uid = value
        known = self.users.get(str(uid))
        if known:
            name, email = name or known[0], email or known[1]
        elif str(uid).startswith("-") and not name:
            name = "Sistema, integracion o agente (no es una persona)"
        return {f"{prefix}_id": uid, f"{prefix}_name": name, f"{prefix}_email": email,
                f"{prefix}_in_workspace": bool(known) if uid != "" else ""}

    def people(self, values):
        """Lista de usuarios (IDs u objetos) -> texto 'email; email'."""
        out = []
        for v in values or []:
            w = self.who(v, "u")
            out.append(str(w["u_email"] or w["u_name"] or w["u_id"]))
        return "; ".join(x for x in out if x)

    @staticmethod
    def _items(data, key):
        """Devuelve la lista de elementos de una respuesta aunque cambie el nombre de la clave."""
        if isinstance(data, list):
            return data
        if isinstance(data.get(key), list):
            return data[key]
        for v in data.values():
            if isinstance(v, list):
                return v
        return []

    # -- helpers ------------------------------------------------------------ #
    def _archived_flags(self):
        return ["false", "true"] if self.a.include_archived else ["false"]

    def _statuses(self, scope_type, obj, path, space_id):
        for s in obj.get("statuses") or []:
            self.t["statuses"].append({
                "scope_type": scope_type, "scope_id": obj.get("id"), "scope_name": obj.get("name"),
                "path": path, "space_id": space_id, "status": s.get("status"),
                "status_normalized": norm(s.get("status")), "type": s.get("type"),
                "color": s.get("color"), "orderindex": s.get("orderindex")})

    def _fields(self, level, loc_id, loc_name, path, space_id, endpoint):
        data = self.c.get(endpoint)
        if data is None:
            return
        self.raw["custom_fields"].append({"level": level, "location_id": loc_id, "response": data})
        for f in data.get("fields") or []:
            fid = f.get("id")
            if not fid:
                continue
            self.fields.setdefault(fid, f)
            self.field_locs[fid][(level, str(loc_id))] = {
                "field_id": fid, "field_name": f.get("name"), "level": level,
                "location_id": loc_id, "location_name": loc_name, "path": path, "space_id": space_id}

    def _views(self, level, loc_id, path, space_id, endpoint):
        data = self.c.get(endpoint)
        if data is None:
            return
        self.raw["views"].append({"level": level, "location_id": loc_id, "response": data})
        for v in data.get("views") or []:
            self.t["views"].append({
                "id": v.get("id"), "name": v.get("name"), "type": v.get("type"), "level": level,
                "location_id": loc_id, "path": path, "space_id": space_id,
                "visibility": v.get("visibility"), "protected": v.get("protected"),
                **self.who(v.get("creator")), "date_created": ts(v.get("date_created")),
                "protected_by": self.people([v.get("protected_by")] if v.get("protected_by") else []),
                "date_protected": ts(v.get("date_protected"))})

    # -- workspace ---------------------------------------------------------- #
    def pick_workspace(self):
        data = self.c.get("/team")
        teams = (data or {}).get("teams") or []
        if not teams:
            sys.exit("No se encontro ningun Workspace con este token.")
        if self.a.workspace_id:
            teams = [t for t in teams if str(t.get("id")) == str(self.a.workspace_id)]
            if not teams:
                sys.exit(f"El token no tiene acceso al Workspace {self.a.workspace_id}.")
        elif len(teams) > 1:
            log("El token ve varios Workspaces. Usa --workspace-id con uno de estos:")
            for t in teams:
                log(f"  {t.get('id')}  {t.get('name')}")
            sys.exit(1)
        self.team = teams[0]
        self.tid = str(self.team["id"])
        self.raw["workspace"].append(self.team)
        for m in self.team.get("members") or []:
            u = m.get("user") or {}
            if u.get("id") is not None:
                self.users[str(u["id"])] = (u.get("username") or "", u.get("email") or "")
        for m in self.team.get("members") or []:
            u = m.get("user") or {}
            self.t["members"].append({
                "id": u.get("id"), "username": u.get("username"), "email": u.get("email"),
                "role": ROLES.get(u.get("role"), u.get("role")), "custom_role": (u.get("custom_role") or {}).get("name") if isinstance(u.get("custom_role"), dict) else u.get("custom_role"),
                "date_invited": ts(u.get("date_invited")), "date_joined": ts(u.get("date_joined")),
                "last_active": ts(u.get("last_active")),
                "invited_by": user_label(m.get("invited_by")),
                "invited_by_id": (m.get("invited_by") or {}).get("id")})

    def workspace_level(self):
        tid = self.tid
        self._fields("workspace", tid, self.team.get("name"), "", "", f"/team/{tid}/field")
        self._views("workspace", tid, "", "", f"/team/{tid}/view")

        simple = [  # (tabla, endpoint, params, clave en la respuesta)
            ("custom_task_types", f"/team/{tid}/custom_item", None, "custom_items"),
            ("user_groups", "/group", {"team_id": tid}, "groups"),
            ("custom_roles", f"/team/{tid}/customroles", None, "custom_roles"),
            ("webhooks", f"/team/{tid}/webhook", None, "webhooks"),
            ("goals", f"/team/{tid}/goal", {"include_completed": "true"}, "goals"),
            ("task_templates", f"/team/{tid}/taskTemplate", {"page": "0"}, "templates"),
            ("list_templates", f"/team/{tid}/list_template", None, "templates"),
            ("folder_templates", f"/team/{tid}/folder_template", None, "templates"),
        ]
        for table, ep, params, key in simple:
            data = self.c.get(ep, params)
            if data is None:
                continue
            self.raw[table].append(data)
            for it in self._items(data, key):
                if isinstance(it, dict):
                    self.t[table].append(self._flatten(table, it))

        # Docs (API v3, paginada por cursor)
        cursor = None
        while True:
            params = {"limit": "100"}
            if cursor:
                params["next_cursor"] = cursor
            data = self.c.get(f"/workspaces/{tid}/docs", params, base=BASE_V3)
            if data is None:
                break
            self.raw["docs"].append(data)
            for d in data.get("docs") or []:
                parent = d.get("parent") or {}
                self.t["docs"].append({
                    "id": d.get("id"), "name": d.get("name"), "type": d.get("type"),
                    "parent_id": parent.get("id"), "parent_type": parent.get("type"),
                    "public": d.get("public"), "deleted": d.get("deleted"),
                    "archived": d.get("archived"), **self.who(d.get("creator")),
                    "date_created": ts(d.get("date_created")), "date_updated": ts(d.get("date_updated"))})
            cursor = data.get("next_cursor")
            if not cursor:
                break

    def _flatten(self, table, it):
        if table == "user_groups":
            return {"id": it.get("id"), "name": it.get("name"), "handle": it.get("handle"),
                    "date_created": ts(it.get("date_created")), **self.who(it.get("userid")),
                    "n_members": len(it.get("members") or []),
                    "members": "; ".join(user_label(m) for m in it.get("members") or [])}
        if table == "webhooks":
            h = it.get("health") or {}
            return {"id": it.get("id"), "endpoint": it.get("endpoint"), **self.who(it.get("userid")),
                    "events": "; ".join(it.get("events") or []), "space_id": it.get("space_id"),
                    "folder_id": it.get("folder_id"), "list_id": it.get("list_id"),
                    "task_id": it.get("task_id"), "health_status": h.get("status"),
                    "fail_count": h.get("fail_count")}
        if table == "goals":
            return {"id": it.get("id"), "name": it.get("name"), **self.who(it.get("creator")),
                    "owners": self.people(it.get("owners") or ([it["owner"]] if it.get("owner") else [])),
                    "members": self.people(it.get("members")),
                    "date_created": ts(it.get("date_created")), "due_date": ts(it.get("due_date")),
                    "archived": it.get("archived"), "private": it.get("private"),
                    "percent_completed": it.get("percent_completed"), "folder_id": it.get("folder_id")}
        if table == "custom_roles":
            return {"id": it.get("id"), "name": it.get("name"),
                    "inherited_role": ROLES.get(it.get("inherited_role"), it.get("inherited_role")),
                    "date_created": ts(it.get("date_created")),
                    "n_members": len(it.get("members") or []),
                    "members": self.people(it.get("members"))}
        # Tablas genericas (plantillas, tipos de tarea): todo el contenido + creador si viene
        row = {k: (v if not isinstance(v, (dict, list)) else json.dumps(v, ensure_ascii=False))
               for k, v in it.items()}
        for key in ("creator", "created_by", "user", "userid", "owner"):
            if it.get(key) not in (None, "", 0):
                row.update(self.who(it[key]))
                break
        for key in ("date_created", "date_updated"):
            if key in it:
                row[key] = ts(it[key])
        return row

    # -- jerarquia ---------------------------------------------------------- #
    def hierarchy(self):
        wanted = {s.strip() for s in (self.a.space_ids or "").split(",") if s.strip()}
        spaces = []
        for arch in self._archived_flags():
            data = self.c.get(f"/team/{self.tid}/space", {"archived": arch})
            if data:
                self.raw["spaces"].append(data)
                spaces += data.get("spaces") or []
        if wanted:
            spaces = [s for s in spaces if str(s.get("id")) in wanted]
            missing = wanted - {str(s.get("id")) for s in spaces}
            if missing:
                log(f"  aviso: Espacios no encontrados o sin acceso: {', '.join(sorted(missing))}")
        for i, sp in enumerate(spaces, 1):
            sid, sname = sp.get("id"), sp.get("name")
            log(f"[{i}/{len(spaces)}] Espacio: {sname}")
            feats = sp.get("features") or {}
            for mb in sp.get("members") or []:
                w = self.who(mb, "user")
                self.t["space_members"].append({"space_id": sid, "space_name": sname, **w})
            self.t["spaces"].append({
                "id": sid, "name": sname, "private": sp.get("private"), "archived": sp.get("archived"),
                "multiple_assignees": sp.get("multiple_assignees"),
                "features_enabled": "; ".join(sorted(k for k, v in feats.items()
                                                    if isinstance(v, dict) and v.get("enabled"))),
                "n_statuses": len(sp.get("statuses") or []),
                "n_members": len(sp.get("members") or []),
                "members": self.people(sp.get("members"))})
            self._statuses("space", sp, sname, sid)
            self._fields("space", sid, sname, sname, sid, f"/space/{sid}/field")
            self._views("space", sid, sname, sid, f"/space/{sid}/view")
            tags = self.c.get(f"/space/{sid}/tag")
            if tags:
                self.raw["tags"].append({"space_id": sid, "response": tags})
                for tg in tags.get("tags") or []:
                    self.t["tags"].append({"space_id": sid, "space_name": sname, "name": tg.get("name"),
                                           "name_normalized": norm(tg.get("name")),
                                           **self.who(tg.get("creator")),
                                           "tag_fg": tg.get("tag_fg"), "tag_bg": tg.get("tag_bg")})
            # Carpetas y sus listas
            for arch in self._archived_flags():
                data = self.c.get(f"/space/{sid}/folder", {"archived": arch})
                if not data:
                    continue
                self.raw["folders"].append({"space_id": sid, "response": data})
                for fo in data.get("folders") or []:
                    fid, fpath = fo.get("id"), f"{sname} / {fo.get('name')}"
                    lists = fo.get("lists")
                    if lists is None:
                        ld = self.c.get(f"/folder/{fid}/list", {"archived": arch}) or {}
                        lists = ld.get("lists") or []
                    self.t["folders"].append({
                        "id": fid, "name": fo.get("name"), "space_id": sid, "space_name": sname,
                        "path": fpath, "hidden": fo.get("hidden"), "archived": fo.get("archived"),
                        "override_statuses": fo.get("override_statuses"),
                        "task_count": fo.get("task_count"), "n_lists": len(lists)})
                    self._statuses("folder", fo, fpath, sid)
                    self._fields("folder", fid, fo.get("name"), fpath, sid, f"/folder/{fid}/field")
                    self._views("folder", fid, fpath, sid, f"/folder/{fid}/view")
                    for li in lists:
                        self._list(li, sid, sname, fid, fo.get("name"), fpath)
            # Listas sin carpeta
            for arch in self._archived_flags():
                data = self.c.get(f"/space/{sid}/list", {"archived": arch})
                if not data:
                    continue
                self.raw["folderless_lists"].append({"space_id": sid, "response": data})
                for li in data.get("lists") or []:
                    self._list(li, sid, sname, "", "", sname)

    def _list(self, li, sid, sname, fid, fname, parent_path):
        lid = li.get("id")
        detail = self.c.get(f"/list/{lid}") or li
        self.raw["lists"].append(detail)
        path = f"{parent_path} / {detail.get('name')}"
        members = None
        if self.a.list_members:
            md = self.c.get(f"/list/{lid}/member")
            if md is not None:
                self.raw["list_members"].append({"list_id": lid, "response": md})
                members = self._items(md, "members")
                for mb in members:
                    self.t["list_members"].append({"list_id": lid, "list_name": detail.get("name"),
                                                   "path": path, "space_id": sid, **self.who(mb, "user")})
        self.t["lists"].append({
            "id": lid, "name": detail.get("name"), "space_id": sid, "space_name": sname,
            "folder_id": fid, "folder_name": fname, "path": path,
            "task_count": detail.get("task_count"), "archived": detail.get("archived"),
            "override_statuses": detail.get("override_statuses"),
            "n_statuses": len(detail.get("statuses") or []),
            "due_date": ts(detail.get("due_date")), "start_date": ts(detail.get("start_date")),
            "assignee": user_label(detail.get("assignee")) if detail.get("assignee") else "",
            "n_members": len(members) if members is not None else "",
            "members": self.people(members) if members is not None else "",
            "permission_level": detail.get("permission_level"),
            "has_description": bool(detail.get("content"))})
        self._statuses("list", detail, path, sid)
        self._fields("list", lid, detail.get("name"), path, sid, f"/list/{lid}/field")
        self._views("list", lid, path, sid, f"/list/{lid}/view")
        if self.a.include_tasks:
            self._tasks(lid, path, sid)

    def _tasks(self, lid, path, sid):
        page = 0
        while True:
            data = self.c.get(f"/list/{lid}/task", {
                "page": str(page), "include_closed": "true", "subtasks": "true",
                "archived": "false"})
            tasks = (data or {}).get("tasks") or []
            for tk in tasks:
                st = tk.get("status") or {}
                filled = 0
                for cf in tk.get("custom_fields") or []:
                    u = self.usage[cf.get("id")]
                    u[0] += 1
                    if cf.get("value") not in (None, "", [], {}):
                        u[1] += 1
                        filled += 1
                self.t["tasks"].append({
                    "id": tk.get("id"), "custom_id": tk.get("custom_id"), "name": tk.get("name"),
                    "list_id": lid, "path": path, "space_id": sid, "parent": tk.get("parent"),
                    "status": st.get("status"), "status_type": st.get("type"),
                    "custom_item_id": tk.get("custom_item_id"),
                    "priority": (tk.get("priority") or {}).get("priority"),
                    "creator": user_label(tk.get("creator")),
                    "creator_id": (tk.get("creator") or {}).get("id"),
                    "assignees": "; ".join(user_label(a) for a in tk.get("assignees") or []),
                    "tags": "; ".join(t.get("name", "") for t in tk.get("tags") or []),
                    "date_created": ts(tk.get("date_created")), "date_updated": ts(tk.get("date_updated")),
                    "date_closed": ts(tk.get("date_closed")), "start_date": ts(tk.get("start_date")),
                    "due_date": ts(tk.get("due_date")), "time_estimate_ms": tk.get("time_estimate"),
                    "n_custom_fields_filled": filled, "url": tk.get("url")})
            if not tasks or (data or {}).get("last_page", True):
                break
            page += 1

    # -- tablas de campos personalizados ------------------------------------ #
    def build_field_tables(self):
        for fid, f in self.fields.items():
            locs = list(self.field_locs[fid].values())
            self.t["custom_field_locations"] += locs
            opts = (f.get("type_config") or {}).get("options") or []
            opt_names = [str(o.get("name") or o.get("label") or "") for o in opts]
            levels = sorted({l["level"] for l in locs})
            seen, filled = self.usage.get(fid, [0, 0])
            row = {
                "id": fid, "name": f.get("name"), "name_normalized": norm(f.get("name")),
                "type": f.get("type"), "required": f.get("required"),
                "hide_from_guests": f.get("hide_from_guests"),
                "date_created": ts(f.get("date_created")),
                "n_options": len(opts), "options": "; ".join(opt_names),
                "levels_found": "; ".join(levels),
                "n_lists": sum(1 for l in locs if l["level"] == "list"),
                "n_spaces": len({l["space_id"] for l in locs if l["space_id"]}),
                "example_paths": " | ".join(sorted({l["path"] for l in locs if l["path"]})[:5]),
                "type_config": f.get("type_config") or {}}
            if self.a.include_tasks:
                row.update({"tasks_seen": seen, "tasks_filled": filled,
                            "fill_rate_pct": round(100 * filled / seen, 1) if seen else ""})
            self.t["custom_fields"].append(row)


# --------------------------------------------------------------------------- #
# Reportes de gobernanza
# --------------------------------------------------------------------------- #
def governance(ex, threshold):
    g = defaultdict(list)
    finds = g["findings"]

    def find(cat, sev, otype, oid, name, path, detail):
        finds.append({"category": cat, "severity": sev, "object_type": otype, "object_id": oid,
                      "name": name, "path": path, "detail": detail})

    # 1) Campos personalizados duplicados o muy parecidos (IDs distintos)
    fields = ex.t["custom_fields"]
    lists_of = {f["id"]: {l["location_id"] for l in ex.field_locs[f["id"]].values() if l["level"] == "list"}
                for f in fields}
    for i in range(len(fields)):
        a = fields[i]
        for j in range(i + 1, len(fields)):
            b = fields[j]
            na, nb = a["name_normalized"], b["name_normalized"]
            if not na or not nb:
                continue
            if na == nb:
                kind, sim = "exact_name", 1.0
            elif min(len(na), len(nb)) >= 4:
                sim = similarity(na, nb)
                if sim < threshold:
                    continue
                kind = "similar_name"
            else:
                continue
            oa = {norm(o) for o in a["options"].split("; ") if o}
            ob = {norm(o) for o in b["options"].split("; ") if o}
            jac = round(len(oa & ob) / len(oa | ob), 2) if (oa or ob) else ""
            shared = len(lists_of[a["id"]] & lists_of[b["id"]])
            same_type = a["type"] == b["type"]
            if same_type and kind == "exact_name":
                hint = "Candidato fuerte a fusionar: mismo nombre y tipo"
            elif same_type:
                hint = "Revisar: nombre parecido y mismo tipo"
            else:
                hint = "Revisar: mismo concepto con tipos distintos (estandarizar tipo)"
            if shared:
                hint += f"; conviven en {shared} lista(s)"
            g["duplicate_custom_fields"].append({
                "match": kind, "similarity": round(sim, 2), "same_type": same_type,
                "shared_lists": shared, "options_overlap": jac,
                "field_a_id": a["id"], "field_a_name": a["name"], "field_a_type": a["type"],
                "field_a_n_lists": a["n_lists"], "field_a_paths": a["example_paths"],
                "field_b_id": b["id"], "field_b_name": b["name"], "field_b_type": b["type"],
                "field_b_n_lists": b["n_lists"], "field_b_paths": b["example_paths"],
                "suggestion": hint})
    g["duplicate_custom_fields"].sort(key=lambda r: (-r["similarity"], not r["same_type"]))

    for f in fields:
        if "tasks_seen" in f and f["tasks_seen"] and not f["tasks_filled"]:
            find("custom_field_unused", "medium", "custom_field", f["id"], f["name"], f["example_paths"],
                 f"0 de {f['tasks_seen']} tareas con valor")
        elif f.get("fill_rate_pct") not in ("", None) and f["fill_rate_pct"] < 5:
            find("custom_field_low_usage", "low", "custom_field", f["id"], f["name"], f["example_paths"],
                 f"Solo {f['fill_rate_pct']}% de las tareas con valor")

    # 2) Estados: variantes de escritura y tipos inconsistentes
    by_status = defaultdict(list)
    for s in ex.t["statuses"]:
        by_status[s["status_normalized"]].append(s)
    for key, rows in sorted(by_status.items()):
        variants = sorted({r["status"] for r in rows if r["status"]})
        types = sorted({r["type"] for r in rows if r["type"]})
        colors = sorted({r["color"] for r in rows if r["color"]})
        g["status_summary"].append({
            "status_normalized": key, "variants": " | ".join(variants), "n_variants": len(variants),
            "types": " | ".join(types), "n_types": len(types), "n_colors": len(colors),
            "n_locations": len(rows),
            "flag": "; ".join(x for x in [
                "escritura inconsistente" if len(variants) > 1 else "",
                "tipo inconsistente" if len(types) > 1 else ""] if x)})

    # 3) Etiquetas repetidas entre espacios con distinta escritura
    by_tag = defaultdict(list)
    for tg in ex.t["tags"]:
        by_tag[tg["name_normalized"]].append(tg)
    for key, rows in by_tag.items():
        variants = sorted({r["name"] for r in rows})
        if len(variants) > 1:
            find("tag_variants", "low", "tag", "", key, " | ".join(sorted({r["space_name"] for r in rows})),
                 "Variantes: " + " | ".join(variants))

    # 4) Estructura
    for li in ex.t["lists"]:
        if str(li.get("task_count")) in ("0", "None", "") and not li.get("archived"):
            find("empty_list", "low", "list", li["id"], li["name"], li["path"], "Lista sin tareas")
    for fo in ex.t["folders"]:
        if fo["n_lists"] == 0:
            find("empty_folder", "low", "folder", fo["id"], fo["name"], fo["path"], "Carpeta sin listas")
    names = defaultdict(list)
    for li in ex.t["lists"]:
        names[(li["space_id"], norm(li["name"]))].append(li)
    for (_, _), rows in names.items():
        if len(rows) > 1:
            find("duplicate_list_name", "low", "list", "; ".join(str(r["id"]) for r in rows),
                 rows[0]["name"], " | ".join(r["path"] for r in rows),
                 f"{len(rows)} listas con el mismo nombre en el Espacio")

    # 5) Accesos e integraciones
    for m in ex.t["members"]:
        if m["role"] == "guest":
            find("guest_user", "info", "member", m["id"], m["email"], "", "Invitado con acceso al Workspace")
        if not m["last_active"]:
            find("member_never_active", "medium", "member", m["id"], m["email"], "",
                 "Sin registro de actividad (posible licencia sin uso)")
    for w in ex.t["webhooks"]:
        if w.get("health_status") and w["health_status"] != "active":
            find("webhook_unhealthy", "high", "webhook", w["id"], w["endpoint"], "",
                 f"Estado {w['health_status']}, fallos: {w.get('fail_count')}")

    # 6) Quien crea que: resumen por persona y objetos cuyo creador ya no esta en el Workspace
    tables = ["views", "docs", "tags", "user_groups", "webhooks", "goals",
              "task_templates", "list_templates", "folder_templates"]
    per = {}
    for tb in tables:
        for r in ex.t[tb]:
            uid = r.get("creator_id")
            if uid in (None, ""):
                continue
            row = per.setdefault(str(uid), {
                "user_id": uid, "name": r.get("creator_name"), "email": r.get("creator_email"),
                "in_workspace": r.get("creator_in_workspace"), **{t: 0 for t in tables}, "total": 0})
            row[tb] += 1
            row["total"] += 1
    g["creators_summary"] = sorted(per.values(), key=lambda r: -r["total"])
    for row in g["creators_summary"]:
        if row["in_workspace"] is False and not str(row["user_id"]).startswith("-"):
            detail = ", ".join(f"{row[t]} {t}" for t in tables if row[t])
            find("creator_not_in_workspace", "medium", "user", row["user_id"],
                 row["name"] or row["email"] or str(row["user_id"]), "",
                 f"Creo {detail} y ya no es miembro: reasignar responsable")
    return g


# --------------------------------------------------------------------------- #
# Escritura
# --------------------------------------------------------------------------- #
def write_xlsx(path, sheets):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
    except ImportError:
        return False
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        if not rows:
            continue
        ws = wb.create_sheet(name[:31])
        cols = []
        for r in rows:
            for k in r:
                if k not in cols:
                    cols.append(k)
        ws.append(cols)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append([str(cell(r.get(c)))[:32000] if isinstance(cell(r.get(c)), str) else cell(r.get(c))
                       for c in cols])
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    if not wb.sheetnames:
        return False
    wb.save(path)
    return True


def main():
    p = argparse.ArgumentParser(description="Exporta la configuracion de ClickUp para gobernanza de datos.")
    p.add_argument("--token", default=CLICKUP_API_TOKEN,
                   help="Token personal de ClickUp (por defecto: variable CLICKUP_API_TOKEN).")
    p.add_argument("--workspace-id", default=WORKSPACE_ID or None,
                   help="ID del Workspace (por defecto: variable CLICKUP_WORKSPACE_ID).")
    p.add_argument("--space-ids", help="IDs de Espacios separados por coma. Por defecto: todos.")
    p.add_argument("--include-tasks", action="store_true",
                   help="Extrae tareas y calcula el uso real de cada campo personalizado (mas lento).")
    p.add_argument("--include-archived", action="store_true", help="Incluye espacios/carpetas/listas archivadas.")
    p.add_argument("--no-list-members", dest="list_members", action="store_false", default=INCLUDE_LIST_MEMBERS,
                   help="No consultar los miembros de cada lista (ahorra 1 llamada por lista).")
    p.add_argument("--similarity", type=float, default=0.88,
                   help="Umbral 0-1 para considerar dos nombres de campo como parecidos (defecto 0.88).")
    p.add_argument("--max-rpm", type=int, default=90, help="Peticiones por minuto (defecto 90; limite tipico 100).")
    p.add_argument("--out", default=".", help="Carpeta donde crear la exportacion.")
    args = p.parse_args()
    if not args.token or args.token == "TU_TOKEN_PERSONAL_DE_CLICKUP":
        sys.exit("Falta el token. Exporta CLICKUP_API_TOKEN o usa --token.")

    started = datetime.now(timezone.utc)
    client = ClickUpClient(args.token, max_rpm=args.max_rpm)
    ex = Extractor(client, args)
    ex.pick_workspace()
    log(f"Workspace: {ex.team.get('name')} ({ex.tid})")
    ex.workspace_level()
    ex.hierarchy()
    ex.build_field_tables()
    gov = governance(ex, args.similarity)

    out = Path(args.out) / f"clickup_export_{ex.tid}_{started.strftime('%Y%m%d_%H%M%S')}"
    for sub in ("raw", "tables", "governance"):
        (out / sub).mkdir(parents=True, exist_ok=True)
    for name, data in ex.raw.items():
        write_json(out / "raw" / f"{name}.json", data)
    for name, rows in ex.t.items():
        write_csv(out / "tables" / f"{name}.csv", rows)
    for name, rows in gov.items():
        write_csv(out / "governance" / f"{name}.csv", rows)
    sheets = {**{f"gov_{k}": v for k, v in gov.items()}, **{k: v for k, v in ex.t.items() if k != "tasks"}}
    xlsx = write_xlsx(out / "clickup_governance.xlsx", sheets)

    manifest = {
        "workspace_id": ex.tid, "workspace_name": ex.team.get("name"),
        "started_utc": started.isoformat(), "finished_utc": datetime.now(timezone.utc).isoformat(),
        "options": {"space_ids": args.space_ids, "include_tasks": args.include_tasks,
                    "include_archived": args.include_archived, "list_members": args.list_members,
                    "similarity": args.similarity},
        "api_calls": client.calls,
        "row_counts": {k: len(v) for k, v in ex.t.items()},
        "governance_counts": {k: len(v) for k, v in gov.items()},
        "errors": client.errors}
    write_json(out / "manifest.json", manifest)

    log("\nListo. Resumen:")
    for k, v in sorted(manifest["row_counts"].items()):
        log(f"  {k:<26}{v:>7}")
    log(f"  pares de campos duplicados/parecidos: {len(gov['duplicate_custom_fields'])}")
    log(f"  hallazgos de gobernanza: {len(gov['findings'])}")
    if client.errors:
        log(f"  endpoints no disponibles: {len(client.errors)} (detalle en manifest.json)")
    log(f"  Excel consolidado: {'si' if xlsx else 'no (instala openpyxl para generarlo)'}")
    log(f"Carpeta: {out.resolve()}")


if __name__ == "__main__":
    main()
