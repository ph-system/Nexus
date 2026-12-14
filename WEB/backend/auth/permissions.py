import threading
import time

from repositories.users_repo import get_modules_for_user, list_modules


ADMIN_ROLES = {"super_admin", "admin"}
GLOBAL_MODULE = "global"
ADMIN_MODULE = "admin"
SUPER_ADMIN_ROLE = "super_admin"
RRHH_MODULE = "rrhh"
# Modulos que solo abre el super admin.
SOLO_SUPER_ADMIN = {RRHH_MODULE}
CARTERIZADOS_PANEL = "carterizados"
METAS_PANEL = "metas"
# Paneles (con sus modulos) que no abren ni el rol admin ni el acceso global: solo el super admin y quien
# los tenga asignados. Carterizados reemplaza meses completos de datos; Metas cambia los cumplimientos.
SOLO_ASIGNADOS = {CARTERIZADOS_PANEL, METAS_PANEL}

# El arbol de modulos solo cambia con una migracion; se relee cada minuto.
TREE_TTL = 60  # segundos
_tree_cache: tuple[float, list[dict]] | None = None
_tree_lock = threading.Lock()


def module_tree() -> list[dict]:
    """Modulos activos con su panel (parent_code)."""
    global _tree_cache
    with _tree_lock:
        if _tree_cache and time.monotonic() - _tree_cache[0] < TREE_TTL:
            return _tree_cache[1]
        tree = list_modules()
        _tree_cache = (time.monotonic(), tree)
        return tree


def effective_modules(role: str, assigned: list[str], tree: list[dict]) -> set[str]:
    """Modulos que el usuario puede abrir. Unica regla de acceso: la usan la API y el frontend.

    - Administradores: todo.
    - Acceso global: todo menos el Panel Admin, que se asigna aparte.
    - Un panel asignado abre todos sus modulos (parent_code).
    - Panel RRHH: solo super admin, aunque se asigne a otro usuario.
    - Paneles SOLO_ASIGNADOS (Carterizados, Metas): ni el rol admin ni el acceso global los abren; solo asignados.
    """
    todos = {m["code"] for m in tree}
    if role == SUPER_ADMIN_ROLE:
        return todos
    todos -= SOLO_SUPER_ADMIN
    reservados = modulos_solo_asignados(tree)

    access = set(assigned) & todos
    for module in tree:
        if module.get("parent_code") in access:
            access.add(module["code"])

    if role in ADMIN_ROLES:
        return (todos - reservados) | access
    if GLOBAL_MODULE in access:
        return (todos - {ADMIN_MODULE} - reservados) | access
    return access - SOLO_SUPER_ADMIN


def modulos_solo_asignados(tree: list[dict]) -> set[str]:
    """Codigos de los paneles SOLO_ASIGNADOS y de sus modulos."""
    return {m["code"] for m in tree if m["code"] in SOLO_ASIGNADOS or m.get("parent_code") in SOLO_ASIGNADOS}


def user_access(user_id: int, role: str) -> tuple[list[str], list[str]]:
    """(modulos asignados, modulos que puede abrir) del usuario."""
    assigned = [m["code"] for m in get_modules_for_user(user_id)]
    return assigned, sorted(effective_modules(role, assigned, module_tree()))
