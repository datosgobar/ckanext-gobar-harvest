# -*- coding: utf-8 -*-
"""
Reglas de ciclo de vida compartidas por los harvesters de datos.gob.ar.

dataset_modified, dataset_status y el last_modified de los recursos los
calcula el plugin dgobar_data_lifecycle (ckanext-scheming-gobar) desde un cron.
Los harvesters:

- ignoran dataset_modified y el last_modified de las distribuciones de la fuente;
- ignoran dataset_status, salvo que el nodo marque "sin mantenimiento"
  (Withdrawn, o "discontinuad" en el título), que se respeta siempre;
- en un dataset nuevo dejan dataset_status en "sin determinar";
- en un dataset existente preservan los valores de nuestro CKAN;
- si la fuente sacó la marca de sin mantenimiento, el status vuelve a
  "sin determinar" para que el cron lo recalcule.
"""
import json
import logging

from ckan import model
from ckan.plugins import toolkit

from ckanext.harvest.model import HarvestObject

log = logging.getLogger(__name__)

STATUS_SIN_MANTENIMIENTO = "http://purl.org/adms/status/Withdrawn"
STATUS_SIN_DETERMINAR = "sin_determinar"

_WITHDRAWN_VALUES = {
    STATUS_SIN_MANTENIMIENTO.lower(),
    "withdrawn",
    "sin mantenimiento",
}


def is_source_withdrawn(data):
    """True si el nodo marcó el dataset como sin mantenimiento en su fuente."""
    if not data:
        return False
    status = str(data.get("dataset_status") or "").strip().lower()
    if status in _WITHDRAWN_VALUES:
        return True
    return "discontinuad" in str(data.get("title") or "").lower()


def _previous_source_content(harvest_object):
    """Contenido (dict) del HarvestObject vigente anterior para el mismo guid."""
    if harvest_object is None:
        return None
    prev = (
        model.Session.query(HarvestObject)
        .filter(
            HarvestObject.guid == harvest_object.guid,
            HarvestObject.harvest_source_id == harvest_object.harvest_source_id,
            HarvestObject.current == True,  # noqa: E712
            HarvestObject.id != harvest_object.id,
        )
        .first()
    )
    if not prev or not prev.content:
        return None
    try:
        return json.loads(prev.content)
    except ValueError:
        return None


def _existing_package(pkg_id):
    pkg = model.Package.get(pkg_id) if pkg_id else None
    if not pkg or pkg.state == "deleted":
        return None
    return toolkit.get_action("package_show")(
        {"ignore_auth": True, "use_cache": False}, {"id": pkg_id}
    )


def apply_lifecycle_fields(package_dict, harvest_object):
    """
    Ajusta dataset_modified, dataset_status y last_modified de recursos en el
    package_dict según las reglas del módulo. Requiere package_dict['id'] ya
    resuelto (UUID5) y los recursos con su id final.
    """
    source_withdrawn = is_source_withdrawn(package_dict)
    existing = _existing_package(package_dict.get("id"))

    # dataset_modified: nunca de la fuente
    package_dict.pop("dataset_modified", None)
    if existing and existing.get("dataset_modified"):
        package_dict["dataset_modified"] = existing["dataset_modified"]

    # dataset_status
    if source_withdrawn:
        status = STATUS_SIN_MANTENIMIENTO
    elif existing is None:
        status = STATUS_SIN_DETERMINAR
    elif is_source_withdrawn(_previous_source_content(harvest_object)):
        # el nodo sacó la marca: que lo recalcule el cron
        status = STATUS_SIN_DETERMINAR
    else:
        status = existing.get("dataset_status") or STATUS_SIN_DETERMINAR
    package_dict["dataset_status"] = status

    # last_modified de recursos: nunca de la fuente; se preserva el nuestro
    existing_res = (existing or {}).get("resources", [])
    by_id = {r["id"]: r for r in existing_res if r.get("id")}
    by_url = {r["url"]: r for r in existing_res if r.get("url")}
    for res in package_dict.get("resources", []):
        res.pop("last_modified", None)
        match = by_id.get(res.get("id")) or by_url.get(res.get("url"))
        if match and match.get("last_modified"):
            res["last_modified"] = match["last_modified"]

    return package_dict
