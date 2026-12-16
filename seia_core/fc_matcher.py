"""Hybrid matching between input GDB Feature Class names and SEIA standard elements."""
from __future__ import annotations

import json
import os
import re
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Set, Tuple

from .models import InputLayerInfo, LayerStandard, MatchResult
from .standard_loader import SeiaStandardCatalog, strip_accents


# Common version / draft suffixes stripped during name normalization
VERSION_SUFFIX_RE = re.compile(
    r"(?:_|-|\s)+(?:v\d+(?:\.\d+)?|rev\d*|final|std|estandar|clean|limpio|edit|ok|copia|copy)$",
    re.IGNORECASE,
)

# Common Spanish stopwords ignored in token similarity
STOPWORDS = {"de", "del", "la", "las", "el", "los", "y", "en", "para", "por", "con", "o", "a", "al"}

# Common GIS abbreviations expanded before fuzzy comparison
ABBREVIATIONS = {
    "ai": "area influencia",
    "pto": "punto",
    "ptos": "puntos",
    "lin": "linea",
    "pol": "poligono",
    "pyo": "parte obra accion",
    "poa": "parte obra accion",
    "est": "estacion",
    "med": "medicion",
    "veg": "vegetacion",
    "arq": "arqueologico",
    "hidro": "hidrologia",
    "geo": "geologia",
    "geom": "geomorfologia",
    "em": "ecosistema marino",
    "eac": "ecosistema acuatico continental",
    "rca": "rca",
}


def normalize_layer_name(name: str, extra_suffix: str = "") -> str:
    """Normalize a layer or element name for comparison (strip accents, suffix, punctuation)."""
    text = strip_accents(name).lower().strip()
    if extra_suffix:
        suf = strip_accents(extra_suffix).lower().strip()
        if suf and text.endswith(suf):
            text = text[: -len(suf)]
    # Repeatedly strip common trailing version/draft tags (e.g. _v0, _v1_final)
    while True:
        stripped = VERSION_SUFFIX_RE.sub("", text).strip()
        if stripped == text:
            break
        text = stripped
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return text


def _expand_tokens(norm_text: str) -> List[str]:
    tokens: List[str] = []
    for tok in norm_text.split():
        if tok in STOPWORDS:
            continue
        expanded = ABBREVIATIONS.get(tok, tok)
        for part in expanded.split():
            if part not in STOPWORDS:
                tokens.append(part)
    return tokens


def sanitize_gdb_name(text: str, max_len: int = 120) -> str:
    """Convert a Spanish label into a valid ArcGIS File Geodatabase Feature Class name."""
    ascii_text = strip_accents(text)
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", ascii_text).strip("_")
    if not cleaned:
        cleaned = "Capa_SEIA"
    if cleaned[0].isdigit():
        cleaned = f"FC_{cleaned}"
    return cleaned[:max_len]


def build_output_name(
    input_name: str,
    matched_label: str,
    used_names: Set[str],
    rename_to_standard: bool = True,
    complementary_suffix: str = "",
    is_fallback: bool = False,
) -> str:
    """Compute a collision-free output Feature Class name with optional complementary suffix."""
    if rename_to_standard and not is_fallback:
        base = sanitize_gdb_name(matched_label, max_len=100)
    else:
        base = sanitize_gdb_name(input_name, max_len=100)

    suffix = ""
    if complementary_suffix:
        clean_suf = sanitize_gdb_name(complementary_suffix, max_len=20)
        if clean_suf and not base.lower().endswith(f"_{clean_suf.lower()}"):
            suffix = f"_{clean_suf}"

    candidate = f"{base}{suffix}"
    if candidate.lower() not in used_names:
        used_names.add(candidate.lower())
        return candidate

    # Disambiguate collisions (e.g., multiple AI layers) using input name or numeric suffix
    alt_base = sanitize_gdb_name(f"{base}_{input_name}", max_len=100)
    candidate_alt = f"{alt_base}{suffix}"
    if candidate_alt.lower() not in used_names:
        used_names.add(candidate_alt.lower())
        return candidate_alt

    counter = 2
    while True:
        numbered = f"{base}_{counter}{suffix}"
        if numbered.lower() not in used_names:
            used_names.add(numbered.lower())
            return numbered
        counter += 1


def load_equivalences(json_path: Optional[str]) -> Dict[str, str]:
    """Load editable layer equivalences JSON mapping normalized keys to SEIA elements."""
    if not json_path or not os.path.isfile(json_path):
        return {}
    with open(json_path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    raw = data.get("equivalencias", data) if isinstance(data, dict) else {}
    return {
        normalize_layer_name(k): str(v).strip()
        for k, v in raw.items()
        if str(k).strip() and str(v).strip() and not str(k).startswith("_")
    }


def _compute_similarity(norm_input: str, norm_target: str) -> float:
    """Combine sequence ratio and token Jaccard/containment similarity in [0.0, 1.0]."""
    if not norm_input or not norm_target:
        return 0.0
    if norm_input == norm_target:
        return 1.0

    seq = SequenceMatcher(None, norm_input, norm_target).ratio()
    t_in = set(_expand_tokens(norm_input))
    t_tg = set(_expand_tokens(norm_target))
    if not t_in or not t_tg:
        return seq

    inter = len(t_in & t_tg)
    union = len(t_in | t_tg)
    jaccard = inter / union if union else 0.0
    contain = inter / min(len(t_in), len(t_tg))
    # Weighted blend favoring token overlap + containment for abbreviated GIS names
    score = 0.40 * seq + 0.35 * jaccard + 0.25 * contain
    return round(min(score, 0.99), 4)


def match_layer(
    layer: InputLayerInfo,
    catalog: SeiaStandardCatalog,
    equivalences: Dict[str, str],
    manual_overrides: Optional[Dict[str, Tuple[str, str]]] = None,
    min_similarity: float = 0.58,
    review_threshold: float = 0.78,
    complementary_suffix: str = "",
    rename_to_standard: bool = True,
    used_output_names: Optional[Set[str]] = None,
) -> MatchResult:
    """Match a single input Feature Class to the SEIA standard using hybrid rules."""
    if used_output_names is None:
        used_output_names = set()

    norm_raw = normalize_layer_name(layer.name)
    norm_clean = normalize_layer_name(layer.name, extra_suffix=complementary_suffix)

    # 1. Manual override from pre-analysis Excel (keyed by input_name lower)
    if manual_overrides:
        override = manual_overrides.get(layer.name.lower())
        if override:
            target_elem, custom_out = override
            if target_elem in catalog.layers:
                std = catalog.layers[target_elem]
                is_fb = std.is_fallback
                geom_ok = True if is_fb else (std.geometry_type == layer.geometry_type)
                out_name = custom_out.strip() if custom_out and custom_out.strip() else build_output_name(
                    layer.name,
                    target_elem,
                    used_output_names,
                    rename_to_standard=rename_to_standard,
                    complementary_suffix=complementary_suffix,
                    is_fallback=is_fb,
                )
                if custom_out and custom_out.strip():
                    used_output_names.add(out_name.lower())
                return MatchResult(
                    input_name=layer.name,
                    input_dataset=layer.dataset,
                    input_geometry=layer.geometry_type,
                    matched_element=target_elem,
                    match_method="Manual",
                    similarity_score=1.0,
                    status="Confirmado" if geom_ok else "Revisar",
                    geometry_compatible=geom_ok,
                    output_name=out_name,
                    notes="" if geom_ok else f"Geometría distinta: entrada={layer.geometry_type}, estándar={std.geometry_type}",
                )

    # 2. Editable equivalence dictionary
    for candidate_key in (norm_raw, norm_clean):
        if candidate_key in equivalences:
            target_elem = equivalences[candidate_key]
            if target_elem in catalog.layers:
                std = catalog.layers[target_elem]
                # Auto-adjust 'Parte, obra y acciones tipo ...' by geometry if needed
                if "parte, obra" in strip_accents(target_elem).lower() and std.geometry_type != layer.geometry_type:
                    resolved = _resolve_poa_by_geometry(catalog, layer.geometry_type)
                    if resolved:
                        target_elem = resolved
                        std = catalog.layers[target_elem]
                geom_ok = std.is_fallback or (std.geometry_type == layer.geometry_type)
                out_name = build_output_name(
                    layer.name,
                    target_elem,
                    used_output_names,
                    rename_to_standard=rename_to_standard,
                    complementary_suffix=complementary_suffix,
                    is_fallback=std.is_fallback,
                )
                return MatchResult(
                    input_name=layer.name,
                    input_dataset=layer.dataset,
                    input_geometry=layer.geometry_type,
                    matched_element=target_elem,
                    match_method="Equivalencia",
                    similarity_score=1.0,
                    status="Auto" if geom_ok else "Revisar",
                    geometry_compatible=geom_ok,
                    output_name=out_name,
                    notes="" if geom_ok else f"Geometría distinta: entrada={layer.geometry_type}, estándar={std.geometry_type}",
                )

    # 3. Exact normalized match against element names or built-in aliases (e.g. AI sub-types)
    for elem_name, std in catalog.layers.items():
        if std.is_fallback:
            continue
        norm_elem = normalize_layer_name(elem_name)
        if norm_clean == norm_elem or norm_raw == norm_elem:
            geom_ok = std.geometry_type == layer.geometry_type
            out_name = build_output_name(
                layer.name,
                elem_name,
                used_output_names,
                rename_to_standard=rename_to_standard,
                complementary_suffix=complementary_suffix,
            )
            return MatchResult(
                input_name=layer.name,
                input_dataset=layer.dataset,
                input_geometry=layer.geometry_type,
                matched_element=elem_name,
                match_method="Exacto",
                similarity_score=1.0,
                status="Auto" if geom_ok else "Revisar",
                geometry_compatible=geom_ok,
                output_name=out_name,
                notes="" if geom_ok else f"Geometría distinta: entrada={layer.geometry_type}, estándar={std.geometry_type}",
            )

    for alias_name, target_elem in catalog.alias_to_element.items():
        norm_alias = normalize_layer_name(alias_name)
        if norm_clean == norm_alias or norm_raw == norm_alias:
            std = catalog.layers[target_elem]
            geom_ok = std.geometry_type == layer.geometry_type
            out_name = build_output_name(
                layer.name,
                alias_name,
                used_output_names,
                rename_to_standard=rename_to_standard,
                complementary_suffix=complementary_suffix,
            )
            return MatchResult(
                input_name=layer.name,
                input_dataset=layer.dataset,
                input_geometry=layer.geometry_type,
                matched_element=target_elem,
                match_method="Alias",
                similarity_score=0.98,
                status="Auto" if geom_ok else "Revisar",
                geometry_compatible=geom_ok,
                output_name=out_name,
                notes=f"Emparejado vía alias oficial '{alias_name}'",
            )

    # 4. Fuzzy matching (preferring matching geometry)
    best_score = 0.0
    best_elem = ""
    best_label = ""
    best_geom_ok = False

    candidates: List[Tuple[str, str, LayerStandard]] = []
    for elem_name, std in catalog.layers.items():
        if not std.is_fallback:
            candidates.append((elem_name, elem_name, std))
    for alias_name, target_elem in catalog.alias_to_element.items():
        candidates.append((alias_name, target_elem, catalog.layers[target_elem]))

    for label, target_elem, std in candidates:
        geom_ok = std.geometry_type == layer.geometry_type
        raw_score = _compute_similarity(norm_clean, normalize_layer_name(label))
        # Penalize incompatible geometry so compatible geometry always wins close ties
        effective_score = raw_score if geom_ok else raw_score * 0.75
        if effective_score > best_score:
            best_score = effective_score
            best_elem = target_elem
            best_label = label
            best_geom_ok = geom_ok

    if best_score >= min_similarity and best_elem:
        status = "Auto" if (best_score >= review_threshold and best_geom_ok) else "Revisar"
        notes = "" if best_geom_ok else f"Sugerencia con geometría distinta ({catalog.layers[best_elem].geometry_type})"
        if best_label != best_elem:
            notes = (notes + "; " if notes else "") + f"Similitud con alias '{best_label}'"
        out_name = build_output_name(
            layer.name,
            best_label,
            used_output_names,
            rename_to_standard=rename_to_standard,
            complementary_suffix=complementary_suffix,
        )
        return MatchResult(
            input_name=layer.name,
            input_dataset=layer.dataset,
            input_geometry=layer.geometry_type,
            matched_element=best_elem,
            match_method="Similitud",
            similarity_score=round(best_score, 4),
            status=status,
            geometry_compatible=best_geom_ok,
            output_name=out_name,
            notes=notes,
        )

    # 5. Fallback to 'Otras capas'
    fb_name = catalog.fallback_element_name
    out_name = build_output_name(
        layer.name,
        layer.name,
        used_output_names,
        rename_to_standard=False,
        complementary_suffix=complementary_suffix,
        is_fallback=True,
    )
    return MatchResult(
        input_name=layer.name,
        input_dataset=layer.dataset,
        input_geometry=layer.geometry_type,
        matched_element=fb_name,
        match_method="Fallback_Otros",
        similarity_score=round(best_score, 4),
        status="No_Mapeado_Otros",
        geometry_compatible=True,
        output_name=out_name,
        notes=(
            f"Nombre no encontrado en diccionario (mejor similitud={best_score:.2f} con '{best_label or '-'}'). "
            f"Se aplica esquema mínimo 'Otras capas' + campos adicionales."
        ),
    )


def _resolve_poa_by_geometry(catalog: SeiaStandardCatalog, geometry_type: str) -> Optional[str]:
    for elem_name, std in catalog.layers.items():
        if "parte, obra" in strip_accents(elem_name).lower() and std.geometry_type == geometry_type:
            return elem_name
    return None
