"""Move overlapping cross-section callouts and add bent leaders in ORD."""

from collections import Counter
from decimal import Decimal
from math import hypot, isfinite
import re

import MSPyBentley
import MSPyBentleyGeom
import MSPyECObjects
from MSPyBentleyGeom import DPoint3d, DPoint3dArray, DRange3d, DVec3d, Transform
from MSPyDgnPlatform import (
    ChildElemIter, DgnModel, DgnModelType, EditElementHandle, ElementPropertiesGetter, ElementPropertiesSetter,
    COLOR_BYLEVEL, STYLE_BYLEVEL, WEIGHT_BYLEVEL, ICurvePathQuery,
    LineStringHandler, MSElementTypes, TransformInfo, XAttributeHandle, XAttributeHandlerId,
    eMISSING_HANDLER_PERMISSION_Transform,
)
from MSPyMstnPlatform import ISessionMgr, MessageCenter, PyCadInputQueue

DEFAULT_ANNOTATION_LEVEL = "XS_P_FINISHED_GRADE_ELEV_TX"
DEFAULT_VERTICAL_RISE = 2.0
DEFAULT_DUPLICATE_DISTANCE = 0.01
DEFAULT_VALUE_TOLERANCE = 0.01
CALLOUT_GAP_METERS = 0.06096  # 0.2 ft nominal text clearance.
LEADER_TIP_TOLERANCE_METERS = 0.3048
LEADER_ROOT_TOLERANCE_METERS = 0.003048
GENERATED_LEADER_HANDLER = (0x6CA5, 0x73E1)
GENERATED_LEADER_ATTRIBUTE = 0x5B67D211
GENERATED_LEADER_MARKER = b"colewinstead/OpenRoads_vba/AnnotationLeaders/generated/v1"
NUMBER = re.compile(r"([+-]?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+))")

TEXT_TYPES = (MSElementTypes.eTEXT_ELM, MSElementTypes.eTEXT_NODE_ELM)
CELL_TYPES = (MSElementTypes.eCELL_HEADER_ELM, MSElementTypes.eSHARED_CELL_ELM)


def text_parts(element, depth=0):
    if element.GetElementType() in TEXT_TYPES:
        yield element
    elif element.GetElementType() in CELL_TYPES:
        if depth >= 32:
            raise ValueError("Cell nesting exceeds the scan limit.")
        child = ChildElemIter(element)
        for _ in range(10000):
            if not child.IsValid():
                return
            yield from text_parts(child, depth + 1)
            # ToNext returns a new iterator. The current iterator is unchanged.
            child = child.ToNext()
        raise ValueError("Cell child scan exceeds the scan limit.")


def callout_bounds(element, level_id, identity):
    boxes = []
    matches_level = False
    for part in text_parts(element):
        matches_level |= ElementPropertiesGetter(part).GetLevel() == level_id
        rect = DRange3d()
        display = part.DisplayHandler
        if display is not None and display.CalcElementRange(part, rect, identity) == 0:
            boxes.append((rect.low.x, rect.low.y, rect.high.x, rect.high.y))
    if not matches_level or not boxes:
        return matches_level, None
    return True, (min(box[0] for box in boxes), min(box[1] for box in boxes),
                  max(box[2] for box in boxes), max(box[3] for box in boxes))


def overlaps(first, second, gap=0):
    return (first[0] < second[2] + gap and first[2] > second[0] - gap
            and first[1] < second[3] + gap and first[3] > second[1] - gap)


def signatures_match(first, second, tolerance):
    if len(first) != len(second):
        return False
    for first_part, second_part in zip(first, second):
        if len(first_part) != len(second_part):
            return False
        for first_text, second_text in zip(first_part, second_part):
            first_tokens, second_tokens = NUMBER.split(first_text), NUMBER.split(second_text)
            if first_tokens[::2] != second_tokens[::2]:
                return False
            if any(abs(Decimal(a) - Decimal(b)) > tolerance
                   for a, b in zip(first_tokens[1::2], second_tokens[1::2])):
                return False
    return True


def find_duplicates(labels, signatures, anchors, tolerance, value_tolerance):
    # Compare to retained callouts only. A chain of nearby points cannot
    # turn into a duplicate of a distant callout.
    retained = []
    duplicates = []
    for key in sorted(signatures, key=lambda key: (not labels[key][1], key)):
        x, y = anchors[key]
        if not labels[key][1] and any(
            overlaps(labels[key][0], labels[other][0])
            and hypot(x - anchors[other][0], y - anchors[other][1]) <= tolerance
            and signatures_match(signatures[key], signatures[other], value_tolerance)
            for other in retained
        ):
            duplicates.append(key)
        else:
            retained.append(key)
    return duplicates


def plan_moves(labels, gap, origins):
    # Separate independent vertical bands. Within a band, preserve the
    # source points' left-to-right order, even when the text already crosses.
    bands = []
    for key in sorted(labels, key=lambda key: labels[key][0][1]):
        box, _ = labels[key]
        if not bands or box[1] >= bands[-1][0]:
            bands.append((box[3], [key]))
        else:
            top, keys = bands[-1]
            keys.append(key)
            bands[-1] = (max(top, box[3]), keys)

    moves = []
    unresolved = 0
    for _, keys in bands:
        order = sorted(keys, key=lambda key: (
            origins[key][0] if key in origins else (labels[key][0][0] + labels[key][0][2]) / 2,
            key,
        ))
        constraints = []
        for position, left in enumerate(order):
            a = labels[left][0]
            for right in order[position + 1:]:
                b = labels[right][0]
                if a[1] < b[3] and b[1] < a[3]:
                    constraints.append((left, right, a[2] + gap - b[0]))
        if not any(required > 0 for _, _, required in constraints):
            continue
        shifts = pack_band(order, labels, constraints)
        if shifts is None:
            unresolved += sum(required > 0 for _, _, required in constraints)
            continue
        for key, dx in shifts.items():
            if abs(dx) > 0.001:
                box = labels[key][0]
                moves.append((key, dx, (box[0] + dx, box[1], box[2] + dx, box[3])))
    return moves, unresolved


def pack_band(order, labels, constraints):
    # Project onto the pairwise clearance constraints, retaining the
    # correction for each pair to minimize total squared displacement.
    shifts = dict.fromkeys(order, 0.0)
    movable = {key: int(not labels[key][1]) for key in order}
    corrections = [0.0] * len(constraints)
    for _ in range(600):
        largest_step = 0.0
        for i, (left, right, required) in enumerate(constraints):
            weight = movable[left] + movable[right]
            shortage = required - (shifts[right] - shifts[left])
            if weight == 0:
                if shortage > 0.001:
                    return None
                continue
            correction = max(0.0, corrections[i] + shortage / weight)
            step = correction - corrections[i]
            corrections[i] = correction
            shifts[left] -= step * movable[left]
            shifts[right] += step * movable[right]
            largest_step = max(largest_step, abs(step))
        if largest_step < 0.0001:
            break

    # Leave this band alone if locked labels or numerical nonconvergence
    # make the proposed layout violate the requested clearance.
    if any(shifts[right] - shifts[left] < required - 0.001
           for left, right, required in constraints):
        return None
    return shifts


def callout_origin(element):
    display = element.DisplayHandler
    if display is None:
        return None
    origin = DPoint3d()
    display.GetSnapOrigin(element, origin)
    return origin


def read_callout_text(element, options, part_vector_type):
    query = element.ITextQuery
    if query is None:
        return None
    ids = part_vector_type()
    query.GetTextPartIds(element, options, ids)
    values = []
    for part_id in ids:
        block = query.GetTextPart(element, part_id)
        if block is None:
            return None
        value = " ".join(str(block.ToString()).split())
        if not value:
            return None
        values.append(value)
    return tuple(values) or None


def leader_vertices(x, y, box, rise):
    return (x, y), (x, y + rise), ((box[0] + box[2]) / 2, box[1])


def old_leader_matches(points, box, tolerance):
    for path in (points, points[::-1]):
        start, tip = path[0], path[-1]
        elbow = path[1] if len(path) == 3 else tip
        if (elbow[1] > start[1] and abs(elbow[0] - start[0]) <= tolerance
                and start[1] < box[1] - tolerance
                and box[0] - tolerance <= tip[0] <= box[2] + tolerance
                and abs(tip[1] - box[1]) <= tolerance):
            return start
    return None


def same_leader_root(first, second, tolerance):
    return hypot(first[0] - second[0], first[1] - second[1]) <= tolerance


def plotted_point_matches(signature, x, y, units_per_master):
    # ORD point callouts show elevation and offset rounded separately.
    # Only accept two purely numeric fields. Use their displayed precision,
    # independently of the duplicate-deletion tolerance in the dialog.
    fields = [field for part in signature for text in part for field in text.replace("−", "-").split()]
    if len(fields) != 2 or any(NUMBER.fullmatch(field) is None for field in fields):
        return False
    values = [Decimal(field) for field in fields]
    tolerances = [Decimal(5).scaleb(value.as_tuple().exponent - 1) for value in values]
    # Whole numbers are valid but too coarsely rounded to identify a point.
    if any(tolerance > Decimal("0.05") for tolerance in tolerances):
        return False
    coordinates = [Decimal(str(coord / units_per_master)) for coord in (x, y)]
    return any(all(abs(coord - values[index]) <= tolerances[index]
                   for coord, index in zip(coordinates, indices))
               for indices in ((1, 0), (0, 1)))


def overdrawn_stem(old_start, old_tip, new_start, elbow, tolerance):
    # The old leader continues vertically through the elbow where its
    # replacement turns. Verify the shared stem, not just an intersection.
    rise = elbow[1] - new_start[1]
    if rise <= 4 * tolerance:
        return False
    if abs(new_start[0] - elbow[0]) > tolerance or abs(new_start[2] - old_start[2]) > tolerance:
        return False
    if max(abs(old_start[0] - new_start[0]), abs(old_tip[0] - new_start[0])) > tolerance:
        return False
    if abs(old_start[1] - new_start[1]) > max(2 * tolerance, 0.1 * rise):
        return False
    shared = min(old_tip[1], elbow[1]) - max(old_start[1], new_start[1])
    return shared >= 0.85 * rise and old_tip[1] > elbow[1] + tolerance


def match_leaders(paths, labels, origins, editable, tip_tolerance, root_tolerance, components,
                  leader_only, signatures, units_per_master, confirmed_bends=None):
    candidates = {}
    point_matches = {}
    straight = {}
    bent = {}
    bends_by_geometry = dict(confirmed_bends or {})
    for element_id, points in paths.items():
        owners = [(key, start) for key, (box, _) in labels.items()
                  if (start := old_leader_matches(points, box, tip_tolerance)) is not None]
        if len(points) == 2:
            start, tip = sorted(points, key=lambda point: point[1])
            parent = components[element_id][0] if element_id in components else None
            rise = tip[1] - start[1]
            tilt = root_tolerance
            if parent in labels:
                tilt = max(tilt, min(5 * root_tolerance, rise * 0.02))
            if rise <= 0 or abs(start[0] - tip[0]) > tilt:
                continue
            if parent in labels:
                box = labels[parent][0]
                # A line inside the callout has stronger ownership evidence
                # than overlapping text ranges in a tightly packed row.
                near_foot = (start[1] < box[1] - root_tolerance
                             and tip[1] <= box[1] + tip_tolerance
                             and abs(tip[1] - box[1]) <= tip_tolerance
                             and box[0] - tip_tolerance <= tip[0] <= box[2] + tip_tolerance)
                owners = [(parent, start)] if near_foot else []
            else:
                by_root = [owner for owner in owners if owner[0] in origins
                           and same_leader_root(start, origins[owner[0]], root_tolerance)]
                if len(by_root) == 1:
                    owners = by_root
            straight[element_id] = (start, tip, {key for key, _ in owners})
        elif len(points) == 3:
            centered = []
            for key, start in owners:
                tip = points[-1] if points[0] == start else points[0]
                box = labels[key][0]
                if hypot(tip[0] - (box[0] + box[2]) / 2, tip[1] - box[1]) <= root_tolerance:
                    centered.append((key, start))
            if centered:
                owners = centered
            if len(centered) == 1:
                bent[element_id] = centered[0]
            # Previously drawn leaders can end on the corner or have a
            # slightly different text range. Confirm a unique nearby callout.
            foot_tolerance = max(root_tolerance, min(tip_tolerance, units_per_master * 0.1))
            oriented = []
            for path in (points, points[::-1]):
                root, elbow, end = path
                if (elbow[1] <= root[1] or abs(root[0] - elbow[0]) > root_tolerance
                        or abs(end[0] - elbow[0]) <= root_tolerance):
                    continue
                possible = centered or [
                    (key, root) for key, (box, _) in labels.items()
                    if box[0] - foot_tolerance <= end[0] <= box[2] + foot_tolerance
                    and abs(end[1] - box[1]) <= foot_tolerance
                    and root[1] < box[1] - foot_tolerance
                ]
                if len(possible) == 1 and possible[0][1] == root:
                    oriented.append((possible[0][0], root, elbow))
            if len(oriented) == 1:
                bends_by_geometry[element_id] = oriented[0]
        if len(owners) == 1:
            key, start = owners[0]
            candidates.setdefault(key, []).append((element_id, start))

    cleanup = set()
    retained_bends = {}
    for line_id, (start, tip, owners) in straight.items():
        parent = components[line_id][0] if line_id in components else None
        # Where the cell itself establishes ownership, its centered bent
        # replacement can identify the old vertical even if their stems
        # aren't coincident. Standalone lines still require a shared root.
        cell_replacements = [
            (bend_id, key, root) for bend_id, (key, root) in bent.items()
            if parent == key
            and start[1] < labels[key][0][1] - root_tolerance
            and tip[1] <= labels[key][0][1] + tip_tolerance
            and (abs(root[1] - start[1]) <= tip_tolerance
                 or (abs(root[0] - start[0]) <= root_tolerance
                     and start[1] - tip_tolerance <= root[1] < tip[1]))
        ]
        replacements = cell_replacements or [
            (bend_id, key, root) for bend_id, (key, root) in bent.items()
            if same_leader_root(start, root, root_tolerance)
            and (not owners or owners == {key})
            and (parent not in labels or parent == key)
        ]
        numeric_owner = None
        if line_id in leader_only and not cell_replacements:
            # Use a unique printed point before a bend exists, too. The move
            # will start the replacement at the actual old leader's origin.
            point_owners = [key for key, signature in signatures.items()
                            if key in labels and plotted_point_matches(signature, start[0], start[1], units_per_master)]
            if len(point_owners) == 1:
                key = point_owners[0]
                if start[1] < labels[key][0][1] - root_tolerance:
                    numeric_owner = key
                    point_matches.setdefault(key, []).append((line_id, start))
                    numeric_bends = [(bend_id, owner, root) for bend_id, (owner, root) in bent.items()
                                     if owner == key]
                    if len(numeric_bends) == 1:
                        replacements = numeric_bends
                    elif len(numeric_bends) > 1:
                        continue
        overlay_owner = None
        if line_id in leader_only:
            overlays = [
                (bend_id, key, root) for bend_id, (key, root, elbow) in bends_by_geometry.items()
                if overdrawn_stem(start, tip, root, elbow, 2 * root_tolerance)
            ]
            if len(overlays) == 1:
                replacements = overlays
                overlay_owner = overlays[0][1]
            elif len(overlays) > 1:
                continue
        if len(replacements) != 1:
            continue
        bend_id, key, root = replacements[0]
        if labels[key][1]:
            continue
        if key in editable:
            # The old bend is the best source for the next leader's origin.
            # Its embedded predecessor can be removed after moving the cell.
            # Leave separate cells alone in this case to avoid claiming a
            # standalone competitor that's about to be edited.
            if parent != key and numeric_owner != key and overlay_owner != key:
                continue
            retained_bends[key] = (bend_id, root)
        cleanup.add(line_id)

    matched = {}
    for key in candidates.keys() | point_matches.keys() | retained_bends.keys():
        if key in retained_bends:
            matched[key] = retained_bends[key]
            continue
        options = [match for match in candidates.get(key, ()) if match[0] not in cleanup]
        owned = [match for match in options
                 if match[0] in components and components[match[0]][0] == key]
        printed = [match for match in point_matches.get(key, ()) if match[0] not in cleanup]
        preferred = owned or printed or options
        if len(preferred) == 1:
            matched[key] = preferred[0]
    return matched, sorted(cleanup, key=lambda key: (isinstance(key, tuple), key))


def leader_path(line, kind):
    if ElementPropertiesGetter.GetLocked(line):
        return None
    curve = ICurvePathQuery.ElementToCurveVector(line)
    if curve is None:
        return None

    def coords(point):
        return point.x, point.y, point.z

    if kind == MSElementTypes.eLINE_STRING_ELM:
        if len(curve) == 1:
            vertices = curve[0].GetLineString()
            if vertices is not None and len(vertices) == 3:
                return tuple(map(coords, vertices))
        elif len(curve) == 2:
            # ORD may decompose a two-leg line string into two primitives.
            a, elbow_in, elbow_out, b = (DPoint3d() for _ in range(4))
            if (curve[0].GetStartEnd(a, elbow_in) and curve[1].GetStartEnd(elbow_out, b)
                    and coords(elbow_in) == coords(elbow_out)):
                return tuple(map(coords, (a, elbow_in, b)))
        return None
    if len(curve) != 1:
        return None
    start, end = DPoint3d(), DPoint3d()
    if not curve.GetStartEnd(start, end):
        return None
    return coords(start), coords(end)


def find_old_leaders(model_ref, model, labels, origins, editable, level_ids,
                     tip_tolerance, root_tolerance, signatures, units_per_master, confirmed_bends=None):
    paths = {}
    components = {}
    leader_only = set()
    line_types = (MSElementTypes.eLINE_ELM, MSElementTypes.eLINE_STRING_ELM)
    for ref in model.GetGraphicElements() or ():
        kind = ref.GetElementType()
        if kind in line_types and ref.GetLevel() in level_ids:
            line = EditElementHandle(ref, model_ref)
            path = leader_path(line, kind)
            if path:
                paths[line.GetElementId()] = path
        elif kind == MSElementTypes.eCELL_HEADER_ELM:
            cell = EditElementHandle(ref, model_ref)
            if ElementPropertiesGetter.GetLocked(cell):
                continue
            parent_id = cell.GetElementId()
            child = ChildElemIter(cell)
            for ordinal in range(10000):
                if not child.IsValid():
                    if ordinal == 1 and (parent_id, 0) in components:
                        leader_only.add((parent_id, 0))
                    break
                if (child.GetElementType() == MSElementTypes.eLINE_ELM
                        and ElementPropertiesGetter(child).GetLevel() in level_ids):
                    path = leader_path(child, MSElementTypes.eLINE_ELM)
                    if path:
                        # Child IDs can be absent or reused. Use the parent
                        # and child position as the key until the parent is written.
                        key = (parent_id, ordinal)
                        paths[key] = path
                        components[key] = key
                child = child.ToNext()
    return match_leaders(paths, labels, origins, editable, tip_tolerance, root_tolerance, components,
                         leader_only, signatures, units_per_master, confirmed_bends)


def remove_line_component(cell, ordinal, model_ref, *, allow_empty=False):
    parent_descr = cell.GetElementDescr()
    if parent_descr is None:
        raise RuntimeError("ORD did not expose an editable annotation cell descriptor.")
    component = parent_descr.h.firstElem
    for _ in range(ordinal):
        if component is None:
            break
        component = component.h.next
    if component is None or component.el.ehdr.type != int(MSElementTypes.eLINE_ELM):
        raise RuntimeError("The matched leader component changed since the scan.")
    if ordinal == 0 and component.h.next is None:
        if allow_empty:
            # This parent contains only the original leader.
            if cell.DeleteFromModel() != 0:
                raise RuntimeError("ORD could not remove the leader-only annotation cell.")
            return False
        raise RuntimeError("Removing this leader would leave its annotation cell empty.")
    component.RemoveElement()
    parent_descr.Validate(model_ref, True)
    return True


def remove_old_leader(model_ref, key):
    if isinstance(key, tuple):
        parent_id, ordinal = key
        cell = EditElementHandle(parent_id, model_ref)
        old_ref = cell.GetElementRef()
        if remove_line_component(cell, ordinal, model_ref, allow_empty=True):
            if cell.ReplaceInModel(old_ref) != 0:
                raise RuntimeError(f"Could not save annotation cell {parent_id} after removing its leader.")
    elif EditElementHandle(key, model_ref).DeleteFromModel() != 0:
        raise RuntimeError(f"Could not delete old leader {key}.")


def set_by_level_symbology(properties):
    # Bentley exports these UInt32 sentinels as signed Python constants.
    properties.SetColor(COLOR_BYLEVEL & 0xFFFFFFFF)
    properties.SetWeight(WEIGHT_BYLEVEL & 0xFFFFFFFF)
    try:
        properties.SetLinestyle(STYLE_BYLEVEL, None)
    except TypeError:
        unsigned_style = STYLE_BYLEVEL & 0xFFFFFFFF
        if unsigned_style == STYLE_BYLEVEL:
            raise
        properties.SetLinestyle(unsigned_style, None)


def is_generated_leader(ref):
    if ref is None or ref.GetElementType() != MSElementTypes.eLINE_STRING_ELM:
        return False
    handler = XAttributeHandlerId(*GENERATED_LEADER_HANDLER)
    attribute = XAttributeHandle(ref, handler, GENERATED_LEADER_ATTRIBUTE)
    return attribute.IsValid() and attribute.GetData() == GENERATED_LEADER_MARKER


def add_move_with_leader(model_ref, element_id, dx, box, leader_level, rise, old_leader=None):
    element = EditElementHandle(element_id, model_ref)
    old_ref = element.GetElementRef()
    start = DPoint3d(*old_leader[1]) if old_leader else callout_origin(element)
    if start is None:
        raise RuntimeError(f"Element {element_id} has no display handler for its leader origin.")
    points = DPoint3dArray()
    for x, y in leader_vertices(start.x, start.y, box, rise):
        points.append(DPoint3d(x, y, start.z))

    transform = Transform()
    transform.InitFrom(DVec3d(dx, 0, 0))
    handler = element.GetHandler(eMISSING_HANDLER_PERMISSION_Transform)
    if handler.ApplyTransform(element, TransformInfo(transform)) != 0:
        raise RuntimeError(f"Could not move element {element_id}.")

    old_key = old_leader[0] if old_leader else None
    embedded_here = isinstance(old_key, tuple) and old_key[0] == element_id
    if embedded_here:
        # Change the parent descriptor in memory. Persist it only after
        # the replacement leader has been successfully created.
        remove_line_component(element, old_key[1], model_ref)

    leader = EditElementHandle()
    if LineStringHandler.CreateLineStringElement(leader, None, points, False, model_ref) != 0:
        raise RuntimeError(f"Could not create leader for element {element_id}.")
    properties = ElementPropertiesSetter()
    properties.SetLevel(leader_level)
    set_by_level_symbology(properties)
    properties.Apply(leader)
    if ElementPropertiesGetter(leader).GetLevel() != leader_level:
        raise RuntimeError(f"Could not set the leader level for element {element_id}.")
    handler_id = XAttributeHandlerId(*GENERATED_LEADER_HANDLER)
    if leader.ScheduleWriteXAttribute(handler_id, GENERATED_LEADER_ATTRIBUTE, GENERATED_LEADER_MARKER) != 0:
        raise RuntimeError(f"Could not mark the generated leader for element {element_id}.")
    if leader.AddToModel() != 0:
        raise RuntimeError(f"Could not add leader for element {element_id}.")
    try:
        stored_leader = EditElementHandle(leader.GetElementId(), model_ref)
        if not is_generated_leader(stored_leader.GetElementRef()):
            raise RuntimeError(f"ORD did not save the generated-leader marker for element {element_id}.")
        if ElementPropertiesGetter(stored_leader).GetLevel() != leader_level:
            raise RuntimeError(f"ORD saved the new leader for {element_id} on the wrong level.")
        if element.ReplaceInModel(old_ref) != 0:
            raise RuntimeError(f"Could not write moved element {element_id}.")
    except Exception:
        if leader.DeleteFromModel() != 0:
            raise RuntimeError(f"Move failed and its leader could not be removed for {element_id}.")
        raise
    if old_key is not None and not embedded_here:
        remove_old_leader(model_ref, old_key)
    # Return the saved leader ID and its exact authored stem. This run
    # already knows which annotation owns it, even if the curve reader
    # cannot reconstruct the stored line string on this ORD build.
    root = (start.x, start.y, start.z)
    elbow = (start.x, start.y + rise, start.z)
    return leader.GetElementId(), (element_id, root, elbow)


def run_model(model_ref, model, annotation_level, leader_level, rise_master_units, *,
              preview, duplicate_distance=None, value_tolerance=0, old_leader_level=""):
    if model_ref.Is3d():
        raise RuntimeError("Annotation cleanup requires a 2D model.")
    dgn_file = model.GetDgnFile()
    if not preview and dgn_file.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    cache = dgn_file.GetLevelCache()
    annotation = cache.GetLevelByName(annotation_level)
    leader = cache.GetLevelByName(leader_level or annotation_level)
    if not annotation.IsValid() or not leader.IsValid():
        raise RuntimeError("The annotation and leader levels must exist in the active DGN.")

    leader_levels = {annotation.GetLevelId(), leader.GetLevelId()}
    if old_leader_level:
        source_level = cache.GetLevelByName(old_leader_level)
        if not source_level.IsValid():
            raise RuntimeError("The old leader level must exist in the active DGN.")
        leader_levels.add(source_level.GetLevelId())

    info = model.GetModelInfo()
    _, uor_per_master = info.StorageUnit.ConvertDistanceFrom(info.UorPerStorage, info.MasterUnit)
    rise = rise_master_units * uor_per_master
    if not isfinite(rise) or rise <= 0:
        raise RuntimeError("The vertical leader length must be positive.")

    identity = Transform()
    identity.InitIdentity()
    labels, signatures, anchors = {}, {}, {}
    skipped = 0
    from MSPyDgnPlatform import ITextQueryOptions, TextPartIdVector

    options = ITextQueryOptions()

    def read_signature(part):
        # If ORD cannot expose the text, leave it out of numeric matching.
        try:
            return read_callout_text(part, options, TextPartIdVector)
        except (AttributeError, TypeError, RuntimeError):
            return None

    for ref in model.GetGraphicElements() or ():
        if ref.GetElementType() not in TEXT_TYPES + CELL_TYPES:
            continue
        element = EditElementHandle(ref, model_ref)
        try:
            matches_level, box = callout_bounds(element, annotation.GetLevelId(), identity)
        except ValueError:
            skipped += 1
            continue
        if not matches_level:
            continue
        if box is None or box[2] <= box[0] or box[3] <= box[1]:
            skipped += 1
            continue
        key = element.GetElementId()
        labels[key] = (box, ElementPropertiesGetter.GetLocked(element))
        anchor = callout_origin(element)
        if anchor is not None and isfinite(anchor.x) and isfinite(anchor.y):
            anchors[key] = (anchor.x, anchor.y)
        try:
            signature = tuple(read_signature(part) for part in text_parts(element))
        except ValueError:
            continue
        if signature and all(signature):
            signatures[key] = signature

    duplicates = []
    if duplicate_distance is not None:
        duplicates = find_duplicates(labels, {key: text for key, text in signatures.items() if key in anchors}, anchors,
                                     duplicate_distance * uor_per_master,
                                     Decimal(str(value_tolerance)))
    removed_ids = set(duplicates)
    remaining = {key: entry for key, entry in labels.items() if key not in removed_ids}
    gap = CALLOUT_GAP_METERS * info.GetUorPerMeter()
    moves, unresolved = plan_moves(remaining, gap, anchors)
    editable = removed_ids | {key for key, _, _ in moves}
    old_leaders, cleanup = find_old_leaders(
        model_ref, model, labels, anchors, editable, leader_levels,
        LEADER_TIP_TOLERANCE_METERS * info.GetUorPerMeter(),
        LEADER_ROOT_TOLERANCE_METERS * info.GetUorPerMeter(),
        signatures, uor_per_master,
    ) if labels else ({}, [])
    # Never use a stale sibling position after removing another child from
    # the same parent. Leave a parent alone if multiple child edits were planned.
    cleanup = [key for key in cleanup if not isinstance(key, tuple) or key[0] not in removed_ids]
    targets = [old_leaders[key][0] for key in editable if key in old_leaders] + cleanup
    component_counts = Counter(target[0] for target in targets if isinstance(target, tuple))
    old_leaders = {key: match for key, match in old_leaders.items()
                   if not isinstance(match[0], tuple) or component_counts[match[0][0]] == 1}
    cleanup = [key for key in cleanup if not isinstance(key, tuple) or component_counts[key[0]] == 1]
    counts = Counter(models=1, callouts=len(labels), conflicts=unresolved, skipped=skipped)
    if preview:
        counts.update(moves=len(moves), duplicates=len(duplicates),
                      leaders=sum(key in old_leaders for key in editable) + len(cleanup))
        return counts

    completed = 0
    replaced_leaders = 0
    confirmed_bends = {}
    for element_id, dx, box in moves:
        try:
            leader_id, confirmed = add_move_with_leader(
                model_ref, element_id, dx, box, leader.GetLevelId(), rise, old_leaders.get(element_id))
        except Exception as error:
            raise RuntimeError(f"Stopped after {completed} completed moves. No duplicate callouts were deleted. {error}") from error
        confirmed_bends[leader_id] = confirmed
        remaining[element_id] = (box, remaining[element_id][1])
        completed += 1
        replaced_leaders += int(element_id in old_leaders)

    deleted = 0
    for element_id in duplicates:
        duplicate = EditElementHandle(element_id, model_ref)
        if duplicate.DeleteFromModel() != 0:
            raise RuntimeError(f"Completed {completed} moves and deleted {deleted} duplicates. Could not delete {element_id}.")
        deleted += 1
        if element_id in old_leaders:
            old_id, _ = old_leaders[element_id]
            if not isinstance(old_id, tuple) or old_id[0] != element_id:
                remove_old_leader(model_ref, old_id)
            replaced_leaders += 1
    cleaned = 0
    # Deleting a child shifts the positions of its following siblings.
    for line_id in sorted(cleanup, key=lambda key: (isinstance(key, tuple),
                                                    (key[0], -key[1]) if isinstance(key, tuple) else key)):
        try:
            remove_old_leader(model_ref, line_id)
        except RuntimeError as error:
            raise RuntimeError(f"Cleaned up {cleaned} leftover leaders. {error}") from error
        cleaned += 1

    if confirmed_bends:
        # Re-scan the model after the new bends exist and earlier deletions
        # have settled. This also refreshes cell child indices before edits.
        _, newly_matched = find_old_leaders(
            model_ref, model, remaining, anchors, set(), leader_levels,
            LEADER_TIP_TOLERANCE_METERS * info.GetUorPerMeter(),
            LEADER_ROOT_TOLERANCE_METERS * info.GetUorPerMeter(),
            signatures, uor_per_master, confirmed_bends,
        )
        counts = Counter(key[0] for key in newly_matched if isinstance(key, tuple))
        for line_id in newly_matched:
            if isinstance(line_id, tuple) and counts[line_id[0]] != 1:
                continue
            try:
                remove_old_leader(model_ref, line_id)
            except RuntimeError as error:
                raise RuntimeError(f"Cleaned up {cleaned} leftover leaders. {error}") from error
            cleaned += 1
    counts.update(moves=completed, duplicates=deleted, leaders=replaced_leaders + cleaned)
    return counts


def cross_section_models(dgn_file):
    # Follow the station-name convention used by the grid batch.
    targets = []
    for item in dgn_file.GetModelIndex():
        name = str(item.GetName())
        if (not item.IsDeleted() and item.GetModelType() == DgnModelType.eDrawing
                and "+" in name and "[sheet]" not in name.casefold()):
            targets.append((name, item.GetModelId()))
    return targets


def load_model(dgn_file, model_id):
    first, second = dgn_file.LoadRootModelById(model_id, True)
    # ORD 2026 and the published binding return the pair in different orders.
    if isinstance(first, DgnModel) or first is None:
        model, status = first, second
    elif isinstance(second, DgnModel) or second is None:
        model, status = second, first
    else:
        raise RuntimeError("ORD returned an unexpected model-load result.")
    if status != 0 or model is None:
        raise RuntimeError("ORD could not load the drawing model.")
    return model


def summarize_counts(counts, preview):
    heading = "Preview. No elements changed." if preview else "Cleanup results"
    lines = [heading, f"Models scanned: {counts['models']}", f"Callouts scanned: {counts['callouts']}"]
    if preview:
        lines += [f"Callouts to move: {counts['moves']}", f"Duplicates to remove: {counts['duplicates']}",
                  f"Old leaders matched so far: {counts['leaders']}"]
    else:
        lines += [f"Callouts moved: {counts['moves']}", f"Duplicates removed: {counts['duplicates']}",
                  f"Old leaders removed: {counts['leaders']}"]
    if counts["conflicts"]:
        lines.append(f"Spacing conflicts left: {counts['conflicts']}")
    if counts["skipped"]:
        lines.append(f"Elements skipped: {counts['skipped']}")
    return "\n".join(lines)


def run_scope(active, annotation_level, leader_level, rise, *, batch, preview, progress, **options):
    model = active.GetDgnModel()
    dgn_file = model.GetDgnFile()
    if not preview and dgn_file.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    if not batch:
        return summarize_counts(
            run_model(active, model, annotation_level, leader_level, rise, preview=preview, **options),
            preview,
        )

    targets = cross_section_models(dgn_file)
    if not targets:
        return "No cross-section drawing models were found in the current DGN."
    totals = Counter()
    for index, (name, model_id) in enumerate(targets, 1):
        progress(f"Scanning {index} of {len(targets)}: {name}")
        try:
            drawing = load_model(dgn_file, model_id)
            totals.update(run_model(drawing, drawing, annotation_level, leader_level, rise,
                                    preview=preview, **options))
        except Exception as error:
            return summarize_counts(totals, preview) + f"\nStopped in {name}: {error}"
    return summarize_counts(totals, preview)


def find_generated_leaders(active, batch, progress):
    model = active.GetDgnModel()
    dgn = model.GetDgnFile()
    if dgn.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    if batch:
        targets = cross_section_models(dgn)
    else:
        targets = [(str(model.GetModelName()), model.GetModelId())]

    plan = []
    locked = 0
    for i, (name, model_id) in enumerate(targets, 1):
        progress(f"Checking {i} of {len(targets)}: {name}")
        drawing = load_model(dgn, model_id) if batch else model
        model_ref = drawing if batch else active
        ids = []
        for ref in drawing.GetGraphicElements() or ():
            if not is_generated_leader(ref):
                continue
            leader = EditElementHandle(ref, model_ref)
            if ElementPropertiesGetter.GetLocked(leader):
                locked += 1
            else:
                ids.append(leader.GetElementId())
        if ids:
            plan.append((model_ref, name, ids))
    return plan, locked


def remove_generated_leaders(plan):
    removed = 0
    for model_ref, name, ids in plan:
        for element_id in ids:
            leader = EditElementHandle(element_id, model_ref)
            if (not leader.IsValid() or not is_generated_leader(leader.GetElementRef())
                    or ElementPropertiesGetter.GetLocked(leader)):
                raise RuntimeError(f"Removed {removed} leaders. A planned leader changed in {name}.")
            if leader.DeleteFromModel() != 0:
                raise RuntimeError(f"Removed {removed} leaders. ORD could not remove a leader in {name}.")
            removed += 1
    return removed


def line_removal_status(element, level_id):
    line_types = (MSElementTypes.eLINE_ELM, MSElementTypes.eLINE_STRING_ELM)
    kind = element.GetElementType()
    if kind in line_types:
        if ElementPropertiesGetter(element).GetLevel() != level_id:
            return None
        return "locked" if ElementPropertiesGetter.GetLocked(element) else "line"
    if kind != MSElementTypes.eCELL_HEADER_ELM:
        return None

    # Any text, other geometry, or off-level component disqualifies the cell.
    child = ChildElemIter(element)
    if not child.IsValid():
        return None
    locked = ElementPropertiesGetter.GetLocked(element)
    for _ in range(10000):
        if (child.GetElementType() not in line_types
                or ElementPropertiesGetter(child).GetLevel() != level_id):
            return None
        locked = locked or ElementPropertiesGetter.GetLocked(child)
        child = child.ToNext()
        if not child.IsValid():
            return "locked" if locked else "line"
    return None


def annotation_removal_status(element, level_id, *, include_lines=False):
    if include_lines:
        line_status = line_removal_status(element, level_id)
        if line_status:
            return line_status
    if element.GetElementType() not in TEXT_TYPES + CELL_TYPES:
        return None
    try:
        levels = set()
        locked = ElementPropertiesGetter.GetLocked(element)
        for part in text_parts(element):
            levels.add(ElementPropertiesGetter(part).GetLevel())
            locked = locked or ElementPropertiesGetter.GetLocked(part)
    except ValueError:
        return None
    if level_id not in levels:
        return None
    if len(levels) > 1:
        return "mixed"
    return "locked" if locked else "remove"


def find_annotations_to_remove(active, batch, level_name, progress, *, include_lines=False):
    model = active.GetDgnModel()
    dgn = model.GetDgnFile()
    if dgn.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    level = dgn.GetLevelCache().GetLevelByName(level_name)
    if not level.IsValid():
        raise RuntimeError("Choose an annotation level that exists in the active DGN.")
    level_id = level.GetLevelId()
    targets = cross_section_models(dgn) if batch else [(str(model.GetModelName()), model.GetModelId())]
    plan = []
    counts = Counter(models=len(targets))
    for i, (name, model_id) in enumerate(targets, 1):
        progress(f"Checking {i} of {len(targets)}: {name}")
        drawing = load_model(dgn, model_id) if batch else model
        model_ref = drawing if batch else active
        ids = []
        for ref in drawing.GetGraphicElements() or ():
            if ref.GetElementType() not in TEXT_TYPES + CELL_TYPES + (
                    (MSElementTypes.eLINE_ELM, MSElementTypes.eLINE_STRING_ELM) if include_lines else ()):
                continue
            element = EditElementHandle(ref, model_ref)
            status = annotation_removal_status(element, level_id, include_lines=include_lines)
            if status is not None:
                counts[status] += 1
                if status in ("remove", "line"):
                    ids.append((element.GetElementId(), status))
        if ids:
            plan.append((model_ref, name, ids))
    return plan, level_id, counts


def remove_level_annotations(plan, level_id, *, include_lines=False):
    # Recheck eligibility after confirmation, before deleting any elements.
    for model_ref, name, ids in plan:
        for element_id, expected in ids:
            element = EditElementHandle(element_id, model_ref)
            if not element.IsValid() or annotation_removal_status(element, level_id, include_lines=include_lines) != expected:
                raise RuntimeError(f"An element changed in {name}. Run the removal again to refresh the list.")

    removed = 0
    for model_ref, name, ids in plan:
        for element_id, expected in ids:
            element = EditElementHandle(element_id, model_ref)
            if not element.IsValid() or annotation_removal_status(element, level_id, include_lines=include_lines) != expected:
                raise RuntimeError(f"Removed {removed} elements. An element changed in {name}.")
            if element.DeleteFromModel() != 0:
                raise RuntimeError(f"Removed {removed} elements. ORD could not remove an element in {name}.")
            removed += 1
    return removed


def show_dialog():
    import tkinter as tk
    from tkinter import messagebox, ttk

    active = ISessionMgr.GetActiveDgnModelRef()
    if active is None:
        raise RuntimeError("Open a DGN to run annotation cleanup.")
    model = active.GetDgnModel()
    dgn = model.GetDgnFile()
    filename = str(dgn.GetFileName())
    levels = sorted({str(level.GetName()) for level in dgn.GetLevelCache()}, key=str.casefold)

    dialog = tk.Tk()
    dialog.title("Resolve Annotation Overlaps")
    dialog.minsize(540, 0)
    dialog.columnconfigure(0, weight=1)

    content = ttk.Frame(dialog, padding=16)
    content.grid(sticky="nsew")
    content.columnconfigure(1, weight=1)

    batch = tk.BooleanVar(dialog, False)
    annotation = tk.StringVar(dialog, DEFAULT_ANNOTATION_LEVEL)
    leader = tk.StringVar(dialog, "")
    old_leader = tk.StringVar(dialog, "")
    rise = tk.StringVar(dialog, str(DEFAULT_VERTICAL_RISE))
    remove_duplicates = tk.BooleanVar(dialog, True)
    tolerance = tk.StringVar(dialog, str(DEFAULT_DUPLICATE_DISTANCE))
    value_difference = tk.StringVar(dialog, str(DEFAULT_VALUE_TOLERANCE))
    include_level_lines = tk.BooleanVar(dialog, False)
    report = tk.StringVar(dialog, "Preview counts the changes without editing the DGN.")

    ttk.Label(content, text="Scope").grid(row=0, column=0, sticky="nw", padx=(0, 12), pady=4)
    scope = ttk.Frame(content)
    scope.grid(row=0, column=1, sticky="w", pady=4)
    ttk.Radiobutton(scope, text="Active model", variable=batch, value=False).pack(anchor="w")
    ttk.Radiobutton(scope, text="All cross-section drawings in this DGN",
                    variable=batch, value=True).pack(anchor="w")

    ttk.Label(content, text="Annotation level").grid(row=1, column=0, sticky="w", padx=(0, 12), pady=4)
    annotation_box = ttk.Combobox(content, values=levels, textvariable=annotation, width=38)
    annotation_box.grid(row=1, column=1, sticky="ew", pady=4)
    ttk.Label(content, text="Leader level").grid(row=2, column=0, sticky="w", padx=(0, 12), pady=4)
    ttk.Combobox(content, values=[""] + levels, textvariable=leader).grid(row=2, column=1, sticky="ew", pady=4)
    ttk.Label(content, text="Leave blank to use the annotation level.").grid(row=3, column=1, sticky="w")
    ttk.Label(content, text="Old leader level").grid(row=4, column=0, sticky="w", padx=(0, 12), pady=4)
    ttk.Combobox(content, values=[""] + levels, textvariable=old_leader).grid(row=4, column=1, sticky="ew", pady=4)
    ttk.Label(content, text="Optional, if old leaders use a different level.").grid(row=5, column=1, sticky="w")
    ttk.Label(content, text="Vertical rise").grid(row=6, column=0, sticky="w", padx=(0, 12), pady=8)
    distance = ttk.Frame(content)
    distance.grid(row=6, column=1, sticky="w", pady=8)
    ttk.Entry(distance, textvariable=rise, width=10).pack(side="left")
    ttk.Label(distance, text="drawing master units").pack(side="left", padx=(8, 0))

    ttk.Checkbutton(content, text="Remove overlapping duplicate callouts",
                    variable=remove_duplicates).grid(row=7, column=0, columnspan=2, sticky="w", pady=(6, 2))
    ttk.Label(content, text="Duplicate distance").grid(row=8, column=0, sticky="w", padx=(0, 12))
    duplicate_options = ttk.Frame(content)
    duplicate_options.grid(row=8, column=1, sticky="w")
    ttk.Entry(duplicate_options, textvariable=tolerance, width=10).pack(side="left")
    ttk.Label(duplicate_options, text="drawing master units").pack(side="left", padx=(8, 0))

    ttk.Label(content, text="Numeric value tolerance").grid(row=9, column=0, sticky="w", padx=(0, 12), pady=4)
    numeric_options = ttk.Frame(content)
    numeric_options.grid(row=9, column=1, sticky="w", pady=4)
    ttk.Entry(numeric_options, textvariable=value_difference, width=10).pack(side="left")
    ttk.Label(numeric_options, text="0 requires exact displayed values").pack(side="left", padx=(8, 0))

    ttk.Separator(content).grid(row=10, column=0, columnspan=2, sticky="ew", pady=(8, 12))
    ttk.Label(content, textvariable=report, justify="left", wraplength=480).grid(
        row=11, column=0, columnspan=2, sticky="w", pady=(0, 12)
    )
    actions = ttk.Frame(content)
    actions.grid(row=12, column=0, columnspan=2, sticky="e")
    cleanup_actions = ttk.Frame(content)
    cleanup_actions.grid(row=13, column=0, columnspan=2, sticky="e", pady=(8, 0))
    ttk.Checkbutton(content, text="Include lines on the annotation level",
                    variable=include_level_lines).grid(row=14, column=0, columnspan=2, sticky="e")

    def progress(message):
        report.set(message)
        dialog.update_idletasks()

    def active_target():
        current = ISessionMgr.GetActiveDgnModelRef()
        if current is None:
            raise RuntimeError("No active model. Open the target DGN first.")
        if str(current.GetDgnModel().GetDgnFile().GetFileName()) != filename:
            raise RuntimeError("The active DGN changed. Reopen this dialog in the target DGN.")
        return current

    def remove_leaders():
        try:
            current = active_target()
            plan, locked = find_generated_leaders(current, batch.get(), progress)
            count = sum(len(ids) for _, _, ids in plan)
            locked_note = f" {locked} locked leaders left in place." if locked else ""
            if not count:
                report.set("No marked leaders are available to remove." + locked_note
                           + " Leaders from earlier versions may still be present.")
                return
            scope = "all cross-section drawings in this DGN" if batch.get() else "the active model"
            if not messagebox.askokcancel(
                "Remove generated leaders",
                f"Remove {count} generated leaders in {scope}? Callout text will stay in place.",
                parent=dialog,
            ):
                return
            active_target()
            removed = remove_generated_leaders(plan)
            report.set(f"Removed {removed} generated leaders." + locked_note)
        except Exception as error:
            report.set(str(error))

    def remove_annotations():
        try:
            current = active_target()
            use_batch = batch.get()
            level_name = annotation.get().strip()
            include_lines = include_level_lines.get()
            plan, level_id, counts = find_annotations_to_remove(
                current, use_batch, level_name, progress, include_lines=include_lines,
            )
            notes = []
            if counts["locked"]:
                notes.append(f'{counts["locked"]} locked elements left in place.')
            if counts["mixed"]:
                notes.append(f'{counts["mixed"]} cells with text on other levels left in place.')
            suffix = " " + " ".join(notes) if notes else ""
            scanned = f'Models scanned: {counts["models"]}.'
            if not counts["remove"] and not counts["line"]:
                report.set(f"No removable elements found on {level_name}. " + scanned + suffix)
                return
            scope = "across the cross-section drawings in this DGN" if use_batch else "in the active model"
            items = f'{counts["remove"]} annotations'
            if include_lines:
                items += f' and {counts["line"]} lines or line-only cells'
            confirmation = f"Remove {items} on {level_name} {scope}?"
            if include_lines:
                confirmation += "\n\nThis includes unmarked lines on that level."
            else:
                confirmation += "\n\nStandalone leaders will stay in place."
            if not messagebox.askokcancel("Remove annotations on level", confirmation, parent=dialog):
                return
            checked = active_target()
            if not use_batch and checked.GetDgnModel().GetModelId() != current.GetDgnModel().GetModelId():
                raise RuntimeError("The active model changed. Run the removal again in the target model.")
            removed = remove_level_annotations(plan, level_id, include_lines=include_lines)
            report.set(f"Removed {removed} elements on {level_name}. " + scanned + suffix)
        except Exception as error:
            report.set(str(error))

    def execute(preview):
        annotation_name, leader_name = annotation.get().strip(), leader.get().strip()
        try:
            height = float(rise.get().strip())
        except ValueError:
            height = 0
        if not annotation_name or not isfinite(height) or height <= 0:
            report.set("Choose an annotation level and enter a positive vertical rise.")
            return
        duplicate_distance = None
        value_tolerance = 0
        if remove_duplicates.get():
            try:
                duplicate_distance = float(tolerance.get().strip())
                value_tolerance = float(value_difference.get().strip())
            except ValueError:
                duplicate_distance = -1
            if not all(isfinite(value) and value >= 0 for value in (duplicate_distance, value_tolerance)):
                report.set("Enter nonnegative duplicate distance and numeric tolerances.")
                return
        try:
            current = active_target()
        except RuntimeError as error:
            report.set(str(error))
            return
        use_batch = batch.get()
        target = "all cross-section drawings in this DGN" if use_batch else "the active model"
        confirmation = f"Resolve overlaps and replace matched old leaders in {target}?"
        if duplicate_distance is not None:
            confirmation += "\n\nMatching overlapping duplicates within the set distance will be deleted."
        if not preview and not messagebox.askokcancel(
            "Apply changes", confirmation,
            parent=dialog,
        ):
            return
        progress("Scanning callouts…")
        try:
            report.set(run_scope(
                current, annotation_name, leader_name, height, batch=use_batch, preview=preview,
                progress=progress, duplicate_distance=duplicate_distance,
                value_tolerance=value_tolerance, old_leader_level=old_leader.get().strip(),
            ))
        except Exception as error:
            report.set(str(error))

    closed = False

    def close():
        nonlocal closed
        closed = True
        dialog.destroy()

    ttk.Button(actions, text="Preview", command=lambda: execute(True)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Apply", command=lambda: execute(False)).pack(side="left", padx=(0, 6))
    ttk.Button(cleanup_actions, text="Remove annotations on level", command=remove_annotations).pack(side="left", padx=(0, 6))
    ttk.Button(cleanup_actions, text="Remove generated leaders", command=remove_leaders).pack(side="left")
    ttk.Button(actions, text="Close", command=close).pack(side="left")
    dialog.protocol("WM_DELETE_WINDOW", close)
    dialog.bind("<Escape>", lambda event: close())
    annotation_box.focus_set()
    # Bentley's TkClock sample alternates Tk events with the host input
    # loop so normal ORD navigation can continue while the dialog is open.
    while not closed:
        dialog.update()
        if not closed:
            PyCadInputQueue.PythonMainLoop()


def open_dialog():
    import sys

    flag = "_openroads_vba_annotation_dialog_open"
    if getattr(sys, flag, False):
        return
    setattr(sys, flag, True)
    try:
        show_dialog()
    except Exception as error:
        MessageCenter.ShowErrorMessage("Resolve Annotation Overlaps", str(error), True)
    finally:
        delattr(sys, flag)


open_dialog()
