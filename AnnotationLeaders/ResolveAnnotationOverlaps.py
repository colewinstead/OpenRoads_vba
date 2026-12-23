"""Move overlapping cross-section callouts and add bent leaders in ORD."""

from decimal import Decimal
from math import hypot, isfinite
import re

import MSPyBentley
import MSPyBentleyGeom
import MSPyECObjects
from MSPyBentleyGeom import DPoint3d, DPoint3dArray, DRange3d, DVec3d, Transform
from MSPyDgnPlatform import (
    ChildElemIter, EditElementHandle, ElementPropertiesGetter, ElementPropertiesSetter,
    COLOR_BYLEVEL, STYLE_BYLEVEL, WEIGHT_BYLEVEL, ICurvePathQuery,
    LineStringHandler, MSElementTypes, TransformInfo,
    eMISSING_HANDLER_PERMISSION_Transform,
)
from MSPyMstnPlatform import ISessionMgr, MessageCenter

DEFAULT_ANNOTATION_LEVEL = "XS_P_FINISHED_GRADE_ELEV_TX"
DEFAULT_VERTICAL_RISE = 2.0
DEFAULT_DUPLICATE_DISTANCE = 0.25
DEFAULT_VALUE_TOLERANCE = 0.05
CALLOUT_GAP_METERS = 0.1524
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


def plan_moves(labels, gap):
    # Locked labels take priority, then lower element IDs.
    ordered = sorted(labels, key=lambda key: (not labels[key][1], key))
    occupied = {key: labels[key][0] for key in ordered}
    # Keep isolated and locked labels in place. A still-unplaced member of
    # an overlap group can move later, so it need not force a wide detour.
    free_to_move = {key for key in ordered if not labels[key][1]
                    and any(other != key and overlaps(labels[key][0], labels[other][0])
                            for other in ordered)}
    initially_overlapping = free_to_move.copy()
    placed = []
    moves = []
    unresolved = 0
    for key in ordered:
        box, locked = labels[key]
        free_to_move.discard(key)
        if any(overlaps(box, occupied[other], gap if key in initially_overlapping else 0)
               for other in placed):
            # A horizontal move can only collide with a box in this Y band.
            obstacles = [other_box for other, other_box in occupied.items()
                         if other != key and other not in free_to_move
                         and box[1] < other_box[3] + gap
                         and box[3] > other_box[1] - gap]
            offsets = {offset for other_box in obstacles for offset in (
                other_box[0] - gap - box[2], other_box[2] + gap - box[0]
            )}
            for dx in sorted(offsets, key=lambda offset: (abs(offset), offset > 0)) if not locked else ():
                shifted = (box[0] + dx, box[1], box[2] + dx, box[3])
                if any(overlaps(shifted, other_box, gap - 1e-6) for other_box in obstacles):
                    continue
                occupied[key] = shifted
                moves.append((key, dx, shifted))
                break
            else:
                unresolved += 1
        placed.append(key)
    return moves, unresolved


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


def find_old_leaders(model_ref, model, labels, level_ids, tolerance):
    candidates = {}
    for ref in model.GetGraphicElements() or ():
        kind = ref.GetElementType()
        if kind not in (MSElementTypes.eLINE_ELM, MSElementTypes.eLINE_STRING_ELM):
            continue
        if ref.GetLevel() not in level_ids:
            continue
        line = EditElementHandle(ref, model_ref)
        if ElementPropertiesGetter.GetLocked(line):
            continue
        curve = ICurvePathQuery.ElementToCurveVector(line)
        if curve is None or len(curve) != 1:
            continue
        if kind == MSElementTypes.eLINE_STRING_ELM:
            vertices = curve[0].GetLineString()
            if vertices is None or len(vertices) != 3:
                continue
        else:
            start, end = DPoint3d(), DPoint3d()
            if not curve.GetStartEnd(start, end):
                continue
            vertices = (start, end)
        points = tuple((v.x, v.y, v.z) for v in vertices)
        owners = []
        for key, (box, _) in labels.items():
            anchor = old_leader_matches(points, box, tolerance)
            if anchor is not None:
                owners.append((key, anchor))
        if len(owners) == 1:
            key, anchor = owners[0]
            candidates.setdefault(key, []).append((line.GetElementId(), anchor))
    return {key: matches[0] for key, matches in candidates.items() if len(matches) == 1}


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

    leader = EditElementHandle()
    if LineStringHandler.CreateLineStringElement(leader, None, points, False, model_ref) != 0:
        raise RuntimeError(f"Could not create leader for element {element_id}.")
    properties = ElementPropertiesSetter()
    properties.SetLevel(leader_level)
    set_by_level_symbology(properties)
    properties.Apply(leader)
    if ElementPropertiesGetter(leader).GetLevel() != leader_level:
        raise RuntimeError(f"Could not set the leader level for element {element_id}.")
    if leader.AddToModel() != 0:
        raise RuntimeError(f"Could not add leader for element {element_id}.")
    try:
        stored_leader = EditElementHandle(leader.GetElementId(), model_ref)
        if ElementPropertiesGetter(stored_leader).GetLevel() != leader_level:
            raise RuntimeError(f"ORD saved the new leader for {element_id} on the wrong level.")
        if element.ReplaceInModel(old_ref) != 0:
            raise RuntimeError(f"Could not write moved element {element_id}.")
    except Exception:
        if leader.DeleteFromModel() != 0:
            raise RuntimeError(f"Move failed and its leader could not be removed for {element_id}.")
        raise
    if old_leader and EditElementHandle(old_leader[0], model_ref).DeleteFromModel() != 0:
        raise RuntimeError(f"Callout {element_id} moved, but its old leader could not be deleted.")


def run(annotation_level, leader_level, rise_master_units, *, preview, duplicate_distance=None, value_tolerance=0):
    model_ref = ISessionMgr.GetActiveDgnModelRef()
    if model_ref is None or model_ref.Is3d():
        raise RuntimeError("Open a 2D DGN model to run annotation cleanup.")
    model = model_ref.GetDgnModel()
    dgn_file = model.GetDgnFile()
    if not preview and dgn_file.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    cache = dgn_file.GetLevelCache()
    annotation = cache.GetLevelByName(annotation_level)
    leader = cache.GetLevelByName(leader_level or annotation_level)
    if not annotation.IsValid() or not leader.IsValid():
        raise RuntimeError("The annotation and leader levels must exist in the active DGN.")

    info = model.GetModelInfo()
    _, uor_per_master = info.StorageUnit.ConvertDistanceFrom(info.UorPerStorage, info.MasterUnit)
    rise = rise_master_units * uor_per_master
    if not isfinite(rise) or rise <= 0:
        raise RuntimeError("The vertical leader length must be positive.")

    identity = Transform()
    identity.InitIdentity()
    labels, signatures, anchors = {}, {}, {}
    skipped = 0
    read_signature = None
    if duplicate_distance is not None:
        from MSPyDgnPlatform import ITextQueryOptions, TextPartIdVector

        options = ITextQueryOptions()

        def read_signature(part):
            # Unreadable text can still be moved, but cannot be deleted as a duplicate.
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
        if read_signature:
            try:
                signature = tuple(read_signature(part) for part in text_parts(element))
            except ValueError:
                continue
            if signature and all(signature):
                anchor = callout_origin(element)
                if anchor is not None and isfinite(anchor.x) and isfinite(anchor.y):
                    signatures[key] = signature
                    anchors[key] = (anchor.x, anchor.y)

    duplicates = []
    if duplicate_distance is not None:
        duplicates = find_duplicates(labels, signatures, anchors,
                                     duplicate_distance * uor_per_master,
                                     Decimal(str(value_tolerance)))
    removed_ids = set(duplicates)
    remaining = {key: entry for key, entry in labels.items() if key not in removed_ids}
    gap = CALLOUT_GAP_METERS * info.GetUorPerMeter()
    moves, unresolved = plan_moves(remaining, gap)
    old_leaders = find_old_leaders(model_ref, model, labels,
                                  {annotation.GetLevelId(), leader.GetLevelId()}, gap) if moves or duplicates else {}
    planned_leaders = sum(key in old_leaders for key in duplicates)
    planned_leaders += sum(key in old_leaders for key, _, _ in moves)
    summary = (f"Callouts scanned: {len(labels)}\n"
               f"Duplicates planned for removal: {len(duplicates)}\n"
               f"Moves planned: {len(moves)}\n"
               f"Old leaders matched for removal: {planned_leaders}\n"
               f"Overlapping labels without a move: {unresolved}\n"
               f"Elements skipped because their bounds or cell structure could not be read: {skipped}")
    if duplicate_distance is not None:
        summary += f"\nCallouts without verifiable duplicate text or origin: {len(labels) - len(signatures)}"
    if duplicates:
        summary += "\nFirst duplicate element IDs: " + ", ".join(map(str, duplicates[:10]))
    if preview:
        sample = ", ".join(str(move[0]) for move in moves[:10])
        if sample:
            summary += f"\nFirst planned element IDs: {sample}"
        return "Preview only. No elements changed.\n" + summary

    completed = 0
    for element_id, dx, box in moves:
        try:
            add_move_with_leader(model_ref, element_id, dx, box, leader.GetLevelId(), rise, old_leaders.get(element_id))
        except Exception as error:
            raise RuntimeError(f"Stopped after {completed} completed moves. No duplicate callouts were deleted. {error}") from error
        completed += 1

    deleted = 0
    for element_id in duplicates:
        duplicate = EditElementHandle(element_id, model_ref)
        if duplicate.DeleteFromModel() != 0:
            raise RuntimeError(f"Completed {completed} moves and deleted {deleted} duplicates. Could not delete {element_id}.")
        deleted += 1
        if element_id in old_leaders:
            old_id, _ = old_leaders[element_id]
            if EditElementHandle(old_id, model_ref).DeleteFromModel() != 0:
                raise RuntimeError(f"Completed {completed} moves and deleted {deleted} duplicates. Old leader for {element_id} could not be removed.")
    return summary + f"\nDuplicates deleted: {deleted}\nLabels moved with leaders: {completed}"


def show_dialog():
    import tkinter as tk
    from tkinter import messagebox, ttk

    active = ISessionMgr.GetActiveDgnModelRef()
    if active is None or active.Is3d():
        raise RuntimeError("Open a 2D DGN model to run annotation cleanup.")
    model = active.GetDgnModel()
    dgn = model.GetDgnFile()
    context = (str(dgn.GetFileName()), model.GetModelId())
    levels = sorted({str(level.GetName()) for level in dgn.GetLevelCache()}, key=str.casefold)

    dialog = tk.Tk()
    dialog.title("Resolve Annotation Overlaps")
    dialog.attributes("-topmost", True)
    dialog.minsize(540, 0)
    dialog.columnconfigure(0, weight=1)

    content = ttk.Frame(dialog, padding=16)
    content.grid(sticky="nsew")
    content.columnconfigure(1, weight=1)

    annotation = tk.StringVar(dialog, DEFAULT_ANNOTATION_LEVEL)
    leader = tk.StringVar(dialog, "")
    rise = tk.StringVar(dialog, str(DEFAULT_VERTICAL_RISE))
    remove_duplicates = tk.BooleanVar(dialog, False)
    tolerance = tk.StringVar(dialog, str(DEFAULT_DUPLICATE_DISTANCE))
    value_difference = tk.StringVar(dialog, str(DEFAULT_VALUE_TOLERANCE))
    report = tk.StringVar(dialog, "Preview counts the changes without editing the DGN.")

    ttk.Label(content, text="Annotation level").grid(row=0, column=0, sticky="w", padx=(0, 12), pady=4)
    annotation_box = ttk.Combobox(content, values=levels, textvariable=annotation, width=38)
    annotation_box.grid(row=0, column=1, sticky="ew", pady=4)
    ttk.Label(content, text="Leader level").grid(row=1, column=0, sticky="w", padx=(0, 12), pady=4)
    ttk.Combobox(content, values=[""] + levels, textvariable=leader).grid(row=1, column=1, sticky="ew", pady=4)
    ttk.Label(content, text="Leave blank to use the annotation level.").grid(row=2, column=1, sticky="w")
    ttk.Label(content, text="Vertical rise").grid(row=3, column=0, sticky="w", padx=(0, 12), pady=8)
    distance = ttk.Frame(content)
    distance.grid(row=3, column=1, sticky="w", pady=8)
    ttk.Entry(distance, textvariable=rise, width=10).pack(side="left")
    ttk.Label(distance, text="drawing master units").pack(side="left", padx=(8, 0))

    ttk.Checkbutton(content, text="Remove overlapping duplicate callouts",
                    variable=remove_duplicates).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 2))
    ttk.Label(content, text="Duplicate distance").grid(row=5, column=0, sticky="w", padx=(0, 12))
    duplicate_options = ttk.Frame(content)
    duplicate_options.grid(row=5, column=1, sticky="w")
    ttk.Entry(duplicate_options, textvariable=tolerance, width=10).pack(side="left")
    ttk.Label(duplicate_options, text="drawing master units").pack(side="left", padx=(8, 0))

    ttk.Label(content, text="Numeric value tolerance").grid(row=6, column=0, sticky="w", padx=(0, 12), pady=4)
    numeric_options = ttk.Frame(content)
    numeric_options.grid(row=6, column=1, sticky="w", pady=4)
    ttk.Entry(numeric_options, textvariable=value_difference, width=10).pack(side="left")
    ttk.Label(numeric_options, text="0 requires exact displayed values").pack(side="left", padx=(8, 0))

    ttk.Separator(content).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(8, 12))
    ttk.Label(content, textvariable=report, justify="left", wraplength=480).grid(
        row=8, column=0, columnspan=2, sticky="w", pady=(0, 12)
    )
    actions = ttk.Frame(content)
    actions.grid(row=9, column=0, columnspan=2, sticky="e")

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
        current = ISessionMgr.GetActiveDgnModelRef()
        if current is None:
            report.set("No active model. Close the dialog and reopen it from a 2D model.")
            return
        current_model = current.GetDgnModel()
        if (str(current_model.GetDgnFile().GetFileName()), current_model.GetModelId()) != context:
            report.set("The active model changed. Close and reopen this dialog in the target model.")
            return
        confirmation = "Move overlapping callouts left or right and replace matched old leaders in the active model?"
        if duplicate_distance is not None:
            confirmation += "\n\nMatching overlapping duplicates within the set distance will be deleted."
        if not preview and not messagebox.askokcancel(
            "Apply changes", confirmation,
            parent=dialog,
        ):
            return
        report.set("Scanning callouts…")
        dialog.update_idletasks()
        try:
            report.set(run(annotation_name, leader_name, height, preview=preview,
                           duplicate_distance=duplicate_distance, value_tolerance=value_tolerance))
        except Exception as error:
            report.set(str(error))

    ttk.Button(actions, text="Preview", command=lambda: execute(True)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Apply", command=lambda: execute(False)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Close", command=dialog.destroy).pack(side="left")
    dialog.bind("<Escape>", lambda event: dialog.destroy())
    annotation_box.focus_set()
    dialog.mainloop()


try:
    show_dialog()
except Exception as error:
    MessageCenter.ShowErrorMessage("Resolve Annotation Overlaps", str(error), True)
