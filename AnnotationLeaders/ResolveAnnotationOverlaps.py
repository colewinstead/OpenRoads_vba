"""Move overlapping cross-section callouts and add bent leaders in ORD."""

from math import hypot, isfinite

import MSPyBentley
import MSPyBentleyGeom
import MSPyECObjects
from MSPyBentleyGeom import DPoint3d, DPoint3dArray, DRange3d, DVec3d, Transform
from MSPyDgnPlatform import (
    ChildElemIter, EditElementHandle, ElementPropertiesGetter, ElementPropertiesSetter,
    LineStringHandler, MSElementTypes, TransformInfo,
    eMISSING_HANDLER_PERMISSION_Transform,
)
from MSPyMstnPlatform import ISessionMgr, MessageCenter

DEFAULT_ANNOTATION_LEVEL = "XS_P_FINISHED_GRADE_ELEV_TX"
DEFAULT_VERTICAL_RISE = 2.0
DEFAULT_DUPLICATE_DISTANCE = 0.25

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


def find_duplicates(labels, signatures, anchors, tolerance):
    # Compare to retained callouts only. A chain of nearby points cannot
    # turn into a duplicate of a distant callout.
    retained = {}
    duplicates = []
    for key in sorted(signatures, key=lambda key: (not labels[key][1], key)):
        signature = signatures[key]
        x, y = anchors[key]
        if not labels[key][1] and any(
            overlaps(labels[key][0], labels[other][0])
            and hypot(x - anchors[other][0], y - anchors[other][1]) <= tolerance
            for other in retained.get(signature, ())
        ):
            duplicates.append(key)
        else:
            retained.setdefault(signature, []).append(key)
    return duplicates


def plan_moves(labels):
    # Locked labels take priority, then lower element IDs.
    ordered = sorted(labels, key=lambda key: (not labels[key][1], key))
    occupied = {key: labels[key][0] for key in ordered}
    placed = []
    moves = []
    unresolved = 0
    for key in ordered:
        box, locked = labels[key]
        if any(overlaps(box, occupied[other]) for other in placed):
            gap = max(1.0, (box[3] - box[1]) * 0.25)
            # A horizontal move can only collide with a box in this Y band.
            obstacles = [other_box for other, other_box in occupied.items()
                         if other != key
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
    elbow_y = y + rise
    # Use the closer side of the callout, with the end near its lower corner.
    end_x = min((box[0], box[2]), key=lambda side: abs(side - x))
    if end_x == x:
        end_x = box[2] if end_x == box[0] else box[0]
    end_y = box[1]
    if end_y == elbow_y:
        end_y = box[1] + (box[3] - box[1]) / 2
    return (x, y), (x, elbow_y), (end_x, end_y)


def add_move_with_leader(model_ref, element_id, dx, box, leader_level, rise):
    element = EditElementHandle(element_id, model_ref)
    old_ref = element.GetElementRef()
    start = callout_origin(element)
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
    properties.Apply(leader)
    if ElementPropertiesGetter(leader).GetLevel() != leader_level:
        raise RuntimeError(f"Could not set the leader level for element {element_id}.")
    if leader.AddToModel() != 0:
        raise RuntimeError(f"Could not add leader for element {element_id}.")
    try:
        if element.ReplaceInModel(old_ref) != 0:
            raise RuntimeError(f"Could not write moved element {element_id}.")
    except Exception:
        if leader.DeleteFromModel() != 0:
            raise RuntimeError(f"Move failed and its leader could not be removed for {element_id}.")
        raise


def run(annotation_level, leader_level, rise_master_units, *, preview, duplicate_distance=None):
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
        duplicates = find_duplicates(labels, signatures, anchors, duplicate_distance * uor_per_master)
    removed_ids = set(duplicates)
    remaining = {key: entry for key, entry in labels.items() if key not in removed_ids}
    moves, unresolved = plan_moves(remaining)
    summary = (f"Callouts scanned: {len(labels)}\n"
               f"Duplicates planned for removal: {len(duplicates)}\n"
               f"Moves planned: {len(moves)}\n"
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

    deleted = 0
    for element_id in duplicates:
        duplicate = EditElementHandle(element_id, model_ref)
        if duplicate.DeleteFromModel() != 0:
            raise RuntimeError(f"Stopped after deleting {deleted} duplicates. Could not delete {element_id}.")
        deleted += 1

    completed = 0
    for element_id, dx, box in moves:
        try:
            add_move_with_leader(model_ref, element_id, dx, box, leader.GetLevelId(), rise)
        except Exception as error:
            raise RuntimeError(f"Stopped after deleting {deleted} duplicates and completing {completed} moves. {error}") from error
        completed += 1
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

    ttk.Checkbutton(content, text="Remove overlapping duplicates with matching text",
                    variable=remove_duplicates).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 2))
    ttk.Label(content, text="Duplicate distance").grid(row=5, column=0, sticky="w", padx=(0, 12))
    duplicate_options = ttk.Frame(content)
    duplicate_options.grid(row=5, column=1, sticky="w")
    ttk.Entry(duplicate_options, textvariable=tolerance, width=10).pack(side="left")
    ttk.Label(duplicate_options, text="drawing master units").pack(side="left", padx=(8, 0))

    ttk.Separator(content).grid(row=6, column=0, columnspan=2, sticky="ew", pady=(8, 12))
    ttk.Label(content, textvariable=report, justify="left", wraplength=480).grid(
        row=7, column=0, columnspan=2, sticky="w", pady=(0, 12)
    )
    actions = ttk.Frame(content)
    actions.grid(row=8, column=0, columnspan=2, sticky="e")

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
        if remove_duplicates.get():
            try:
                duplicate_distance = float(tolerance.get().strip())
            except ValueError:
                duplicate_distance = -1
            if not isfinite(duplicate_distance) or duplicate_distance < 0:
                report.set("Enter a duplicate distance of zero or greater.")
                return
        current = ISessionMgr.GetActiveDgnModelRef()
        if current is None:
            report.set("No active model. Close the dialog and reopen it from a 2D model.")
            return
        current_model = current.GetDgnModel()
        if (str(current_model.GetDgnFile().GetFileName()), current_model.GetModelId()) != context:
            report.set("The active model changed. Close and reopen this dialog in the target model.")
            return
        confirmation = "Move overlapping callouts left or right and add leaders in the active model?"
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
                           duplicate_distance=duplicate_distance))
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
