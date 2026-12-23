"""Move overlapping cross-section callouts and add bent leaders in ORD."""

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

ANNOTATION_LEVEL = "XS_P_FINISHED_GRADE_ELEV_TX"
LEADER_LEVEL = ""      # Blank uses the annotation level.
VERTICAL_LEG_MASTER_UNITS = 2.0  # Height above the original point.
PREVIEW_ONLY = True
MAX_STEPS = 6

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
    if not matches_level:
        return False, None
    if not boxes:
        return True, None
    return True, (min(box[0] for box in boxes), min(box[1] for box in boxes),
                  max(box[2] for box in boxes), max(box[3] for box in boxes))



def overlaps(first, second, gap=0):
    return (first[0] < second[2] + gap and first[2] > second[0] - gap
            and first[1] < second[3] + gap and first[3] > second[1] - gap)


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
            height = max(1.0, box[3] - box[1])
            gap = max(1.0, height * 0.25)
            x_step = box[2] - box[0] + gap
            y_step = box[3] - box[1] + gap
            for dx, dy in candidate_offsets(x_step, y_step, locked):
                shifted = (box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy)
                if any(overlaps(shifted, other_box, gap)
                       for other, other_box in occupied.items() if other != key):
                    continue
                occupied[key] = shifted
                moves.append((key, dx, dy, shifted))
                break
            else:
                unresolved += 1
        placed.append(key)
    return moves, unresolved


def candidate_offsets(x_step, y_step, locked):
    if locked:
        return
    for step in range(1, MAX_STEPS + 1):
        for x, y in ((step, 0), (-step, 0), (step, step), (-step, step),
                     (step, -step), (-step, -step)):
            yield x * x_step, y * y_step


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


def add_move_with_leader(model_ref, element_id, dx, dy, box, leader_level, rise):
    element = EditElementHandle(element_id, model_ref)
    old_ref = element.GetElementRef()
    start = DPoint3d()
    element.GetHandler().GetSnapOrigin(element, start)
    points = DPoint3dArray()
    for x, y in leader_vertices(start.x, start.y, box, rise):
        points.append(DPoint3d(x, y, start.z))

    transform = Transform()
    transform.InitFrom(DVec3d(dx, dy, 0))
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


def run():
    if not ANNOTATION_LEVEL.strip():
        raise RuntimeError("Set ANNOTATION_LEVEL to the exact DGN level name in the script.")
    model_ref = ISessionMgr.GetActiveDgnModelRef()
    if model_ref is None or model_ref.Is3d():
        raise RuntimeError("Open a 2D DGN model to run annotation cleanup.")
    model = model_ref.GetDgnModel()
    dgn_file = model.GetDgnFile()
    if not PREVIEW_ONLY and dgn_file.IsReadOnly():
        raise RuntimeError("The active DGN is read-only.")
    cache = dgn_file.GetLevelCache()
    annotation = cache.GetLevelByName(ANNOTATION_LEVEL)
    leader = cache.GetLevelByName(LEADER_LEVEL or ANNOTATION_LEVEL)
    if not annotation.IsValid() or not leader.IsValid():
        raise RuntimeError("The annotation and leader levels must exist in the active DGN.")

    info = model.GetModelInfo()
    _, uor_per_master = info.StorageUnit.ConvertDistanceFrom(info.UorPerStorage, info.MasterUnit)
    rise = VERTICAL_LEG_MASTER_UNITS * uor_per_master
    if rise <= 0:
        raise RuntimeError("The vertical leader length must be positive.")

    identity = Transform()
    identity.InitIdentity()
    labels = {}
    skipped = 0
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
        labels[element.GetElementId()] = (box, ElementPropertiesGetter.GetLocked(element))

    moves, unresolved = plan_moves(labels)
    summary = (f"Callouts scanned: {len(labels)}\n"
               f"Moves planned: {len(moves)}\n"
               f"Overlapping labels without a move: {unresolved}\n"
               f"Elements skipped because their bounds or cell structure could not be read: {skipped}")
    if PREVIEW_ONLY:
        sample = ", ".join(str(move[0]) for move in moves[:10])
        if sample:
            summary += f"\nFirst planned element IDs: {sample}"
        return "Preview only. No elements changed.\n" + summary

    completed = 0
    for element_id, dx, dy, box in moves:
        try:
            add_move_with_leader(model_ref, element_id, dx, dy, box, leader.GetLevelId(), rise)
        except Exception as error:
            raise RuntimeError(f"Stopped after {completed} completed moves. {error}") from error
        completed += 1
    return summary + f"\nLabels moved with leaders: {completed}"


try:
    MessageCenter.ShowInfoMessage("Resolve Annotation Overlaps", run(), True)
except Exception as error:
    MessageCenter.ShowErrorMessage("Resolve Annotation Overlaps", str(error), True)
