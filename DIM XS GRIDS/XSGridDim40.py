"""Set native cross-section grid elements to 40% in the active DGN."""

# Register Bentley's dependent Python types before loading DgnPlatform.
import MSPyBentley
import MSPyBentleyGeom
import MSPyECObjects
from MSPyDgnPlatform import (
    DgnModel,
    DgnModelType,
    EditElementHandle,
    ElementPropertiesGetter,
    ElementPropertiesSetter,
)
from MSPyMstnPlatform import ISessionMgr, MessageCenter

GRID_LEVELS = (
    "XS_SHEET_MINOR_GRIDS",
    "XS_SHEET_MEDIUM_GRIDS",
    "XS_SHEET_MAJOR_GRIDS",
)
TRANSPARENCY = 0.40


def is_at_target(properties):
    return abs(properties.GetTransparency() - TRANSPARENCY) < 0.002


def load_model(dgn_file, model_id):
    first, second = dgn_file.LoadRootModelById(model_id, True)
    # ORD 2026 and the published binding return the pair in different orders.
    if isinstance(first, DgnModel) or first is None:
        return first, second
    if isinstance(second, DgnModel) or second is None:
        return second, first
    raise TypeError(f"Unexpected model-load result: {type(first).__name__}, "
                    f"{type(second).__name__}.")


def dim_grids(dgn_file):
    if dgn_file is None or dgn_file.IsReadOnly():
        raise RuntimeError("Open a writable DGN before running Dim XS Grids.")

    level_cache = dgn_file.GetLevelCache()
    levels = [level_cache.GetLevelByName(name) for name in GRID_LEVELS]
    grid_ids = {level.GetLevelId() for level in levels if level.IsValid()}
    if not grid_ids:
        raise RuntimeError("The current DGN contains none of the three XS grid levels.")

    setter = ElementPropertiesSetter()
    setter.SetTransparency(TRANSPARENCY)
    models = found = updated = already_dimmed = failed = 0
    first_problem = ""
    index = dgn_file.GetModelIndex()
    for item in index:
        name = str(item.GetName())
        if item.IsDeleted() or item.GetModelType() == DgnModelType.eSheet:
            continue
        # Match the station-name filter used by the original drawing batch.
        if "+" not in name or "[sheet]" in name.casefold():
            continue

        model, status = load_model(dgn_file, item.GetModelId())
        if status != 0 or model is None:
            failed += 1
            first_problem = first_problem or f"Could not load {name} (status {status})."
            continue
        models += 1

        graphics = model.GetGraphicElements()
        if graphics is None:
            continue
        # Replacing an element can invalidate a live model iterator.
        for reference in list(graphics):
            element = EditElementHandle(reference, model)
            properties = ElementPropertiesGetter(element)
            if properties.GetLevel() not in grid_ids:
                continue
            found += 1
            if is_at_target(properties):
                already_dimmed += 1
                continue

            element_id = element.GetElementId()
            if setter.Apply(element):
                status = element.ReplaceInModel(reference)
                if status == 0:
                    saved = EditElementHandle(element_id, model)
                    if is_at_target(ElementPropertiesGetter(saved)):
                        updated += 1
                        continue
                problem = f"Write/readback status {status}"
            else:
                problem = "Bentley did not apply transparency"
            failed += 1
            first_problem = first_problem or f"{problem} in {name}, element {element_id}."

    summary = (
        f"Cross-section models scanned: {models}\n"
        f"Grid elements found: {found}\n"
        f"Updated to 40%: {updated}\n"
        f"Already at 40%: {already_dimmed}\n"
        f"Problems: {failed}"
    )
    if first_problem:
        summary += f"\nFirst problem: {first_problem}"
    return summary


try:
    report = dim_grids(ISessionMgr.GetActiveDgnFile())
    MessageCenter.ShowInfoMessage("Dim XS Grids", report, True)
except Exception as error:
    MessageCenter.ShowErrorMessage("Dim XS Grids stopped", str(error), True)
