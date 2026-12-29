"""DimXpert PMI and MBD commands for the late-bound SolidWorks bridge.

Linear inputs are mm; coordinates are in the active model coordinate system.
The module does not connect to SolidWorks until a command is dispatched.
"""
import base64
import math
from pathlib import Path

import pythoncom
import win32com.client as win32

MM = 0.001
VIEWS = {"front": 1, "back": 2, "left": 3, "right": 4,
         "top": 5, "bottom": 6, "isometric": 7, "trimetric": 8, "dimetric": 9}
SELECTORS = {"default": -1, "plane": 0, "cylinder": 1, "sphere": 2,
             "freeform": 3, "cone": 4, "hole": 5, "slot": 6, "width": 7,
             "boss": 8, "tab": 9, "fillet": 10, "chamfer": 11}
FILTERS = {"plane": 1, "surface": 2, "cone": 4, "cylinder": 8, "boss": 16,
           "fillet": 32, "chamfer": 64, "hole": 128, "counterbore": 256,
           "countersink": 512, "slot": 1024, "notch": 2048, "pocket": 4096,
           "revolved": 8192, "torus": 16384, "compound-hole": 32768}
GTOLS = {"straightness": 0, "flatness": 1, "circularity": 2, "cylindricity": 3,
         "surface-profile": 4, "line-profile": 5, "angularity": 6,
         "perpendicularity": 7, "parallelism": 8, "position": 9,
         "symmetry": 10, "concentricity": 11, "circular-runout": 12,
         "total-runout": 13}
PUBLISH_ERRORS = {0: "success", 1: "invalid output path", 2: "invalid 3D PDF theme",
                  3: "unknown publish error", 4: "SOLIDWORKS MBD license unavailable",
                  5: "nothing to publish"}


class MbdError(RuntimeError):
    def __init__(self, message, **details):
        super().__init__(message)
        self.details = details


def val(obj, name, *args):
    member = getattr(obj, name)
    if args:
        return member(*args)
    if callable(member) and not hasattr(member, "_oleobj_"):
        return member()
    return member


def array(kind, values):
    return win32.VARIANT(pythoncom.VT_ARRAY | kind, list(values))


def byref_int(value=0):
    return win32.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, value)


def put(obj, name, value, dispid=None):
    """Some SW2025 DimXpert option properties lack name-based IDispatch lookup.

    Fallback DISPIDs come from the installed public SOLIDWORKS 2025 type library.
    They are used only for the explicitly documented option properties below.
    """
    try:
        setattr(obj, name, value)
    except AttributeError:
        if dispid is None:
            raise
        obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUT, False, value)


def xyz(text):
    try:
        result = [float(v) for v in text.split(",")]
    except (ValueError, AttributeError):
        raise ValueError("coordinate must be x,y,z in millimetres") from None
    if len(result) != 3 or not all(math.isfinite(v) for v in result):
        raise ValueError("coordinate must contain three finite numbers")
    return result


def require_part(bridge):
    model = bridge.model
    if int(val(model, "GetType")) != 1:
        raise MbdError("this command requires an active part document")
    return model


def dimxpert(bridge, create=False):
    model = require_part(bridge)
    config = val(model.ConfigurationManager.ActiveConfiguration, "Name")
    manager = model.Extension.DimXpertManager(config, create)
    if manager is None:
        if create:
            raise MbdError("DimXpert manager is unavailable for this configuration")
        return None
    return manager.DimXpertPart


def dx_annotations(part):
    return list(val(part, "GetAnnotations") or []) if part is not None else []


def annotation_object(dx):
    display = val(dx, "GetDisplayEntity")
    if display is None:
        raise MbdError("DimXpert annotation has no display entity", name=dx.Name)
    try:
        return val(display, "GetAnnotation")
    except (AttributeError, pythoncom.com_error):
        return display


def annotation_row(dx):
    row = {"name": dx.Name, "semantic_type": int(dx.Type)}
    feature = dx.Feature
    if feature is not None:
        row["feature"] = feature.Name
    try:
        an = annotation_object(dx)
        row["display_name"] = val(an, "GetName")
        row["display_type"] = int(val(an, "GetType"))
        row["position_mm"] = [round(v / MM, 6) for v in val(an, "GetPosition")]
        if row["display_type"] == 2:
            tag = val(an, "GetSpecificAnnotation")
            row["datum_text"] = tag.GetTextAtIndex(0)
        if row["display_type"] == 4:
            display = val(an, "GetSpecificAnnotation")
            dimension = display.GetDimension2(0)
            row["display_dimension"] = dimension.FullName
            # Compound hole callouts can share one display dimension. Its value
            # must not be presented as the nominal value of each semantic item.
            row["display_dimension_type"] = int(val(dimension, "GetType"))
            row["tolerance_type"] = int(dimension.Tolerance.Type)
    except (AttributeError, pythoncom.com_error, MbdError) as exc:
        row["display_error"] = str(exc)
    return row


def find_annotation(bridge, name):
    matches = [a for a in dx_annotations(dimxpert(bridge)) if a.Name == name]
    if len(matches) != 1:
        raise MbdError("expected one exact DimXpert annotation name", name=name,
                       matches=len(matches))
    return matches[0]


def nominal_only(annotations):
    seen = set()
    for dx in annotations:
        if not (101 <= int(dx.Type) <= 149 or int(dx.Type) in (220, 221)):
            continue
        an = annotation_object(dx)
        if int(val(an, "GetType")) != 4:
            continue
        dim = val(an, "GetSpecificAnnotation").GetDimension2(0)
        if dim.FullName in seen:
            continue
        seen.add(dim.FullName)
        dim.Tolerance.Type = 0
        if int(dim.Tolerance.Type) != 0:
            raise MbdError("annotation exists but nominal-only display could not be verified",
                           model_may_be_modified=True, name=dx.Name)


def output_path(text, suffixes, overwrite=False):
    path = Path(text).expanduser().resolve()
    if path.suffix.lower() not in suffixes:
        raise MbdError("unexpected output extension", expected=list(suffixes))
    if path.exists() and not overwrite:
        raise MbdError("output exists; choose a new path or pass --overwrite", path=str(path))
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def all_entities(bridge, kind):
    require_part(bridge)
    items = []
    for body in bridge.bodies(kind="all"):
        items.extend(val(body, "GetFaces" if kind == "face" else "GetEdges") or [])
    return items


def persistent_ref(model, entity):
    raw = model.Extension.GetPersistReference3(entity)
    if raw is None:
        raise MbdError("SolidWorks did not return a persistent entity reference")
    return "ref:" + base64.b64encode(bytes(raw)).decode("ascii")


def resolve_entity(bridge, spec):
    model = require_part(bridge)
    if spec.startswith("ref:"):
        try:
            data = base64.b64decode(spec[4:], validate=True)
        except (ValueError, TypeError) as exc:
            raise MbdError("invalid base64 persistent reference") from exc
        error = byref_int()
        obj = model.Extension.GetObjectByPersistReference3(array(pythoncom.VT_UI1, data), error)
        if obj is None or error.value != 0:
            raise MbdError("persistent reference no longer resolves", native_error=error.value)
        return obj
    try:
        kind, number = spec.split(":", 1)
        index = int(number) - 1
    except (ValueError, AttributeError):
        raise MbdError("entity must be face:N, edge:N or ref:BASE64") from None
    if kind not in ("face", "edge") or index < 0:
        raise MbdError("entity indices are one-based: face:1, edge:1")
    items = all_entities(bridge, kind)
    if index >= len(items):
        raise MbdError("entity index is out of range", entity=spec, count=len(items))
    return items[index]


def select_entities(bridge, specs):
    model = require_part(bridge)
    # Resolve every identifier before changing the selection or the model.
    objects = [resolve_entity(bridge, spec) for spec in specs]
    model.ClearSelection2(True)
    for entity in objects:
        data = val(model.SelectionManager, "CreateSelectData")
        if not entity.Select4(True, data):
            model.ClearSelection2(True)
            raise MbdError("SolidWorks refused an entity selection")
    return objects


def cmd_status(bridge, args):
    model = require_part(bridge)
    part = dimxpert(bridge)
    ext = model.Extension
    pdf_data = None
    pdf_error = None
    try:
        pdf_data = val(ext, "GetMBD3DPdfData")
    except pythoncom.com_error as exc:
        pdf_error = str(exc)
    return {"ok": True, "title": val(model, "GetTitle"), "path": val(model, "GetPathName"),
            "configuration": val(model.ConfigurationManager.ActiveConfiguration, "Name"),
            "unsaved_changes": bool(val(model, "GetSaveFlag")),
            "dimxpert_available": part is not None,
            "dimxpert_feature_count": int(val(part, "GetFeatureCount")) if part else 0,
            "dimxpert_annotation_count": int(val(part, "GetAnnotationCount")) if part else 0,
            "annotation_view_count": int(ext.AnnotationViewCount),
            "views_3d": list(val(ext, "Get3DViewNames") or []),
            "pdf_api_available": pdf_data is not None, "pdf_api_error": pdf_error,
            "pdf_license": "not_verified_until_publish",
            "theme": pdf_data.ThemeName if pdf_data else None}


def cmd_annotations(bridge, args):
    rows = [annotation_row(a) for a in dx_annotations(dimxpert(bridge))]
    return {"ok": True, "count": len(rows), "annotations": rows}


def cmd_entities(bridge, args):
    model = require_part(bridge)
    rows = []
    for kind in ([args.kind] if args.kind != "all" else ["face", "edge"]):
        for index, entity in enumerate(all_entities(bridge, kind), 1):
            row = {"id": f"{kind}:{index}", "reference": persistent_ref(model, entity)}
            if kind == "face":
                row["area_mm2"] = float(val(entity, "GetArea")) / MM**2
                surface = val(entity, "GetSurface")
                row["surface"] = "other"
                if val(surface, "IsPlane"):
                    row["surface"] = "plane"
                    p = list(val(surface, "PlaneParams"))
                    row["normal"] = p[:3]
                    row["origin_mm"] = [v / MM for v in p[3:6]]
                elif val(surface, "IsCylinder"):
                    row["surface"] = "cylinder"
                    p = list(val(surface, "CylinderParams"))
                    row["origin_mm"] = [v / MM for v in p[:3]]
                    row["axis"] = p[3:6]
                    row["diameter_mm"] = 2 * p[6] / MM
            else:
                curve = val(entity, "GetCurve")
                row["curve"] = "circle" if val(curve, "IsCircle") else "other"
                if row["curve"] == "circle":
                    p = list(val(curve, "CircleParams"))
                    row["center_mm"] = [v / MM for v in p[:3]]
                    row["axis"] = p[3:6]
                    row["diameter_mm"] = 2 * p[6] / MM
            rows.append(row)
    return {"ok": True, "count": len(rows), "entities": rows,
            "index_scope": "active document and current topology; re-query after geometry changes"}


def semantic_insert(bridge, method, specs, at=None, direction="normal", selector="default"):
    if not specs:
        raise MbdError("at least one entity is required")
    select_entities(bridge, specs)
    model = bridge.model
    try:
        part = dimxpert(bridge, create=True)
        before = {a.Name for a in dx_annotations(part)}
        option = val(part, "GetDimOption")
        put(option, "FeatureSelectorOptions", array(pythoncom.VT_I4, [SELECTORS[selector]] * len(specs)), 262147)
        if at is not None:
            put(option, "TextPosition", array(pythoncom.VT_R8, [v * MM for v in at]), 262145)
        if direction != "normal":
            put(option, "DimensionPositionOption2", {"x": 1, "y": 2, "z": 3}[direction], 262149)
        native_ok = bool(getattr(part, method)(option))
        created = [a for a in dx_annotations(part) if a.Name not in before]
        if not created:
            raise MbdError("DimXpert did not create the requested annotation",
                           native_result=native_ok, created=[a.Name for a in created],
                           model_may_be_modified=bool(created))
        return {"ok": True, "operation": method, "native_result": native_ok,
                "created": [annotation_row(a) for a in created],
                "tolerance_source": "document settings; review before manufacturing"}
    finally:
        model.ClearSelection2(True)


def cmd_dimension(bridge, args):
    count = 1 if args.kind == "size" else 2
    if len(args.entity) != count:
        raise MbdError(f"{args.kind} requires exactly {count} entity selection(s)")
    if args.kind != "basic" and not (args.use_document_tolerances or args.nominal_only):
        raise MbdError("choose --nominal-only or --use-document-tolerances")
    method = {"size": "InsertSizeDimension", "location": "InsertLocationDimension",
              "basic": "InsertBasicDimension", "angle": "InsertAngleDimension"}[args.kind]
    result = semantic_insert(bridge, method, args.entity, args.at, args.direction, args.selector)
    if args.nominal_only:
        nominal_only([find_annotation(bridge, row["name"]) for row in result["created"]])
        result["tolerance_source"] = "nominal only; engineering tolerance review pending"
    return result


def cmd_datum(bridge, args):
    return semantic_insert(bridge, "InsertDatum", [args.entity], args.at, selector=args.selector)


def cmd_auto(bridge, args):
    if not (args.use_document_tolerances or args.nominal_only):
        raise MbdError("automatic dimensioning requires --nominal-only or --use-document-tolerances")
    if len(args.datum) not in (0, 3):
        raise MbdError("provide three --datum faces in primary/secondary/tertiary order, or none")
    model = require_part(bridge)
    select_entities(bridge, args.datum)
    try:
        part = dimxpert(bridge, create=True)
        before = {a.Name for a in dx_annotations(part)}
        if before and not args.allow_existing:
            raise MbdError("existing semantic annotations found; inspect them or pass --allow-existing")
        option = val(part, "GetAutoDimSchemeOption")
        put(option, "PartType", 0 if args.part_type == "prismatic" else 1, 262145)
        put(option, "ToleranceType", 0 if args.tolerance == "plus-minus" else 1, 262146)
        put(option, "PatternType", 0 if args.pattern == "linear" else 1, 262147)
        put(option, "ScopeAllFeature", True, 262149)
        if args.filter:
            put(option, "FeatureFilters", sum(FILTERS[k] for k in set(args.filter)), 262150)
        ok = bool(part.AutoDimensionScheme(option))
        created = [a for a in dx_annotations(part) if a.Name not in before]
        if not created:
            raise MbdError("AutoDimensionScheme produced no verified new annotations",
                           native_result=ok, created=[a.Name for a in created],
                           model_may_be_modified=bool(created))
        if args.nominal_only:
            nominal_only(created)
        return {"ok": True, "native_result": ok, "created_count": len(created),
                "created": [annotation_row(a) for a in created],
                "tolerance_source": "nominal only; review pending" if args.nominal_only else "existing document settings",
                "manufacturing_approval": "requires engineering review"}
    finally:
        model.ClearSelection2(True)


def cmd_tolerance(bridge, args):
    model = require_part(bridge)
    if not all(math.isfinite(v) for v in [args.minus, args.plus]) or args.minus > args.plus:
        raise MbdError("minus and plus must be finite signed deviations with minus <= plus")
    dx = find_annotation(bridge, args.name)
    an = annotation_object(dx)
    if int(val(an, "GetType")) != 4:
        raise MbdError("the selected annotation is not a displayed dimension")
    display = val(an, "GetSpecificAnnotation")
    dim = display.GetDimension2(0)
    sharing = []
    for a in dx_annotations(dimxpert(bridge)):
        aa = annotation_object(a)
        if int(val(aa, "GetType")) == 4:
            dd = val(aa, "GetSpecificAnnotation").GetDimension2(0)
            if dd.FullName == dim.FullName:
                sharing.append(a.Name)
    if len(sharing) != 1:
        raise MbdError("compound callout shares its display dimension; refusing ambiguous tolerance edit",
                       shared_by=sharing)
    angular = int(dx.Type) in (106, 107, 108, 114, 220, 221)
    if angular != (args.units == "degrees"):
        raise MbdError("use --units degrees for angular dimensions, mm for linear dimensions")
    factor = math.pi / 180 if angular else MM
    tol = dim.Tolerance
    tol.Type = 2  # swTolBILAT; nominal dimension and driving geometry are untouched
    if not tol.SetValues(args.minus * factor, args.plus * factor):
        raise MbdError("SolidWorks rejected tolerance values", model_may_be_modified=True)
    return {"ok": True, "name": dx.Name, "units": args.units,
            "minus": float(val(tol, "GetMinValue")) / factor,
            "plus": float(val(tol, "GetMaxValue")) / factor,
            "nominal_geometry_changed": False}


def cmd_gtol(bridge, args):
    if not math.isfinite(args.tolerance) or args.tolerance <= 0:
        raise MbdError("geometric tolerance must be positive and finite")
    if len(args.datum) > 3:
        raise MbdError("at most three datum identifiers are supported")
    model = require_part(bridge)
    units = list(val(model, "GetUnits"))
    if not units or int(units[0]) != 0:  # swMM
        raise MbdError("GD&T text entry currently requires a millimetre document")
    select_entities(bridge, [args.entity])
    try:
        part = dimxpert(bridge, create=True)
        before = {a.Name for a in dx_annotations(part)}
        dx = part.InsertGtol(GTOLS[args.characteristic])
        if dx is None:
            raise MbdError("DimXpert refused the geometric tolerance")
        an = annotation_object(dx)
        gtol = val(an, "GetSpecificAnnotation")
        datum = args.datum + [""] * (3 - len(args.datum))
        ok = gtol.SetFrameValues2(1, format(args.tolerance, ".12g"), "", *datum)
        if not ok:
            raise MbdError("geometric tolerance was inserted but its values were rejected",
                           model_may_be_modified=True, name=dx.Name)
        if args.at is not None:
            if not an.SetPosition2(*[v * MM for v in args.at]):
                raise MbdError("GD&T exists but its requested position was rejected",
                               model_may_be_modified=True, name=dx.Name)
        created = [a.Name for a in dx_annotations(part) if a.Name not in before]
        if not created:
            raise MbdError("no new semantic GD&T annotation was verified", model_may_be_modified=True)
        return {"ok": True, "created": created, "characteristic": args.characteristic,
                "tolerance_mm": args.tolerance, "datums": args.datum}
    finally:
        model.ClearSelection2(True)


def cmd_note(bridge, args):
    model = require_part(bridge)
    if not args.text.strip():
        raise MbdError("note text must not be empty")
    model.ClearSelection2(True)
    if args.entity:
        select_entities(bridge, [args.entity])
    try:
        note = model.InsertNote(args.text)
        if note is None:
            raise MbdError("SolidWorks refused the note")
        an = val(note, "GetAnnotation")
        if not an.SetPosition2(*[v * MM for v in args.at]):
            raise MbdError("note exists but its position was rejected", model_may_be_modified=True)
        return {"ok": True, "annotation": val(an, "GetName"),
                "text": val(note, "GetText"), "position_mm": args.at,
                "semantic_dimension": False}
    finally:
        model.ClearSelection2(True)


def cmd_move(bridge, args):
    dx = find_annotation(bridge, args.name)
    an = annotation_object(dx)
    if not an.SetPosition2(*[v * MM for v in args.at]):
        raise MbdError("SolidWorks refused the annotation position")
    return {"ok": True, "name": dx.Name,
            "position_mm": [v / MM for v in val(an, "GetPosition")]}


def cmd_capture(bridge, args):
    model = require_part(bridge)
    names = list(val(model.Extension, "Get3DViewNames") or [])
    if not args.name.strip() or args.name in names:
        raise MbdError("3D view name must be nonempty and unique", existing=names)
    if args.orientation:
        model.ShowNamedView2("", VIEWS[args.orientation])
    val(model, "ViewZoomtofit2")
    view = val(model.Extension, "Capture3DView")
    if view is None:
        raise MbdError("Capture3DView unavailable; check the loaded SOLIDWORKS MBD add-in and license")
    view.Name = args.name
    val(model.Extension, "Refresh3DViews")
    names = list(val(model.Extension, "Get3DViewNames") or [])
    if args.name not in names:
        raise MbdError("3D view was not found after capture", model_may_be_modified=True)
    return {"ok": True, "name": args.name, "views_3d": names}


def cmd_publish(bridge, args):
    model = require_part(bridge)
    path = output_path(args.out, (".pdf",), args.overwrite)
    data = val(model.Extension, "GetMBD3DPdfData")
    if data is None:
        raise MbdError("MBD 3D PDF data API unavailable")
    theme = Path(args.theme).expanduser().resolve()
    if not theme.is_file():
        raise MbdError("3D PDF theme does not exist", theme=str(theme))
    data.FilePath = str(path)
    data.ThemeName = str(theme)
    data.ViewPdfAfterSaving = False
    data.CreateAttachSTEP242 = bool(args.attach_step242)
    if args.view:
        existing = set(val(model.Extension, "Get3DViewNames") or [])
        missing = set(args.view) - existing
        if missing:
            raise MbdError("unknown captured 3D view", missing=sorted(missing))
        data._FlagAsMethod("SetMoreViews")
        data.SetMoreViews(array(pythoncom.VT_BSTR, args.view))
    if args.standard_view:
        data._FlagAsMethod("SetStandardViews")
        data.SetStandardViews(array(pythoncom.VT_I4, [VIEWS[v] for v in args.standard_view]))
    code = int(model.Extension.PublishTo3DPDF(data))
    if code != 0:
        raise MbdError(PUBLISH_ERRORS.get(code, "unrecognized 3D PDF publish error"), native_code=code)
    if not path.is_file() or path.stat().st_size == 0 or path.read_bytes()[:5] != b"%PDF-":
        raise MbdError("publisher returned success without a valid PDF file", native_code=code)
    return {"ok": True, "path": str(path), "bytes": path.stat().st_size,
            "format": "MBD 3D PDF", "native_code": code}


def cmd_copy(bridge, args):
    model = require_part(bridge)
    original = val(model, "GetPathName")
    dirty_before = bool(val(model, "GetSaveFlag"))
    path = output_path(args.out, (".sldprt",), args.overwrite)
    if original and Path(original).resolve() == path:
        raise MbdError("copy output must differ from the active document's source path")
    errors, warnings = byref_int(), byref_int()
    ok = model.SaveAs4(str(path), 0, 1 | 2, errors, warnings)
    if not ok or errors.value != 0 or not path.is_file() or path.stat().st_size == 0:
        raise MbdError("SaveAs4 copy failed", native_errors=errors.value, native_warnings=warnings.value)
    if val(model, "GetPathName") != original:
        raise MbdError("active document path unexpectedly changed while saving a copy",
                       model_may_be_modified=True, output=str(path))
    return {"ok": True, "path": str(path), "source_path": original,
            "native_errors": errors.value, "native_warnings": warnings.value,
            "unsaved_before": dirty_before, "unsaved_after": bool(val(model, "GetSaveFlag"))}


HANDLERS = {"status": cmd_status, "entities": cmd_entities, "annotations": cmd_annotations,
            "dimension": cmd_dimension, "datum": cmd_datum, "auto": cmd_auto,
            "tolerance": cmd_tolerance, "gtol": cmd_gtol, "note": cmd_note,
            "move": cmd_move, "capture": cmd_capture, "publish": cmd_publish, "copy": cmd_copy}


def run(bridge, args):
    try:
        return HANDLERS[args.mbd_action](bridge, args)
    except MbdError as exc:
        return {"ok": False, "error": str(exc), **exc.details}


def add_parser(subparsers):
    root = subparsers.add_parser("mbd", help="DimXpert semantic PMI, 3D views and MBD publishing")
    sub = root.add_subparsers(dest="mbd_action", required=True)
    sub.add_parser("status", help="read current MBD capability and annotation counts")
    sub.add_parser("annotations", help="list semantic DimXpert annotations")
    p = sub.add_parser("entities", help="list exact geometric entities and persistent references")
    p.add_argument("--kind", choices=["face", "edge", "all"], default="face")
    p = sub.add_parser("dimension", help="insert an attached semantic DimXpert dimension")
    p.add_argument("--kind", choices=["size", "location", "basic", "angle"], required=True)
    p.add_argument("--entity", action="append", required=True)
    p.add_argument("--at", type=xyz)
    p.add_argument("--direction", choices=["normal", "x", "y", "z"], default="normal")
    p.add_argument("--selector", choices=SELECTORS, default="default")
    tol_group = p.add_mutually_exclusive_group()
    tol_group.add_argument("--use-document-tolerances", action="store_true")
    tol_group.add_argument("--nominal-only", action="store_true")
    p = sub.add_parser("datum", help="insert a semantic datum; SolidWorks assigns its identifier")
    p.add_argument("--entity", required=True)
    p.add_argument("--at", type=xyz)
    p.add_argument("--selector", choices=SELECTORS, default="default")
    p = sub.add_parser("auto", help="generate a DimXpert dimension scheme from document settings")
    p.add_argument("--part-type", choices=["prismatic", "turned"], default="prismatic")
    p.add_argument("--tolerance", choices=["plus-minus", "geometric"], default="plus-minus")
    p.add_argument("--pattern", choices=["linear", "polar"], default="linear")
    p.add_argument("--filter", action="append", choices=FILTERS)
    p.add_argument("--datum", action="append", default=[])
    tol_group = p.add_mutually_exclusive_group()
    tol_group.add_argument("--use-document-tolerances", action="store_true")
    tol_group.add_argument("--nominal-only", action="store_true")
    p.add_argument("--allow-existing", action="store_true")
    p = sub.add_parser("tolerance", help="set signed deviations on a single, unambiguous display dimension")
    p.add_argument("--name", required=True)
    p.add_argument("--minus", type=float, required=True)
    p.add_argument("--plus", type=float, required=True)
    p.add_argument("--units", choices=["mm", "degrees"], default="mm")
    p = sub.add_parser("gtol", help="insert a semantic geometric tolerance in a millimetre document")
    p.add_argument("--entity", required=True)
    p.add_argument("--characteristic", choices=GTOLS, required=True)
    p.add_argument("--tolerance", type=float, required=True)
    p.add_argument("--datum", action="append", default=[])
    p.add_argument("--at", type=xyz)
    p = sub.add_parser("note", help="insert a model note (not a semantic dimension)")
    p.add_argument("--text", required=True)
    p.add_argument("--at", type=xyz, required=True)
    p.add_argument("--entity")
    p = sub.add_parser("move", help="reposition an existing semantic annotation")
    p.add_argument("--name", required=True)
    p.add_argument("--at", type=xyz, required=True)
    p = sub.add_parser("capture", help="capture an MBD 3D view; requires MBD add-in/license")
    p.add_argument("--name", required=True)
    p.add_argument("--orientation", choices=VIEWS)
    p = sub.add_parser("publish", help="publish genuine MBD 3D PDF using an installed PDF theme")
    p.add_argument("--out", required=True)
    p.add_argument("--theme", required=True)
    p.add_argument("--view", action="append", default=[])
    p.add_argument("--standard-view", choices=VIEWS, action="append", default=[])
    p.add_argument("--attach-step242", action="store_true")
    p.add_argument("--overwrite", action="store_true")
    p = sub.add_parser("copy", help="save a part copy without overwriting or renaming its source")
    p.add_argument("--out", required=True)
    p.add_argument("--overwrite", action="store_true")
