"""Prototype RGB tracing in the existing OSGeo4W runtime, without network access."""
import json
import math
import os
from pathlib import Path
import sys

os.environ['PROJ_NETWORK'] = 'OFF'

import numpy as np
from osgeo import gdal, ogr, osr
from scipy import ndimage as ndi
from shapely import from_wkb, line_merge, set_precision, unary_union

CORE_PIXELS = 1536
PREVIEW_PIXELS = 2200


def polygon(points):
    if len(points) < 3 or not all(math.isfinite(value) for point in points for value in point):
        raise ValueError('AOI needs at least three finite XY vertices.')
    ring = ogr.Geometry(ogr.wkbLinearRing)
    for x, y in [*points, points[0]]:
        ring.AddPoint_2D(x, y)
    area = ogr.Geometry(ogr.wkbPolygon)
    area.AddGeometry(ring)
    if not area.IsValid() or area.GetArea() <= 0:
        raise ValueError('AOI needs a simple polygon with positive area.')
    return area


def warp_geometry(area, source, target):
    result = area.Clone()
    result.Transform(osr.CoordinateTransformation(source, target))
    return result


def raster_window(dataset, area):
    gt = dataset.GetGeoTransform(can_return_null=True)
    if gt is None or len(dataset.GetGCPs()):
        raise ValueError('A GeoTIFF with an affine georeference is required.')
    inv = gdal.InvGeoTransform(gt)
    left, right, bottom, top = area.GetEnvelope()
    corners = [gdal.ApplyGeoTransform(inv, x, y) for x in (left, right) for y in (bottom, top)]
    cols, rows = zip(*corners)
    x0, y0 = max(0, math.floor(min(cols)) - 32), max(0, math.floor(min(rows)) - 32)
    x1 = min(dataset.RasterXSize, math.ceil(max(cols)) + 32)
    y1 = min(dataset.RasterYSize, math.ceil(max(rows)) + 32)
    width, height = x1 - x0, y1 - y0
    if width < 4 or height < 4:
        raise ValueError('The AOI does not overlap enough source imagery.')
    return x0, y0, width, height


def window_transform(gt, window):
    x, y = gdal.ApplyGeoTransform(gt, *window[:2])
    return x, gt[1], gt[2], y, gt[4], gt[5]


def window_polygon(gt, x0, y0, x1, y1):
    return polygon([gdal.ApplyGeoTransform(gt, x, y)
                    for x, y in ((x0, y0), (x1, y0), (x1, y1), (x0, y1))])


def read_rgb(dataset, window):
    bands = rgb_bands(dataset)
    valid = np.logical_and.reduce([band.GetMaskBand().ReadAsArray(*window) != 0 for band in bands])
    rgb = np.stack([band.ReadAsArray(*window) for band in bands], axis=-1)
    return rgb, valid


def rgb_bands(dataset):
    band_indices = {dataset.GetRasterBand(i).GetColorInterpretation(): i
                    for i in range(1, dataset.RasterCount + 1)}
    colors = (gdal.GCI_RedBand, gdal.GCI_GreenBand, gdal.GCI_BlueBand)
    if not all(color in band_indices for color in colors):
        raise ValueError('The offline prototype needs an RGB GeoTIFF with labeled color bands.')
    bands = [dataset.GetRasterBand(band_indices[color]) for color in colors]
    if any(band.DataType != gdal.GDT_Byte for band in bands):
        raise ValueError('The prototype expects 8-bit RGB imagery.')
    return bands


def surface_masks(rgb, valid, pixel_m):
    gray = ndi.median_filter((rgb.sum(axis=2, dtype=np.uint16) // 3).astype(np.uint8), size=3)
    chroma = ndi.median_filter(rgb.max(axis=2) - rgb.min(axis=2), size=3)
    neutral = (chroma <= 28) & valid
    paved = neutral & (gray >= 65) & (gray <= 229)
    # Require a locally consistent, broad surface. A stripe, isolated asphalt-colored
    # pixels, or a car cannot seed a pavement region by itself.
    support = local_fraction(paved, 1.0, pixel_m) >= 0.63
    road_core = ndi.distance_transform_edt(support) * pixel_m >= 1.15
    road = (near(road_core, 1.40, pixel_m) & (support | paved)) & valid
    road = keep_regions(road, 12, pixel_m)
    # Remove enclosed vehicle and shadow holes while leaving elongated islands
    # and gaps connected to the road exterior.
    holes = ndi.binary_fill_holes(road) & ~road & valid
    hole_labels, _ = ndi.label(holes)
    hole_sizes = np.bincount(hole_labels.ravel())
    for i, box in enumerate(ndi.find_objects(hole_labels), 1):
        if box is None or hole_sizes[i] * pixel_m**2 > 32:
            continue
        short, long = sorted((axis.stop - axis.start) * pixel_m for axis in box)
        if short <= 5.5 and long <= 9:
            road[box] |= hole_labels[box] == i
    outside_road = ~near(road, 0.35, pixel_m)
    concrete = neutral & (gray >= 132) & (gray <= 233) & outside_road
    # Sidewalk candidates use a smooth local image texture in addition to color.
    # This helps reject granular surfaces such as railroad ballast.
    texture_size = max(3, round(0.50 / pixel_m) | 1)
    luminance = gray.astype(np.float32)
    mean = ndi.uniform_filter(luminance, texture_size)
    variance = ndi.uniform_filter(luminance ** 2, texture_size) - mean ** 2
    concrete &= variance <= 81
    concrete = (local_fraction(concrete, 0.48, pixel_m) >= 0.70) & valid & outside_road
    labels, _ = ndi.label(concrete)
    sidewalks = np.zeros_like(valid)
    for i, box in enumerate(ndi.find_objects(labels), 1):
        if box is None or math.hypot(*(s.stop - s.start for s in box)) * pixel_m < 4.5:
            continue
        component = labels[box] == i
        if component.sum() * pixel_m**2 < 2.5:
            continue
        radius = ndi.distance_transform_edt(np.pad(component, 1))[1:-1, 1:-1].max() * pixel_m
        if 0.40 <= radius <= 1.85:
            sidewalks[box] |= component

    # Curb evidence has to be outside and close to the paved region. In-lane paint
    # is deliberately excluded, even where its image contrast is very strong.
    ridge_size = max(3, min(31, round(0.50 / pixel_m) | 1))
    bright_ridge = gray.astype(np.int16) - ndi.grey_opening(gray, size=ridge_size) >= 15
    curb = neutral & (gray >= 125) & bright_ridge & ~road & ~sidewalks & near(road, 0.60, pixel_m)
    curb = keep_regions(curb, 0.35, pixel_m)
    return {'PAVEMENT': road, 'CURB': curb, 'SIDEWALK': sidewalks}


def local_fraction(mask, width_m, pixel_m):
    size = max(1, round(width_m / pixel_m) | 1)
    return ndi.uniform_filter(mask.astype(np.float32), size=size, mode='constant')


def near(mask, distance_m, pixel_m):
    if not mask.any():
        return mask.copy()
    return ndi.distance_transform_edt(~mask) * pixel_m <= distance_m


def keep_regions(mask, min_area_m2, pixel_m):
    labels, _ = ndi.label(mask)
    keep = np.bincount(labels.ravel()) * pixel_m**2 >= min_area_m2
    keep[0] = False
    return keep[labels]


def smoothed_line(edge, pixel_size, source_m):
    # A single, displacement-limited pass on evenly spaced samples avoids altering
    # the endpoints. Leave distinct corners on long, straight adjoining segments.
    line = edge.Simplify(pixel_size * 0.60)
    points = np.asarray(line.GetPoints(), dtype=float)[:, :2]
    if len(points) < 3:
        return line
    segments = np.diff(points, axis=0)
    lengths = np.linalg.norm(segments, axis=1)
    station = np.r_[0.0, np.cumsum(lengths)]
    step = max(pixel_size, 0.25 / source_m)
    if station[-1] < 3 * step:
        return line
    long_sides = (lengths[:-1] > 3 * step) & (lengths[1:] > 3 * step)
    bends = (segments[:-1] * segments[1:]).sum(axis=1) < 0.82 * lengths[:-1] * lengths[1:]
    fixed = station[1:-1][long_sides & bends]
    samples = np.unique(np.r_[np.linspace(0, station[-1], math.ceil(station[-1] / step) + 1), fixed])
    coordinates = np.column_stack([np.interp(samples, station, axis) for axis in points.T])
    shift = (coordinates[:-2] + coordinates[2:] - 2 * coordinates[1:-1]) / 4
    shift[np.isin(samples[1:-1], fixed)] = 0
    move_limit = min(pixel_size, 0.20 / source_m)
    scales = move_limit / np.maximum(move_limit, np.linalg.norm(shift, axis=1))
    coordinates[1:-1] += shift * scales[:, None]
    result = ogr.Geometry(ogr.wkbLineString)
    for x, y in coordinates:
        result.AddPoint_2D(x, y)
    return result.Simplify(pixel_size * 0.30)


def boundaries(mask, gt, minimum_area):
    raster = gdal.GetDriverByName('MEM').Create('', mask.shape[1], mask.shape[0], 1)
    raster.SetGeoTransform(gt)
    band = raster.GetRasterBand(1)
    band.WriteArray(mask.astype(np.uint8))
    vectors = ogr.GetDriverByName('MEM').CreateDataSource('')
    layer = vectors.CreateLayer('mask', geom_type=ogr.wkbPolygon)
    gdal.Polygonize(band, band, layer, -1, [])
    for feature in layer:
        shape = feature.GetGeometryRef()
        if shape.GetArea() >= minimum_area:
            yield shape.MakeValid().Boundary()


def line_parts(geometry):
    if geometry is None or geometry.IsEmpty():
        return
    if geometry.GetGeometryName() == 'LINESTRING':
        yield geometry
    else:
        for i in range(geometry.GetGeometryCount()):
            yield from line_parts(geometry.GetGeometryRef(i))


def open_aerial(path):
    # Embedded GeoTIFF positioning is independent of Raster Manager placement overrides.
    dataset = gdal.OpenEx(path, gdal.OF_RASTER | gdal.OF_READONLY, allowed_drivers=['GTiff'],
                          open_options=['GEOREF_SOURCES=INTERNAL'])
    source = dataset.GetSpatialRef()
    if source is None or not source.IsProjected():
        raise ValueError('The GeoTIFF needs an embedded projected coordinate system.')
    source.SetAxisMappingStrategy(osr.OAMS_TRADITIONAL_GIS_ORDER)
    rgb_bands(dataset)
    gt = dataset.GetGeoTransform(can_return_null=True)
    if gt is None or len(dataset.GetGCPs()) or gdal.InvGeoTransform(gt) is None:
        raise ValueError('The GeoTIFF needs an invertible embedded affine georeference.')
    return dataset, source, gt


def choose_aerial(settings, area, target):
    # The SDK host still sends one explicitly chosen image. The VBA host sends its attachments.
    if 'image' in settings:
        path = settings['image']
        dataset, source, _ = open_aerial(path)
        return path, dataset, source
    best = None
    rejected = []
    for path in settings['images']:
        try:
            dataset, source, gt = open_aerial(path)
            width, height = dataset.RasterXSize, dataset.RasterYSize
            corners = [(0, 0), (width, 0), (width, height), (0, height)]
            # Project intermediate edge points as well as corners across different CRSs.
            pixels = [(x + (xx - x) * i / 16, y + (yy - y) * i / 16)
                      for (x, y), (xx, yy) in zip(corners, corners[1:] + corners[:1]) for i in range(16)]
            outline = polygon([gdal.ApplyGeoTransform(gt, x, y) for x, y in pixels])
            overlap = warp_geometry(outline, source, target).Intersection(area).GetArea()
            if overlap <= 0:
                continue
            pixel_area = abs(gt[1] * gt[5] - gt[2] * gt[4]) * source.GetLinearUnits() ** 2
            rank = (round(overlap / area.GetArea(), 10), -pixel_area)
            if best is None or rank > best[0]:
                best = (rank, path, dataset, source)
        except (RuntimeError, ValueError) as error:
            rejected.append(f'{Path(path).name}: {error}')
    if best is not None:
        return best[1:]
    detail = '\nSkipped attachments: ' + '\n'.join(rejected[:3]) if rejected else ''
    raise ValueError('No supported attached aerial overlaps the AOI in the confirmed DGN coordinate system.' + detail)


def trace_windows(dataset, window, gt, source_area, source, target, area, pixel_m):
    x0, y0, width, height = window
    x1, y1 = x0 + width, y0 + height
    # Include source context around every tile core, including at the AOI extent.
    # The halo exceeds the sidewalk-width and curb-neighborhood checks.
    pad = max(32, min(CORE_PIXELS, math.ceil(4 / pixel_m) + 6))
    by_kind = {'PAVEMENT': [], 'CURB': [], 'SIDEWALK': []}
    source_m = source.GetLinearUnits()
    covered_area = 0.0
    for y in range(y0, y1, CORE_PIXELS):
        for x in range(x0, x1, CORE_PIXELS):
            right, bottom = min(x + CORE_PIXELS, x1), min(y + CORE_PIXELS, y1)
            core = window_polygon(gt, x, y, right, bottom).Intersection(source_area)
            if core.GetArea() <= 0:
                continue
            left_read, top_read = max(0, x - pad), max(0, y - pad)
            read_window = (left_read, top_read, min(dataset.RasterXSize, right + pad) - left_read,
                           min(dataset.RasterYSize, bottom + pad) - top_read)
            tile_gt = window_transform(gt, read_window)
            rgb, valid = read_rgb(dataset, read_window)
            coverage = valid_area(valid, tile_gt).Intersection(core)
            if coverage.GetArea() <= 0:
                continue
            covered_area += warp_geometry(coverage, source, target).Intersection(area).GetArea()
            for kind, mask in surface_masks(rgb, valid, pixel_m).items():
                minimum_area = {'PAVEMENT': 6, 'SIDEWALK': 2, 'CURB': 0.20}[kind] / source_m ** 2
                for edge in boundaries(mask, tile_gt, minimum_area):
                    # Extract edges before clipping to the non-overlapping tile cores.
                    # Clipping the masks first would trace the processing tile boundaries.
                    by_kind[kind].extend(from_wkb(bytes(line.ExportToWkb()))
                                         for line in line_parts(edge.Intersection(coverage)))
    return by_kind, min(1.0, covered_area / area.GetArea())


def review_image(dataset, window, job):
    from PIL import Image

    _, _, width, height = window
    scale = min(1, PREVIEW_PIXELS / max(width, height))
    out_width, out_height = max(1, round(scale * width)), max(1, round(scale * height))
    preview = np.stack([band.ReadAsArray(*window, buf_xsize=out_width, buf_ysize=out_height,
                                        resample_alg=gdal.GRIORA_Bilinear) for band in rgb_bands(dataset)], axis=-1)
    Image.fromarray(preview).save(job / 'preview.png')
    return out_width / width, out_height / height


def run(job):
    gdal.UseExceptions()
    ogr.UseExceptions()
    osr.UseExceptions()
    settings = json.loads((job / 'request.json').read_text(encoding='utf-8-sig'))
    target = osr.SpatialReference()
    target.ImportFromEPSG(int(settings['epsg']))
    if not target.IsProjected():
        raise ValueError('The DGN needs a projected coordinate system.')
    target.SetAxisMappingStrategy(osr.OAMS_TRADITIONAL_GIS_ORDER)
    model_m = target.GetLinearUnits()
    if not math.isclose(model_m, settings['metres_per_unit'], rel_tol=0, abs_tol=1e-10):
        raise ValueError('EPSG linear units do not match the DGN master units.')
    area = polygon(settings['aoi'])
    path, dataset, source = choose_aerial(settings, area, target)
    source_area = warp_geometry(area, target, source)
    window = raster_window(dataset, source_area)
    gt = dataset.GetGeoTransform()
    pixel_size = math.sqrt(abs(gt[1] * gt[5] - gt[2] * gt[4]))
    pixel_m = pixel_size * source.GetLinearUnits()
    by_kind, covered = trace_windows(dataset, window, gt, source_area, source, target, area, pixel_m)
    if covered == 0:
        raise ValueError(f'{Path(path).name} has no usable RGB imagery inside this AOI.')
    scale_x, scale_y = review_image(dataset, window, job)
    inv = gdal.InvGeoTransform(window_transform(gt, window))
    back_to_source = osr.CoordinateTransformation(target, source)

    def to_preview(x, y):
        px, py = gdal.ApplyGeoTransform(inv, x, y)
        return px * scale_x, py * scale_y

    candidates = []
    for kind, lines in by_kind.items():
        if not lines:
            continue
        # Rejoin matching seam endpoints, snapping only far below one image pixel.
        joined = line_merge(unary_union(set_precision(lines, pixel_size * 1e-6)))
        for edge in line_parts(ogr.CreateGeometryFromWkb(joined.wkb)):
            projected = warp_geometry(smoothed_line(edge, pixel_size, source.GetLinearUnits()), source, target).Intersection(area)
            for part in line_parts(projected):
                minimum_length = {'PAVEMENT': 5.0, 'CURB': 2.5, 'SIDEWALK': 4.0}[kind]
                if part.Length() * model_m >= minimum_length:
                    points = [[p[0], p[1]] for p in part.GetPoints()]
                    for offset in range(0, len(points) - 1, 3999):
                        xy = points[offset:offset + 4000]
                        pixels = [to_preview(*back_to_source.TransformPoint(x, y)[:2]) for x, y in xy]
                        candidates.append({'kind': kind, 'xy': xy, 'pixels': pixels})
    ring = source_area.GetGeometryRef(0)
    outline = [to_preview(p[0], p[1]) for p in ring.GetPoints()]
    (job / 'preview.json').write_text(json.dumps({'candidates': candidates, 'outline': outline, 'pixel_m': pixel_m,
                                                 'image_name': Path(path).name, 'usable_coverage': covered}), encoding='utf-8')


def valid_area(valid, gt):
    raster = gdal.GetDriverByName('MEM').Create('', valid.shape[1], valid.shape[0], 1)
    raster.SetGeoTransform(gt)
    band = raster.GetRasterBand(1)
    band.WriteArray(ndi.binary_erosion(valid, iterations=2).astype(np.uint8))
    vectors = ogr.GetDriverByName('MEM').CreateDataSource('')
    layer = vectors.CreateLayer('coverage', geom_type=ogr.wkbPolygon)
    gdal.Polygonize(band, band, layer, -1, [])
    coverage = ogr.Geometry(ogr.wkbMultiPolygon)
    for feature in layer:
        coverage.AddGeometry(feature.GetGeometryRef())
    return coverage.MakeValid()


if __name__ == '__main__':
    try:
        run(Path(sys.argv[1]))
    except (ValueError, RuntimeError) as error:
        sys.exit(str(error))
