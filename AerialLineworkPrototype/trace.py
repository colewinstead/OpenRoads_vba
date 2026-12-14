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
    if width * height > 6_000_000:
        raise ValueError('Select a smaller AOI. This prototype processes up to six million source pixels at a time.')
    x, y = gdal.ApplyGeoTransform(gt, x0, y0)
    return (x0, y0, width, height), (x, gt[1], gt[2], y, gt[4], gt[5])


def read_rgb(dataset, window):
    band_indices = {dataset.GetRasterBand(i).GetColorInterpretation(): i
                    for i in range(1, dataset.RasterCount + 1)}
    colors = (gdal.GCI_RedBand, gdal.GCI_GreenBand, gdal.GCI_BlueBand)
    if not all(color in band_indices for color in colors):
        raise ValueError('The offline prototype needs an RGB GeoTIFF with labeled color bands.')
    bands = [dataset.GetRasterBand(band_indices[color]) for color in colors]
    if any(band.DataType != gdal.GDT_Byte for band in bands):
        raise ValueError('The prototype expects 8-bit RGB imagery.')
    valid = np.logical_and.reduce([band.GetMaskBand().ReadAsArray(*window) != 0 for band in bands])
    rgb = np.stack([band.ReadAsArray(*window) for band in bands], axis=-1)
    return rgb, valid


def surface_masks(rgb, valid, pixel_m):
    # These thresholds are experimental image cues. They carry no survey accuracy claim.
    gray = ndi.median_filter(rgb.mean(axis=2).astype(np.uint8), size=3)
    chroma = rgb.max(axis=2) - rgb.min(axis=2)
    neutral = (ndi.median_filter(chroma, size=3) <= 30) & valid
    road = ndi.binary_opening(ndi.binary_closing(neutral & (gray >= 48) & (gray <= 149)))
    concrete = ndi.binary_opening(ndi.binary_closing(neutral & (gray >= 150))) & valid
    # Elongated narrow bright components are candidates for sidewalk. Small and broad
    # components are excluded. Curb candidates also need proximity to pavement.
    labels, _ = ndi.label(concrete)
    sidewalks = np.zeros_like(valid)
    for i, box in enumerate(ndi.find_objects(labels), 1):
        if box is None or max(s.stop - s.start for s in box) * pixel_m < 3:
            continue
        component = labels[box] == i
        radius = ndi.distance_transform_edt(np.pad(component, 1))[1:-1, 1:-1].max() * pixel_m
        if 0.40 <= radius <= 2.0 and component.sum() * pixel_m**2 >= 2.0:
            sidewalks[box] |= component
    road_distance = ndi.distance_transform_edt(~road) * pixel_m if road.any() else np.full(road.shape, np.inf)
    bright_ridge = gray.astype(np.int16) - ndi.grey_opening(gray, size=(5, 5)) >= 20
    curb = (concrete & ~sidewalks & bright_ridge & (road_distance > 0) & (road_distance <= 0.8))
    return {'PAVEMENT': road & valid, 'CURB': curb, 'SIDEWALK': sidewalks}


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


def run(job):
    gdal.UseExceptions()
    ogr.UseExceptions()
    osr.UseExceptions()
    # Read embedded GeoTIFF positioning only, independent of the DGN attachment settings.
    settings = json.loads((job / 'request.json').read_text(encoding='utf-8-sig'))
    dataset = gdal.OpenEx(settings['image'], gdal.OF_RASTER | gdal.OF_READONLY,
                          allowed_drivers=['GTiff'], open_options=['GEOREF_SOURCES=INTERNAL'])
    target = osr.SpatialReference()
    target.ImportFromEPSG(int(settings['epsg']))
    source = dataset.GetSpatialRef()
    if source is None or not source.IsProjected() or not target.IsProjected():
        raise ValueError('Both the GeoTIFF and the DGN need a projected coordinate system.')
    for reference in (source, target):
        reference.SetAxisMappingStrategy(osr.OAMS_TRADITIONAL_GIS_ORDER)
    model_m = target.GetLinearUnits()
    if not math.isclose(model_m, settings['metres_per_unit'], rel_tol=0, abs_tol=1e-10):
        raise ValueError('EPSG linear units do not match the DGN master units.')
    area = polygon(settings['aoi'])
    source_area = warp_geometry(area, target, source)
    window, gt = raster_window(dataset, source_area)
    rgb, valid = read_rgb(dataset, window)
    pixel_size = math.sqrt(abs(gt[1] * gt[5] - gt[2] * gt[4]))
    pixel_m = pixel_size * source.GetLinearUnits()
    masks = surface_masks(rgb, valid, pixel_m)
    inv = gdal.InvGeoTransform(gt)
    back_to_source = osr.CoordinateTransformation(target, source)
    # Clip to the interior of valid imagery as well as the actual model AOI so
    # a raster or NoData border does not become a proposed feature.
    coverage = valid_area(valid, gt)
    candidates = []
    for kind, mask in masks.items():
        min_area = {'PAVEMENT': 6, 'SIDEWALK': 2, 'CURB': 0.20}[kind]
        for edge in boundaries(mask, gt, min_area / source.GetLinearUnits() ** 2):
            edge = edge.Simplify(pixel_size * 0.65).Intersection(coverage)
            projected = warp_geometry(edge, source, target).Intersection(area)
            for part in line_parts(projected):
                if part.Length() * model_m < 1.5:
                    continue
                xy = [[p[0], p[1]] for p in part.GetPoints()]
                if len(xy) > 4000 or len(candidates) >= 1500:
                    raise ValueError('Too much candidate linework. Run the prototype on a smaller AOI.')
                pixels = [gdal.ApplyGeoTransform(inv, *back_to_source.TransformPoint(x, y)[:2]) for x, y in xy]
                candidates.append({'kind': kind, 'xy': xy, 'pixels': pixels})
    from PIL import Image

    Image.fromarray(rgb).save(job / 'preview.png')
    ring = source_area.GetGeometryRef(0)
    outline = [gdal.ApplyGeoTransform(inv, p[0], p[1]) for p in ring.GetPoints()]
    (job / 'preview.json').write_text(json.dumps({'candidates': candidates, 'outline': outline,
                                                 'pixel_m': pixel_m}), encoding='utf-8')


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
    run(Path(sys.argv[1]))
