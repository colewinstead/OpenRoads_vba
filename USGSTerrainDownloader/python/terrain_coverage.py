"""Check whether a catalog DEM has any usable native pixels in the AOI."""
import math
from urllib.parse import urlencode

from pyproj import CRS
from pyproj.exceptions import ProjError

from crs_utils import require, transformer
from terrain_processor import gis
from usgs_client import source_cache_path, verified_source_receipt


def remote_dem_path(url):
    # Skip directory listings and sidecar requests, and read only TIFF blocks needed by the AOI.
    return "/vsicurl?" + urlencode({"url": url, "empty_dir": "yes", "unsafessl": "no"})


def has_aoi_elevations(ds, boundary, check):
    gdal, ogr, osr, np = gis()
    require(ds.RasterCount == 1 and ds.GetProjection(), "Coverage needs a single-band GeoTIFF with a CRS.")
    gt = ds.GetGeoTransform(can_return_null=True)
    require(gt and all(math.isfinite(value) for value in gt)
            and gt[1] > 0 and gt[5] < 0 and gt[2] == gt[4] == 0, "Coverage needs a north-up DEM.")
    source_crs = CRS.from_wkt(ds.GetProjection()).to_2d()
    to_source = transformer(boundary["crs_wkt"], source_crs)
    xs, ys = to_source.transform(*zip(*boundary["ring"]), errcheck=True)
    polygon = ogr.Geometry(ogr.wkbPolygon)
    ring = ogr.Geometry(ogr.wkbLinearRing)
    for x, y in zip(xs, ys):
        ring.AddPoint_2D(x, y)
    polygon.AddGeometry(ring)
    require(polygon.IsValid(), "Boundary is invalid in the DEM coordinate system.")

    left = max(0, math.floor((min(xs) - gt[0]) / gt[1]))
    right = min(ds.RasterXSize, math.ceil((max(xs) - gt[0]) / gt[1]))
    top = max(0, math.floor((max(ys) - gt[3]) / gt[5]))
    bottom = min(ds.RasterYSize, math.ceil((min(ys) - gt[3]) / gt[5]))
    if left >= right or top >= bottom:
        return False

    srs = osr.SpatialReference()
    srs.ImportFromWkt(source_crs.to_wkt())
    srs.SetAxisMappingStrategy(osr.OAMS_TRADITIONAL_GIS_ORDER)
    memory = ogr.GetDriverByName("MEM") or ogr.GetDriverByName("Memory")
    shapes = memory.CreateDataSource("")
    layer = shapes.CreateLayer("aoi", srs, ogr.wkbPolygon)
    feature = ogr.Feature(layer.GetLayerDefn())
    feature.SetGeometry(polygon)
    layer.CreateFeature(feature)

    band = ds.GetRasterBand(1)
    require(not gdal.DataTypeIsComplex(band.DataType), "Coverage needs a real-valued DEM.")
    nodata = band.GetNoDataValue()
    valid_mask = None if band.GetMaskFlags() & gdal.GMF_ALL_VALID else band.GetMaskBand()
    driver = gdal.GetDriverByName("MEM")
    for y in range(top, bottom, 512):
        for x in range(left, right, 512):
            check()
            width, height = min(512, right - x), min(512, bottom - y)
            with driver.Create("", width, height, 1, gdal.GDT_Byte) as mask:
                mask.SetGeoTransform((gt[0] + x * gt[1], gt[1], 0, gt[3] + y * gt[5], 0, gt[5]))
                mask.SetSpatialRef(srs)
                # A small or narrow AOI can overlap valid cells without containing their centers.
                result = gdal.RasterizeLayer(mask, [1], layer, burn_values=[1], options=["ALL_TOUCHED=TRUE"])
                require(result == gdal.CE_None, "Could not rasterize the boundary for the coverage check.")
                inside = mask.ReadAsArray() != 0
            if inside.any():
                values = band.ReadAsArray(x, y, width, height)
                valid = inside & np.isfinite(values)
                if nodata is not None:
                    valid &= values != nodata
                if valid_mask is not None and valid.any():
                    valid &= valid_mask.ReadAsArray(x, y, width, height) != 0
                if valid.any():
                    return True
    return False


def filter_dem_products(products, boundary, originals, check, progress):
    if not products:
        return [], []
    gdal, _, _, _ = gis()
    covered, excluded = [], []
    # The worker uses the Windows trust store for remote TIFF reads.
    http = {"GDAL_HTTP_USE_CAPI_STORE": "YES", "GDAL_HTTP_CONNECTTIMEOUT": "8", "GDAL_HTTP_TIMEOUT": "15",
            "GDAL_HTTP_MAX_RETRY": "1", "GDAL_HTTP_RETRY_DELAY": "1", "GDAL_HTTP_NETRC": "NO"}
    with gdal.config_options(http):
        for index, product in enumerate(products, 1):
            check()
            progress(f"Checking DEM coverage {index}/{len(products)}: {product['title']}")
            try:
                path = source_cache_path(product, originals)
                if verified_source_receipt(path, product["url"], check) is None:
                    path = remote_dem_path(product["url"])
                source = gdal.OpenEx(str(path), gdal.OF_RASTER, allowed_drivers=["GTiff"])
                require(source is not None, "Could not open the GeoTIFF.")
                with source as ds:
                    has_data = has_aoi_elevations(ds, boundary, check)
            except InterruptedError:
                raise
            except (OSError, RuntimeError, ValueError, ProjError) as error:
                excluded.append({"id": product["id"], "title": product["title"],
                                 "coverage": "unverified", "detail": str(error)})
            else:
                if has_data:
                    covered.append(product)
                else:
                    excluded.append({"id": product["id"], "title": product["title"], "coverage": "no_data"})
    return covered, excluded
