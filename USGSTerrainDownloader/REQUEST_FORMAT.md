# Worker request format (schema 1)

The VBA form creates these files automatically. Paths below are examples to adapt,
not a source-CRS declaration for your project. Each request belongs in a newly
created, writable run folder. Do not reuse a completed output folder.

## Search

```json
{
  "schema_version": 1,
  "action": "search",
  "source_crs": "EPSG:26916",
  "master_unit": "m",
  "crs_confirmed": false,
  "coordinates_are_grid": false,
  "boundary": [[300000,3700000],[300020,3700000],[300020,3700020],[300000,3700020]],
  "dataset": "dem1m",
  "python_executable": "C:\\OSGeo4W\\bin\\python.exe",
  "environment_file": "C:\\terrain-config\\runtime-environment.json"
}
```

The boundary above is **synthetic**. Both confirmation flags must remain false
until the actual project mapping has been verified. `boundary` is XY in DGN
master units; `source_crs` is the native projected grid definition. Accepted unit
keys are `m`, `ft` (international), `us-ft`. The ring can be open or explicitly
closed; at least three distinct vertices are required. Source horizontal CRS must
be two-dimensional and projected, with conventional east/north axes. Dataset keys:
`dem1m`, `dem13`, `lidar`.

Search writes `search.json`, `products.tsv`, `extent.txt`, `status.json` and
`status.txt` beside the request. Products start unselected. Keep `search.json`
unchanged because it is the source-selection record. DEM search requires GDAL
and includes only products with valid native raster cells overlapping the
polygon. `coverage_excluded` lists omitted DEM product IDs and titles with
`no_data` or `unverified` coverage and any read error. The form's selectable
rows still use the existing 12-column `products.tsv` format.
Search also writes UTF-16 `cell-size.txt`: the 1-metre dataset suggests one metre
converted to the validated horizontal CRS's native units; other datasets leave it
empty. The form fills a blank field or replaces its preceding automatic value,
preserving manual overrides. Process requests still require an explicit positive
`resolution`; this suggestion does not bypass the CRS/grid confirmation.

## Process

Copy the same confirmed source CRS, master unit, boundary and dataset into a
new request folder. Change `action` to `process`, and add:

```json
{
  "search_manifest": "C:\\terrain-output\\run-search\\search.json",
  "selected_ids": ["actual-source-id-from-search"],
  "max_download_bytes": 5368709120,
  "unknown_size_confirmed": false,
  "source_vertical": {
    "unit": "m",
    "crs": "EPSG:5703",
    "evidence": "REPLACE with verified source-specific datum/unit metadata citation"
  },
  "resolution": 1,
  "elevation_unit": "m",
  "clip": true,
  "overlap_order_confirmed": false,
  "allow_gaps": false
}
```

This fragment is **not** a stand-alone request. `EPSG:5703` means NAVD88 height,
and must only be used with actual evidence for the selected sources. No default
vertical datum is assigned by the form. Resolution is in target/source projected
CRS native **horizontal** units; elevation units remain independent. The confirmed
source vertical declaration can be replaced per product using
`vertical_confirmations: {"product-id": {"unit": "m", "crs": "EPSG:5703",
"evidence": "source-specific citation"}}`. Each datum must agree; this interface
cannot perform vertical datum transformations. Mixed source elevation units are
rejected even with separate declarations.

The form may fill this explicit request declaration from supported full catalog
metadata when every selected product agrees, retaining each source's citation.
This is not a default datum. Unsupported, missing or conflicting metadata requires
manual verification. Search products retain an optional `vertical_confirmation`;
processing rejects a requested unit/datum that contradicts that detected record.
For official USGS DEMs with matching explicit NAVD88 declarations, a conflicting
band-unit tag triggers three EPQS sample comparisons, using live queries with
bounded retries or saved reference values for the exact source tile. All three must
corroborate the declared unit before the worker records a `band_unit_correction`
in the source report and continues. This does not override conflicting catalog
metadata, ambiguous units or a conflicting embedded vertical CRS. Originals are
unchanged, and correctly tagged rasters do not require these extra queries.
Headless requests still require the explicit declarations above. `products.tsv`
now has 12 fields: its original nine plus detected unit, vertical CRS and citation;
update the Python worker and MVBA together.

Selected products retain their order in the search manifest; the last selected
row has priority when overlaps are explicitly accepted. The ring/CRS fingerprint
and dataset must match the search. Changing them requires a new search. The hard
byte cap covers the total actual sizes of selected originals, including cached
files. File names derive from URL hashes, never product titles.

DEM processing also writes `terrain.xml` automatically; no request-schema or
MVBA update is needed. `clip` controls actual LandXML triangle clipping as well
as the TIFF mask. LandXML XYZ all use the horizontal CRS's native unit, while
`elevation_unit` controls the TIFF Z unit. `report.json.landxml` records point/face
counts, units, interpolation, triangle area and missing area. Import the XML with
ORD **Build Terrain From = Definition**. LandXML needs valid surrounding samples
for its boundary; missing area fails unless `allow_gaps` is true. Its limits are
one million sampling quads and two million faces. An XML failure leaves the
verified TIFF and a failed report, with no partial XML published.

For `lidar`, processing fields for DEMs are ignored. Optional
`pdal_executable: "C:\\OSGeo4W\\bin\\pdal.exe"` enables `pdal info --metadata
--schema`; otherwise completion is explicitly `lidar_downloaded_uninspected`.
Neither state means a validated terrain raster was created.

## Status and cancellation

The worker updates `status.json` with `state` and `message`; `exporting_landxml`
is the DEM-to-TIN stage after GeoTIFF verification. Terminal states are
`search_complete`, `dem_complete`, `lidar_downloaded_inspected`,
`lidar_downloaded_uninspected`, `failed`, `cancelled`. Exit 0 means the requested
stage completed; exit 2 means failure/cancellation. Stage success alone does not
mean a native ORD terrain model or survey-control validation occurred.

Create `cancel.flag` beside the request to request cooperative cancellation.
Network operations have 30-second socket timeouts; some GDAL/PDAL/read-back
operations finish before another checkpoint. PDAL inspection has a 180-second
subprocess timeout. Logs and completed originals are preserved. API calls have
bounded retries; an interrupted file transfer restarts on a subsequent request.
