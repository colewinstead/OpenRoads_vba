# Aerial Linework Prototype for OpenRoads Designer 2023

Trace visible 2D features inside an area of interest from an offline aerial and review the candidates before adding linework to a DGN. `AerialTrace.dll` was compiled against the installed OpenRoads 2023 managed Bentley APIs. The prototype uses the existing Terrain Downloader OSGeo4W configuration and a local desktop Python with Tk and Pillow. It starts no server and performs no downloads.

## Load the add-in in OpenRoads 2023

Keep `AerialTrace.dll`, `review.py`, and `trace.py` in this folder. Open a copy of a 2D design DGN. In the Key-in window, add this folder to the managed add-in search path for the current session and load the DLL. Enter each line separately. Adjust the folder if you move the prototype.

```text
EXPAND SET MS_ADDINPATH = $(MS_ADDINPATH);C:/Users/cwinstead/OneDrive - Stantec/1Projects/VBA's/AerialLineworkPrototype/
MDL LOAD AerialTrace
```

`EXPAND SET` is session-scoped. [Bentley add-in search path](https://bentleysystems.service-now.com/community?id=kb_article_view&sysparm_article=KB0012768) · [Bentley EXPAND SET](https://docs.bentley.com/LiveContent/web/MicroStation-v2024.2/Help/en/html5/topics/123011/GUID-D8EFD429-54CB-C24E-E007-CFF3FAC17CF4.html)

1. Run `AERIALTRACE DRAW`, place at least three corners, and press Reset to finish. Or select one simple, closed, straight-sided shape in the active model and run `AERIALTRACE SHAPE`.
2. Run `AERIALTRACE REVIEW`. Choose the attached aerial from the list or browse to its file. Confirm the model's projected EPSG code and the alignment of the raster. The worker checks that the EPSG units match the DGN model's master units.
3. Review the color-coded candidates in the desktop window. Select a line in the image or list to accept, reject, or reclassify it. Reclassification clears its prior decision. Wheel to zoom and right-drag to pan.
4. Click **Return approved lines to OpenRoads**, then confirm the write. OpenRoads adds editable 2D linework to `AERIAL_EX_PAVEMENT`, `AERIAL_EX_CURB`, and `AERIAL_EX_SIDEWALK`. These levels are created as needed after the write confirmation. OpenRoads waits while the review window is open.

## Attached imagery and tracing

- The add-in lists eligible file-backed Raster Manager attachments that resolve to a local 8-bit RGB GeoTIFF. If the attachment uses a path OpenRoads can resolve but the add-in can't, browse to the fully available local file. Web imagery and online-only files require a local GeoTIFF first.
- The prototype uses the GeoTIFF's embedded affine georeference and projected CRS. Use imagery whose source positioning agrees with its DGN display. Raster Manager can store distinct attachment placement overrides, including warping and resizing. [Bentley Raster Manager overview](https://docs.bentley.com/LiveContent/web/MicroStation-v2024.0.2/Help/en/topics/122992/GUID-BBC86037-18CF-F253-204B-95CFE1F42C77.html)
- The detector uses experimental RGB, width, and adjacency rules. Its curb candidates follow narrow bright features near pavement and may include both sides of the same feature. It can miss partly obscured or low-contrast features and can confuse similar surfaces. Start with one block and compare against recognizable features in the DGN.
- The GIS worker uses the local runtime in `%LOCALAPPDATA%\USGSTerrainDownloaderConfig` and needs GDAL, NumPy, SciPy, and Pillow. The desktop review Python needs Tk and Pillow. The setup dialog defaults to a detected `pythonw.exe` under your local Python installation when available.

## VBA option

`AerialLineworkPrototype.mvba` was compiled and saved in OpenRoads 2023. Keep it beside `review.py` and `trace.py`. When using VBA, load the file and run these key-ins instead of loading the SDK DLL. Adjust the path if you move the prototype.

```text
VBA LOAD "C:\Users\cwinstead\OneDrive - Stantec\1Projects\VBA's\AerialLineworkPrototype\AerialLineworkPrototype.mvba"
VBA RUN [AerialLineworkPrototype]AerialLineworkMain.Main
VBA RUN [AerialLineworkPrototype]AerialLineworkMain.TraceReview
```

`Main` prompts you to draw a polygon or identify an existing closed shape. Run `TraceReview` after capturing the AOI. The `.bas` and `.cls` files are the source for the MVBA. Both hosts use the same offline tracer and desktop review window.

## Verification

The synthetic RGB GeoTIFF produced all three candidate classes inside a concave AOI. The worker rejected a mismatched model unit and a self-intersecting AOI. The desktop review exported the explicitly approved line and omitted the rejected line after a feature-type change. The x64 managed DLL compiled against the installed 2023 assemblies. The VBA project compiled and saved in OpenRoads 2023.00.01.11. Selecting a real aerial, reviewing candidates, and writing approved lines into a DGN still need a native smoke test.
