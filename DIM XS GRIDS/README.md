# Dim XS Grids in OpenRoads Designer 2026

`XSGridDim40.py` uses Bentley's in-process Python API to set native grid
elements to 40% transparency. It scans the current DGN using the original
drawing batch's station-name filter. Reference attachments and sheet models
are outside this drawing batch.

In ORD, edit the **Dim XS Grids** ribbon button and set its **Key-in** to:

```text
python load "C:\path\to\OpenRoads_vba\DIM XS GRIDS\XSGridDim40.py"
```

Use the path to your local checkout. This requires ORD's Bentley Python
runtime and runs inside ORD. Open a writable DGN, run the button, and save
the DGN after reviewing the reported changes. The report includes counts
of updated grids, grids already at 40%, and any write or readback problems.
