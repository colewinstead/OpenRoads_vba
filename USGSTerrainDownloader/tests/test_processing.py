import hashlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.error import HTTPError
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'python'))
from crs_utils import prepare_boundary
from terrain_processor import process_dem, inspect_raster
try:
    from osgeo import gdal, osr
    import numpy as np
    gdal.UseExceptions(); osr.UseExceptions()
    HAS_GDAL=True
except ImportError:
    HAS_GDAL=False


@unittest.skipUnless(HAS_GDAL,'GDAL unavailable: run with QGIS/OSGeo4W Python')
class ProcessingTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.root=Path(self.temp.name)
        self.confirm={'unit':'m','crs':'EPSG:5703','evidence':'Synthetic fixture declares NAVD88; not real survey data.'}
        self.config={'crs_confirmed':True,'coordinates_are_grid':True,'source_crs':'EPSG:26916','master_unit':'m',
                     'boundary':[[300000,3700000],[300020,3700000],[300020,3700020],[300000,3700020]],
                     'source_vertical':self.confirm,'resolution':10,'elevation_unit':'us-ft','clip':True}
        self.boundary=prepare_boundary(self.config)
        self.product={'id':'fixture','title':'Synthetic DEM'}

    def tearDown(self): self.temp.cleanup()

    def raster(self,name='a.tif', x=300000, y=3700020, values=None, crs=26916, unit='m', nodata=-9999, pixel=10):
        if values is None: values=np.full((2,2),100,dtype=float)
        path=self.root/name
        ds=gdal.GetDriverByName('GTiff').Create(str(path),values.shape[1],values.shape[0],1,gdal.GDT_Float64)
        ds.SetGeoTransform((x,pixel,0,y,0,-pixel))
        if crs:
            srs=osr.SpatialReference(); srs.ImportFromEPSG(crs); ds.SetProjection(srs.ExportToWkt())
        band=ds.GetRasterBand(1); band.WriteArray(values); band.SetNoDataValue(nodata); band.SetUnitType(unit)
        band=None; ds=None
        return path

    def process(self,paths,config=None,boundary=None):
        folder=self.root/'output'; folder.mkdir(exist_ok=True)
        products=[dict(self.product,id=str(i)) for i in range(len(paths))]
        return process_dem(paths,products,config or self.config,boundary or self.boundary,folder)

    def test_constant_dem_units_crs_and_readback(self):
        source=self.raster()
        report=self.process([source])
        ds=gdal.Open(report['output'])
        self.assertEqual(ds.ReadAsArray()[0,0],np.float32(100*3937/1200))
        self.assertEqual(ds.GetRasterBand(1).DataType,gdal.GDT_Float32)
        self.assertEqual(ds.GetRasterBand(1).GetNoDataValue(),-999999)
        self.assertAlmostEqual(report['max_storage_rounding_error'],abs(float(np.float32(100*3937/1200))-100*3937/1200))
        self.assertEqual(ds.GetRasterBand(1).GetUnitType(),'us-ft')
        self.assertEqual(report['gap_cells'],0)
        self.assertEqual(report['valid_boundary_cells'],4)
        self.assertAlmostEqual(report['elevation_multiplier'],3937/1200,places=14)
        self.assertIn('North American Vertical Datum', report['vertical_datum'])
        original=gdal.Open(str(source))
        self.assertEqual(original.ReadAsArray()[0,0],100)

    def test_international_foot_metadata(self):
        source=self.raster()
        c=dict(self.config,elevation_unit='ft')
        report=self.process([source],c)
        from pyproj import CRS
        ds=gdal.Open(report['output'])
        self.assertEqual(ds.ReadAsArray()[0,0],np.float32(100/0.3048))
        vertical=CRS.from_wkt(ds.GetProjection()).sub_crs_list[1]
        self.assertEqual(vertical.axis_info[0].unit_conversion_factor,0.3048)

    def test_horizontal_reprojection_does_not_scale_z(self):
        path=self.raster('utm.tif',x=299900,y=3700100,values=np.full((40,40),123.45))
        from pyproj import Transformer
        t=Transformer.from_crs(26916,2254,always_xy=True)
        c=dict(self.config,source_crs='EPSG:2254',master_unit='us-ft',elevation_unit='m',resolution=20)
        c['boundary']=[list(t.transform(x,y)) for x,y in self.config['boundary']]
        b=prepare_boundary(c)
        result=self.process([path],c,b)
        ds=gdal.Open(result['output']);a=ds.ReadAsArray()
        self.assertTrue(np.all(a[a!=ds.GetRasterBand(1).GetNoDataValue()]==np.float32(123.45)))
        self.assertEqual(result['elevation_multiplier'],1)

    def test_compatible_tiles_mosaic(self):
        a=self.raster(); b=self.raster('b.tif',x=300020)
        c=dict(self.config,boundary=[[300000,3700000],[300040,3700000],[300040,3700020],[300000,3700020]])
        result=self.process([a,b],c,prepare_boundary(c))
        self.assertEqual(result['valid_boundary_cells'],8)

    def test_tile_origin_roundoff_preserves_known_plane(self):
        dx,dy=0.0002,-0.00033
        xx,yy=np.meshgrid([5.,15.],[15.,5.])
        a=self.raster(values=100+0.01*xx+0.02*yy)
        b=self.raster('b.tif',x=300020+dx,y=3700020+dy,
                      values=100+0.01*(xx+20+dx)+0.02*(yy+dy))
        config=dict(self.config,elevation_unit='m',boundary=[[300000,3700000],[300040,3700000],
                                                          [300040,3700020],[300000,3700020]])
        report=self.process([a,b],config,prepare_boundary(config))
        ds=gdal.Open(report['output']); values=ds.ReadAsArray(); ds.Close()
        xx,yy=np.meshgrid([5.,15.,25.,35.],[15.,5.])
        expected=100+0.01*xx+0.02*yy
        error_bound=abs(0.01*dx)+abs(0.02*dy)+float(np.spacing(np.float32(expected.max())))/2
        self.assertLessEqual(float(np.max(np.abs(values-expected))),error_bound)
        self.assertEqual(report['gap_cells'],0)

    def test_tile_origin_offsets_beyond_roundoff_are_rejected(self):
        a=self.raster()
        for dx,dy in [(0.01,0),(0,-0.01)]:
            b=self.raster('b.tif',x=300020+dx,y=3700020+dy)
            with self.subTest(dx=dx,dy=dy), self.assertRaisesRegex(ValueError,'Source grids are misaligned'):
                self.process([a,b])

    def test_reprojected_clip_keeps_fully_covered_boundary_cells(self):
        from crs_utils import transformer
        x,y=transformer(4326,26916).transform(-88.9745,30.212,errcheck=True)
        a=self.raster(x=round(x)-128,y=round(y)+128,pixel=1,values=np.full((256,256),100.))
        tx,ty=transformer(26916,2254).transform(x,y,errcheck=True)
        c=dict(self.config,source_crs='EPSG:2254',master_unit='us-ft',elevation_unit='m',resolution=3937/1200,
               boundary=[[tx-200,ty-200],[tx+200,ty-200],[tx+200,ty+200],[tx-200,ty+200]])
        result=self.process([a],c,prepare_boundary(c))
        ds=gdal.Open(result['output']);values=ds.ReadAsArray()
        self.assertEqual(result['gap_cells'],0)
        self.assertTrue(np.allclose(values,100.,atol=1e-10))

    def test_original_polygon_clips_box_exterior(self):
        a=self.raster(y=3700040,values=np.full((4,4),100.))
        c=dict(self.config,boundary=[[300000,3700000],[300040,3700000],[300000,3700040]])
        result=self.process([a],c,prepare_boundary(c))
        ds=gdal.Open(result['output']); values=ds.ReadAsArray()
        self.assertEqual(values[0,-1],ds.GetRasterBand(1).GetNoDataValue())
        self.assertGreater(values[-1,0],0)
        self.assertEqual(result['gap_cells'],0)
        self.assertLess(result['valid_boundary_cells'],16)

    def test_concave_polygon_clips_every_exterior_cell(self):
        source=self.raster(y=3700060,values=np.full((6,6),100.))
        c=dict(self.config,boundary=[[300000,3700000],[300060,3700000],[300060,3700020],
                                    [300020,3700020],[300020,3700060],[300000,3700060]])
        # The L's missing upper-right corner is four rows by four columns.
        inside=np.ones((6,6),dtype=bool); inside[:4,2:]=False
        for clip in (True,False):
            with self.subTest(clip=clip):
                folder=self.root/str(clip); folder.mkdir()
                config=dict(c,clip=clip)
                result=process_dem([source],[self.product],config,prepare_boundary(config),folder)
                ds=gdal.Open(result['output']); band=ds.GetRasterBand(1)
                expected=np.full((6,6),np.float32(100*3937/1200))
                if clip: expected[~inside]=band.GetNoDataValue()
                np.testing.assert_array_equal(ds.ReadAsArray(),expected)
                np.testing.assert_array_equal(band.GetMaskBand().ReadAsArray()!=0,
                                              inside if clip else np.ones((6,6),dtype=bool))
                self.assertEqual(result['valid_boundary_cells'],20)
                self.assertEqual(result['gap_cells'],0)
                band=None; ds.Close()

    def test_explicit_overlap_priority(self):
        a=self.raster(); b=self.raster('b.tif',values=np.full((2,2),200.))
        result=self.process([a,b],dict(self.config,overlap_order_confirmed=True))
        ds=gdal.Open(result['output'])
        self.assertEqual(ds.ReadAsArray()[0,0],np.float32(200*3937/1200))
        self.assertEqual(result['overlaps'],[[0,1]])

    def test_cancel_during_processing_removes_partial(self):
        a=self.raster(); folder=self.root/'cancel';folder.mkdir()
        calls=0
        def cancel():
            nonlocal calls
            calls+=1
            if calls>3: raise InterruptedError('cancel during processing')
        with self.assertRaises(InterruptedError):
            process_dem([a],[self.product],self.config,self.boundary,folder,check=cancel)
        self.assertFalse((folder/'terrain.tif').exists())
        self.assertFalse((folder/'terrain.partial.tif').exists())
        self.assertFalse((folder/'terrain.working.tif').exists())

    def test_float32_overflow_and_rounded_nodata_collision_rejected(self):
        for value in (1e39,-999999.001):
            with self.subTest(value=value):
                source=self.raster(values=np.full((2,2),value))
                with self.assertRaisesRegex(ValueError,'Float32 elevation overflow/NoData collision'):
                    self.process([source],dict(self.config,elevation_unit='m'))
                self.assertTrue(source.exists())
                for name in ('terrain.tif','terrain.partial.tif','terrain.working.tif'):
                    self.assertFalse((self.root/'output'/name).exists())

    def test_gap_rejected_and_original_retained(self):
        a=self.raster(values=np.array([[100.,-9999],[100.,100.]]))
        with self.assertRaisesRegex(ValueError,'Coverage gap'): self.process([a])
        self.assertTrue(a.exists()); self.assertFalse((self.root/'output/terrain.tif').exists())
        self.assertFalse((self.root/'output/terrain.partial.tif').exists())

    def test_gap_can_be_explicitly_retained(self):
        a=self.raster(values=np.array([[100.,-9999],[100.,100.]]))
        c=dict(self.config,allow_gaps=True)
        result=self.process([a],c)
        self.assertEqual(result['gap_cells'],1)

    def test_empty_source_coverage_names_products_even_when_gaps_are_allowed(self):
        source=self.raster(values=np.full((2,2),-9999.))
        original=source.read_bytes()
        for allow_gaps in (False,True):
            with self.subTest(allow_gaps=allow_gaps):
                with self.assertRaisesRegex(ValueError,'4.*NoData.*Select different source products.*Synthetic DEM'):
                    self.process([source],dict(self.config,allow_gaps=allow_gaps))
                self.assertFalse((self.root/'output/terrain.tif').exists())
                self.assertFalse((self.root/'output/terrain.partial.tif').exists())
        self.assertEqual(source.read_bytes(),original)

    def test_boundary_without_output_cell_centers_has_cell_size_diagnostic(self):
        source=self.raster()
        config=dict(self.config,boundary=[[300000,3700000],[300020,3700000],[300020,3700001],
                                         [300001,3700001],[300001,3700020],[300000,3700020]])
        with self.assertRaisesRegex(ValueError,'No output cell centers.*Reduce cell size'):
            self.process([source],config,prepare_boundary(config))

    def test_missing_crs_unit_conflict_unknown_vertical(self):
        for kwargs,confirmation in (({'crs':None},self.confirm),({'unit':'us-ft'},self.confirm),({},None)):
            path=self.raster('invalid.tif',**kwargs)
            with self.assertRaises((ValueError,TypeError)): inspect_raster(path,confirmation)

    def usgs_product(self):
        return dict(self.product,kind='dem1m',vertical_confirmation=self.confirm,
                    url='https://prd-tnm.s3.amazonaws.com/StagedProducts/Elevation/1m/Projects/'
                        'Synthetic_OtherCounty/TIFF/fixture.tif')

    def test_usgs_tile_verifies_units_scales_z_and_preserves_original(self):
        self.product=self.usgs_product()
        source=self.raster(pixel=1,unit='US survey foot',values=np.full((24,24),100.))
        original=source.read_bytes()
        responses=[io.BytesIO(json.dumps({'value':'100','resolution':1}).encode()) for _ in range(3)]
        with patch('terrain_processor.open_https',side_effect=responses) as lookup:
            report=self.process([source])
        ds=gdal.Open(report['output']); value=ds.ReadAsArray()[0,0]; ds.Close()
        self.assertEqual(value,np.float32(100*3937/1200))
        self.assertEqual(lookup.call_count,3)
        samples=report['sources'][0]['band_unit_correction']['reference_samples']
        self.assertEqual(len(samples),3)
        self.assertEqual(len({(s['longitude'],s['latitude']) for s in samples}),3)
        info=report['sources'][0]
        self.assertEqual(info['band_unit'],'US survey foot')
        self.assertEqual(info['band_unit_correction']['sha256'],hashlib.sha256(original).hexdigest())
        self.assertAlmostEqual(report['elevation_multiplier'],3937/1200,places=14)
        self.assertEqual(source.read_bytes(),original)

    def test_geographic_arc_second_dem_and_international_foot_tag(self):
        source=self.raster(crs=4269,x=-87,y=36.12,pixel=1/10800,unit='ft',values=np.full((24,24),100.))
        product=dict(self.usgs_product(),kind='dem13')
        responses=[io.BytesIO(json.dumps({'value':'100','resolution':10}).encode()) for _ in range(3)]
        with patch('terrain_processor.open_https',side_effect=responses):
            info,_,_=inspect_raster(source,self.confirm,product)
        correction=info['band_unit_correction']
        self.assertEqual((correction['embedded_unit'],correction['unit']),('ft','m'))
        self.assertTrue(all(abs(s['longitude']+87)<0.01 for s in correction['reference_samples']))

    def test_sparse_tile_unit_verification_finds_samples_outside_coarse_grid(self):
        values=np.full((24,24),-9999.); values[:2,-3:]=100
        source=self.raster(unit='us-ft',pixel=1,values=values)
        responses=[io.BytesIO(json.dumps({'value':'100','resolution':1}).encode()) for _ in range(3)]
        with patch('terrain_processor.open_https',side_effect=responses) as lookup:
            info,_,_=inspect_raster(source,self.confirm,self.usgs_product())
        samples=info['band_unit_correction']['reference_samples']
        self.assertEqual(lookup.call_count,3)
        self.assertEqual(len({(s['longitude'],s['latitude']) for s in samples}),3)
        self.assertTrue(all(s['source_value']==100 for s in samples))

    def test_epqs_gateway_timeout_retries_the_same_sample(self):
        source = self.raster(unit='us-ft')
        timeout = HTTPError('https://epqs.nationalmap.gov/v1/json', 504, 'Gateway Timeout', None, None)
        responses = [timeout] + [io.BytesIO(b'{"value": 100, "resolution": 1}') for _ in range(3)]
        with patch('terrain_processor.open_https', side_effect=responses) as lookup, patch('usgs_client.time.sleep'):
            info, _, _ = inspect_raster(source, self.confirm, self.usgs_product())
        self.assertEqual(lookup.call_count, 4)
        self.assertEqual(lookup.call_args_list[0], lookup.call_args_list[1])
        self.assertEqual(len(info['band_unit_correction']['reference_samples']), 3)

    def test_epqs_evidence_is_reused_only_for_the_verified_source(self):
        source = self.raster(unit='us-ft')
        product = self.usgs_product()
        responses = [io.BytesIO(b'{"value": 100, "resolution": 1}') for _ in range(3)]
        with patch('terrain_processor.open_https', side_effect=responses):
            inspect_raster(source, self.confirm, product)

        with patch('terrain_processor.open_https') as lookup:
            info, _, _ = inspect_raster(source, self.confirm, product)
            lookup.assert_not_called()
        samples = info['band_unit_correction']['reference_samples']
        self.assertEqual(len(samples), 3)
        self.assertTrue(all(sample['reference_reused'] for sample in samples))

        cache = source.with_suffix('.tif.epqs-v1.json')
        saved = json.loads(cache.read_text(encoding='utf-8'))
        saved['references'][samples[0]['reference_url']]['value'] = 30.48
        cache.write_text(json.dumps(saved), encoding='utf-8')
        with patch('terrain_processor.open_https', return_value=io.BytesIO(b'{"value": 100, "resolution": 1}')) as lookup:
            info, _, _ = inspect_raster(source, self.confirm, product)
            lookup.assert_called_once_with(samples[0]['reference_url'])
        self.assertFalse(info['band_unit_correction']['reference_samples'][0]['reference_reused'])

        with gdal.Open(str(source), gdal.GA_Update) as changed:
            changed.SetMetadataItem('TEST_REVISION', 'changed bytes')
        timeout = HTTPError('https://epqs.nationalmap.gov/v1/json', 504, 'Gateway Timeout', None, None)
        with patch('terrain_processor.open_https', side_effect=timeout) as lookup, patch('usgs_client.time.sleep'):
            with self.assertRaisesRegex(ValueError, 'Retry Download / Process.*504'):
                inspect_raster(source, self.confirm, product)
            self.assertEqual(lookup.call_count, 3)

    def test_verified_foot_metadata_is_preserved_instead_of_forcing_metres(self):
        confirmation=dict(self.confirm,unit='us-ft')
        self.product=dict(self.usgs_product(),vertical_confirmation=confirmation)
        source=self.raster(unit='m')
        responses=[io.BytesIO(json.dumps({'value':100*1200/3937,'resolution':1}).encode()) for _ in range(3)]
        with patch('terrain_processor.open_https',side_effect=responses):
            report=self.process([source],dict(self.config,source_vertical=confirmation))
        ds=gdal.Open(report['output']); value=ds.ReadAsArray()[0,0]; ds.Close()
        self.assertEqual(value,100)
        self.assertEqual(report['elevation_multiplier'],1)
        self.assertEqual(report['sources'][0]['band_unit_correction']['unit'],'us-ft')

    def test_unit_correction_requires_verified_product_origin_unit_and_datum(self):
        source=self.raster(unit='us-ft')
        product=self.usgs_product()
        cases=[{},dict(product,kind='lidar'),dict(product,url=product['url'].replace('prd-tnm.s3.amazonaws.com','example.org')),
               dict(product,vertical_confirmation=None),
               dict(product,vertical_confirmation=dict(self.confirm,unit='ft')),
               dict(product,vertical_confirmation=dict(self.confirm,crs='EPSG:5714'))]
        for candidate in cases:
            with self.subTest(product=candidate), patch('terrain_processor.open_https') as lookup:
                with self.assertRaisesRegex(ValueError,'Source elevation unit.*embedded band unit'):
                    inspect_raster(source,self.confirm,candidate)
                lookup.assert_not_called()

    def test_reference_disagreement_failure_and_malformed_response_stop_correction(self):
        source=self.raster(unit='us-ft')
        cases=[([{'value':'100','resolution':1}]*2+[{'value':'30.48','resolution':1}], 'did not independently confirm'),
               ([{'value':'nan','resolution':1}], 'did not independently confirm'),
               ([{'value':'100','resolution':0}], 'did not independently confirm'),
               ([{}], 'Cannot verify conflicting source units'),
               ([OSError('offline')]*3, 'Cannot verify conflicting source units')]
        for values,message in cases:
            responses=[v if isinstance(v,Exception) else io.BytesIO(json.dumps(v).encode()) for v in values]
            with self.subTest(values=values), patch('terrain_processor.open_https',side_effect=responses), patch('usgs_client.time.sleep'):
                with self.assertRaisesRegex(ValueError,message):
                    inspect_raster(source,self.confirm,self.usgs_product())

    def test_nodata_and_indistinguishable_foot_units_are_not_guessed(self):
        for unit,values,confirmation in [('us-ft',np.full((4,4),-9999.),self.confirm),
                                         ('ft',np.full((4,4),100.),dict(self.confirm,unit='us-ft'))]:
            source=self.raster(unit=unit,values=values)
            product=dict(self.usgs_product(),vertical_confirmation=confirmation)
            with self.subTest(unit=unit), patch('terrain_processor.open_https') as lookup:
                with self.assertRaisesRegex(ValueError,'Cannot independently distinguish'):
                    inspect_raster(source,confirmation,product)
                lookup.assert_not_called()

    def test_unit_verification_cancellation_and_correct_tags_avoid_extra_queries(self):
        source=self.raster(unit='us-ft')
        response=io.BytesIO(json.dumps({'value':'100','resolution':1}).encode())
        with patch('terrain_processor.open_https',return_value=response) as lookup:
            def cancel():
                if lookup.call_count: raise InterruptedError('cancel unit verification')
            with self.assertRaisesRegex(InterruptedError,'cancel unit verification'):
                inspect_raster(source,self.confirm,self.usgs_product(),cancel)
            self.assertEqual(lookup.call_count,1)
        source=self.raster('correct.tif')
        with patch('terrain_processor.open_https') as lookup:
            info,_,_=inspect_raster(source,self.confirm,self.usgs_product())
            self.assertNotIn('band_unit_correction',info)
            lookup.assert_not_called()

    def test_vertical_datum_mixing_rejected(self):
        a=self.raster(); b=self.raster('b.tif',x=300020)
        c=dict(self.config,vertical_confirmations={'0':self.confirm,'1':dict(self.confirm,crs='EPSG:5714')})
        with self.assertRaisesRegex(ValueError,'Mixed vertical'): self.process([a,b],c)

    def test_overlaps_and_resolution_conflict(self):
        a=self.raster(); b=self.raster('b.tif')
        with self.assertRaisesRegex(ValueError,'overlap'): self.process([a,b])
        b=self.raster('b.tif',pixel=5)
        with self.assertRaisesRegex(ValueError,'resolutions'): self.process([a,b])

    def test_cancel_and_output_cap(self):
        a=self.raster(); folder=self.root/'cancelled'; folder.mkdir()
        def cancel(): raise InterruptedError('cancel')
        with self.assertRaises(InterruptedError): process_dem([a],[self.product],self.config,self.boundary,folder,check=cancel)
        c=dict(self.config,resolution=0.0001)
        with self.assertRaisesRegex(ValueError,'100 million'): self.process([a],c)

    def test_invalid_polygon_rejected(self):
        a=self.raster()
        b=dict(self.boundary,ring=[[300000,3700000],[300020,3700020],[300000,3700020],[300020,3700000],[300000,3700000]])
        with self.assertRaisesRegex(ValueError,'self-intersecting'): self.process([a],boundary=b)
