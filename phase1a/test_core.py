import datetime as dt
import json
import unittest
from unittest.mock import patch
import core as c
import sync

NOW = dt.datetime(2026,12,19,tzinfo=dt.timezone.utc)
WAY = '1'*24
REF = 'example101'
SITE = {7:'example.invalid'}
ITEM = dict(site_id=7, id='7-101', number='202', woo_id=101, warehouse_id=None, status='processing')
INV = dict(invoiceCode=REF, status=60, statusName='已发货', outboundTime='2026-12-18 08:30:00+08:00',pickCode=WAY)
TRACE = dict(orderNo=REF,expressNo=WAY,statusName='未上线')


class Tests(unittest.TestCase):
    def run_case(self, invoices=None, tracks=None, orders=None, **kw):
        return c.decide({REF}, {'example':7}, [ITEM] if orders is None else orders,
                        [INV] if invoices is None else invoices, [TRACE] if tracks is None else tracks,
                        now=NOW, **kw)[0]['reasons']

    def test_clean_utc(self):
        self.assertEqual(self.run_case(),[])
        self.assertEqual(c.when(INV['outboundTime'],None).hour,0)

    def test_provider_midnight_in_beijing(self):
        raw='2026-12-18 00:01:02'
        inv=dict(INV,outboundTime=raw)
        result=c.decide({REF},{'example':7},[ITEM],[inv],[TRACE],now=NOW)[0]
        self.assertEqual(result['at'],dt.datetime(2026,12,17,16,1,2,tzinfo=dt.timezone.utc))
        self.assertEqual(result['at'].astimezone(c.BJ).date(),dt.date(2026,12,18))

    def test_preassigned(self):
        self.assertIn('not_outbound',self.run_case([dict(INV,status=5)]))
        self.assertIn('not_outbound',self.run_case([dict(INV,outboundTime='')]))

    def test_numeric_required(self):
        inv={k:v for k,v in INV.items() if k!='status'}
        inv['outboundTime']='2026-12-18 08:30:00'
        self.assertIn('no_numeric_60', self.run_case([inv]))
        self.assertFalse(self.run_case([inv],allow_name=True))
        for wrong in ('',None,5,'10',0):
            self.assertTrue(self.run_case([dict(inv,status=wrong)],allow_name=True))
        for stamp in ('','2026-12-18 09:30:00Z','2026-12-18T09:30:00','2026-12-1808:30:00'):
            self.assertTrue(self.run_case([dict(inv,outboundTime=stamp)],allow_name=True))
        self.assertTrue(self.run_case([dict(inv,isOut=0)],allow_name=True))
        self.assertTrue(self.run_case([inv],tracks=[dict(TRACE,expressNo='9'*24)],allow_name=True))
        self.assertTrue(self.run_case([dict(inv,status=5)],allow_name=True))
        self.assertTrue(self.run_case([dict(inv,statusName=None)],allow_name=True))

    def test_invalid_time(self):
        self.assertFalse(self.run_case([dict(INV,outboundTime='2026-12-18 08:30:00')]))
        for v in ('bad','2027-01-01 00:00:00Z','2026-12-13 08:30:00Z'):
            self.assertTrue(self.run_case([dict(INV,outboundTime=v)]))
        self.assertIsNone(c.when('2026-10-25 02:30:00','Europe/Warsaw'))

    def test_24_ascii(self):
        for way in ('０'*24,'0'*23,10**23,None,'0'*25):
            self.assertIn('invalid_waybill',self.run_case([dict(INV,pickCode=way)]))

    def test_track_identity(self):
        for rows in ([],[dict(TRACE,expressNo='2'*24)], [TRACE,TRACE], [dict(TRACE,row_error=True)]):
            self.assertIn('track_conflict',self.run_case(tracks=rows))
        with self.assertRaises(ValueError):
            self.run_case(tracks=[dict(TRACE,orderNo='else')])

    def test_scope(self):
        for key in ['tenantCode','storehouseCode','errorMsg']:
            self.assertTrue(self.run_case([dict(INV,**{key:'other'})]))
        self.assertTrue(self.run_case([INV,INV]))

    def test_order_identity(self):
        self.assertFalse(self.run_case(orders=[dict(ITEM,number='101',woo_id=999)]))
        self.assertIn('ambiguous_order',self.run_case(orders=[ITEM,dict(ITEM,id='7-2',number='101',woo_id=999)]))
        self.assertIn('no_order',self.run_case(orders=[dict(ITEM,site_id=8)]))

    def test_order_blocks(self):
        for k,v in [('warehouse_id',1),('financial_hold',True),('has_log',True),('status','cancelled'),('status','refunded')]:
            self.assertTrue(self.run_case(orders=[dict(ITEM,**{k:v})]))

    def test_dual_reference_or_duplicate_waybill(self):
        ref2='example202'
        rows=c.decide([REF,ref2],{'example':7},[ITEM],[INV,dict(INV,invoiceCode=ref2)],
                      [TRACE,dict(TRACE,orderNo=ref2)],now=NOW)
        self.assertTrue(all('duplicate_claim' in r['reasons'] for r in rows))

    def test_prefixes(self):
        m=dict(prefix='example',site_id=7,domain=SITE[7],approved='YES')
        self.assertEqual(c.prefixes([m],SITE),{'example':7})
        self.assertEqual(c.prefixes([dict(m,approved='NO')],SITE),{})
        for r in [m,dict(m,prefix='example2'),dict(m,domain='other')]:
            with self.assertRaises(ValueError):
                c.prefixes([m,r],SITE)
        self.assertEqual(c.references({'example':7},[ITEM]), {REF,'example202'})

    def test_egress(self):
        for path in ('http://example.invalid','/api/open/v2/invoice/create',c.STOCK+'?x=1'):
            with patch.object(c.http.client,'HTTPSConnection') as h:
                with self.assertRaises(ValueError):
                    c.request(path,[REF],'fixture')
                h.assert_not_called()
        self.assertEqual(c.body(c.STOCK,[]),{'storehouseCode':'CZ02'})
        self.assertEqual(c.body(c.STATUS,[REF]),{'invoiceCodes':[REF]})
        self.assertEqual(c.body(c.TRACKS,[REF]),{'queryType':1,'queryNo':[REF]})

    def test_no_redirect(self):
        with patch.object(c.http.client,'HTTPSConnection') as h:
            h.return_value.getresponse.return_value.status=302
            with self.assertRaises(RuntimeError):
                c.request(c.STATUS,[REF],'fixture')
            self.assertEqual(h.return_value.request.call_count,1)

    def test_signature_contract(self):
        data=c.envelope(c.body(c.STATUS,[REF]),'fixture')
        self.assertEqual(data['appKey'],'907-2')
        self.assertNotIn('fixture',json.dumps(data))
        self.assertRegex(data['sign'],'^[A-F0-9]{64}$')

    def test_day(self):
        self.assertEqual(sync.period(None,None,NOW)[0],c.START)
        self.assertEqual(sync.period(c.START,None,NOW),(c.START,c.START))
        with self.assertRaises(ValueError):
            sync.period(dt.date(2026,12,16),None,NOW)


if __name__=='__main__':
    unittest.main()
