import json, pathlib, unittest, urllib.request, re
ROOT=pathlib.Path(__file__).parent
class BridgeTests(unittest.TestCase):
 def test_every_lesson_has_progressive_bridge(self):
  d=json.loads((ROOT/'data.json').read_text(encoding='utf-8'))
  for u in d['units']:
   for l in u['lessons']:
    with self.subTest(lesson=l['id']):
     self.assertIn('bridge',l)
     b=l['bridge']; self.assertTrue(b['goal'].strip()); self.assertEqual(len(b['examples']),2); self.assertEqual(len(b['practice']),6 if u['number']==10 else 9)
     self.assertEqual([q['level'] for q in b['practice']], [1,1,2,2,3,3] if u['number']==10 else [1,1,1,2,2,2,3,3,3])
     self.assertEqual(len({q['q'].strip() for q in b['examples']+b['practice']}),len(b['examples'])+len(b['practice']))
     for q in b['practice']:
      for k in ['q','hint','bigHint','solution','trap']: self.assertTrue(q[k].strip())
 def test_complete_clarity_audit_is_applied(self):
  d=json.loads((ROOT/'data.json').read_text(encoding='utf-8')); lessons={}; labs={}
  for name in ['clarity_u1_u3.json','clarity_u4_u5.json','clarity_u6_u10.json']:
   self.assertTrue((ROOT/name).exists(), 'Missing wording-audit overlay: '+name)
   a=json.loads((ROOT/name).read_text(encoding='utf-8')); lessons.update(a['lessons']); labs.update(a['labs'])
  self.assertEqual(len(lessons),55); self.assertEqual(len(labs),15)
  for u in d['units']:
   for l in u['lessons']:
    self.assertEqual({k:v for k,v in l.items() if k!='bridge'},lessons[l['id']])
  for lab in d['labs']: self.assertEqual(lab,labs[lab['id']])
 def test_known_digit_and_product_ambiguity_is_removed(self):
  d=json.loads((ROOT/'data.json').read_text(encoding='utf-8'))
  l=next(l for u in d['units'] for l in u['lessons'] if l['id']=='1.2')
  q=l['bridge']['examples'][1]['q']
  self.assertIn('integer',q.lower()); self.assertIn('×',q); self.assertNotIn('84k',q)
  l=next(l for u in d['units'] for l in u['lessons'] if l['id']=='1.1')
  for q in [l['practice']['challenge']]+[x['q'] for x in l['bridge']['examples']+l['bridge']['practice']]:
   if re.search(r'\b[0-9]+[A-Za-z][0-9A-Za-z]*\b',q): self.assertIn('digit',q.lower(),q)
 def test_numeric_variable_notation_in_question_stems(self):
  d=json.loads((ROOT/'data.json').read_text(encoding='utf-8'))
  def scan(v):
   if isinstance(v,dict):
    for k,x in v.items():
     if k in ('q','ask') and isinstance(x,str):
      if re.search(r'\b[0-9]+[a-rt-z](?:[0-9]+[a-rt-z]?)*\b',x): self.assertIn('digit',x.lower(),x)
     elif k=='practice' and isinstance(x,dict):
      for q in x.values():
       if re.search(r'\b[0-9]+[a-rt-z](?:[0-9]+[a-rt-z]?)*\b',q): self.assertIn('digit',q.lower(),q)
     else: scan(x)
   elif isinstance(v,list):
    for x in v: scan(x)
  scan(d)
 def test_entire_site_is_english(self):
  h=(ROOT/'index.html').read_text(encoding='utf-8')
  self.assertIn('<html lang="en">',h)
  self.assertIsNone(re.search('[\u4e00-\u9fff]',h), 'Chinese text remains in the generated page')
 def test_live_page_has_bridge_renderer_and_identical_data(self):
  h=urllib.request.urlopen('http://localhost:8787').read().decode('utf-8')
  self.assertTrue('function renderBridge(' in h, 'Live page missing bridge renderer')
  m=re.search(r'const DATA\s*=\s*',h); d,_=json.JSONDecoder().raw_decode(h[m.end():])
  self.assertEqual(d,json.loads((ROOT/'data.json').read_text(encoding='utf-8')))
if __name__=='__main__': unittest.main()
