"""Run with python -m unittest. Node.js enables the embedded UI logic tests."""
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import Handover as app


class HandoverTest(unittest.TestCase):
    def test_database_and_revision(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(
            app, "DB", Path(folder) / "handover.db"
        ):
            app.initialize()
            self.assertEqual(app.snapshot()["data"]["op"], [])
            app.apply(0, {"department": [["Test", "123"]]})
            app.initialize()
            self.assertEqual(app.snapshot()["data"]["department"], [["Test", "123"]])
            with self.assertRaises(app.Conflict):
                app.apply(0, {"op": []})

    @unittest.skipUnless(shutil.which("node"), "Node.js required for JS tests")
    def test_history_and_shift(self):
        self.assertNotIn("Python · SQLite", app.HTML)
        js = app.HTML.split("<script>")[-1].split("</script>")[0]
        code = """
const assert=require('node:assert/strict')
const els={}
const $=id=>els[id]??={value:""}
const manualShift=$('manualShift'),meta=$('meta'),icon=()=>'',esc=String
const norm=x=>String(x).trim().toLowerCase(), key=x=>norm(x).replace(/[ ._-]/g,'')
const cfg={begin1:'06:00',begin2:'14:30',finish2:'23:00'}
"""
        for start, end in [('function time(', 'function resetEntry('),
                           ('function sumBook(', 'function comparisonSheets('),
                           ('function collectSource(', 'let proposal=')]:
            code += js[js.index(start):js.index(end)] + "\n"
        code += """
for (const [h,s] of [['05:59',0],['06:00',1],['14:29',1],['14:30',2],['22:59',2],['23:00',0]]) {
 assert.equal(time(new Date('2026-11-02T'+h+':00+07:00'))[2],s)
 assert.ok($('shiftNow').innerHTML.includes(s?'Ca '+s:'Ngoài ca'))
}
const repair=collectSource(4),history=collectSource(5)
repair.read({A:'Material',B:'Equipment',C:'QUANTITY'})
repair.read({A:'X',B:'0001',C:'999'})
repair.read({A:'X',B:'0002',C:'999'})
history.read({A:'Material',B:'Movement Type',C:'Amt.in loc.cur.',D:'Qty in unit of entry'})
for(const [A,B,C,D] of [['X','201','-10','-1'],['X','201','-30','-3'],['X','101','500','50'],['Z','201','-5','-1']])
 history.read({A,B,C,D})
let w='45/2026', make=(id,q)=>[w,'',1,id,'','',q,'PC','','','','','','','','']
let rows=[make('X',1),make('X',2),make('Y',4)],b=repair.result(),h=history.result()
assert.equal(b.book,undefined)
assert.equal(compareSAP(rows,w,null),null)
assert.equal(compareSAP(rows,w,b),null)
assert.deepEqual(calculate(rows,w,b,null,'first',false).next.map(x=>x[10]),['0001','0002',''])
assert.equal(calculate(rows,w,b,h,'first',false).next[1][14],20)
const c=compareSAP(rows,w,h)
assert.equal(c.sources.length,1)
assert.equal(c.sources[0].label,'History 201')
assert.deepEqual(c.sources[0].lines.map(r=>r[5]),[1,-4,1])
assert.equal(c.sources[0].gap,-2)
"""
        subprocess.run(["node", "-"], input=code, text=True, encoding="utf-8", check=True)


    @unittest.skipUnless(shutil.which("node"), "Node.js required for JS tests")
    def test_row_workflow(self):
        js = app.HTML.split("<script>")[-1].split("</script>")[0].rsplit("boot()",1)[0]
        harness = """
const assert=require('node:assert/strict')
const location={pathname:'/test/'},localStorage={getItem(){return ''},setItem(){}}
const window={matchMedia:()=>({matches:true})}
const confirm=()=>true,alert=m=>{throw Error(m)},setTimeout=()=>0
const document={body:{classList:{toggle(){}}},getElementById:n=>globalThis[n],querySelectorAll:()=>[]}
for (const id of IDS) globalThis[id]={value:'',focus(){},select(){},scrollIntoView(){},
 close(){},showModal(){},reset(){sap.value='';note.value='';rec.value='';q.value=1},setCustomValidity(){}}
"""
        import re
        import json
        harness = harness.replace("IDS", json.dumps(re.findall(r'id="(\w+)"', app.HTML)))
        checks = """
;(async()=>{
 seedData=[[['001',['Old','M1','PC']],['002',['New','M2','CAR']]],[],[]]
 vn=new Map([['001',['Old note']],['002',['New note']]])
 setup();loadCfg();time=()=>['50/2026','11/12/2026',2]
 let writes=0
 commit=async change=>{writes++;Object.assign(state,change)}
 for(let isWH of [false,true]){
  tab(isWH)
  const make=id=>makeRow(isWH,{id,name:'Old',mpn:'M1',stamp:['45/2026','02/11/2026',1],
    qty:2,unit:'PC',receiver:'Example',by:'A',location:'KS',cost:'100',remark:'Old note'})
  const original=make('001')
  if(!isWH){original[8]=25;original[10]='0001';original[14]=50}
  extra.push(make('002'),original)
  search.value='001';draw()
  assert(rows.innerHTML.includes("handleRow('copy',1)"))
  handleRow('copy',1)
  assert.equal(cost.value,'100');assert.equal(rec.value,'Example')
  sap.value='002';lookup();q.value=3
  await entry.onsubmit({preventDefault(){},submitter:saveNext})
  assert.equal(extra.length,3);assert.equal(extra[0][3],'002');assert.equal(extra[0][6],3)
  assert.equal(extra[0][0],'50/2026');assert.equal(extra[0][7],'CAR')
  assert.equal(extra[0][isWH?9:10],isWH?'New note':'')
  assert.equal(extra[2],original);assert.equal(extra[2][6],2)
  assert.equal(rec.value,'Example');assert.equal(cost.value,'100');assert.equal(sap.value,'')
  resetEntry();handleRow('edit',2);q.value=5
  await entry.onsubmit({preventDefault(){}})
  assert.equal(extra.length,3);assert.equal(extra[2][6],5);assert.equal(extra[2][2],1)
  if(!isWH){assert.equal(extra[2][14],125);assert.equal(extra[2][10],'0001')}
  handleRow('edit',2);sap.value='002';lookup()
  await entry.onsubmit({preventDefault(){}})
  assert.equal(extra[2][3],'002')
  if(!isWH)for(let col of [8,10,14])assert.equal(extra[2][col],'')
  handleRow('trash',2);assert.equal(extra.length,3)
  await removeRow.onclick();assert.equal(extra.length,2)
  assert.equal(extra[0][6],3)
  assert.equal(state[isWH?'wh':'op'].length,2)
 }
 assert.equal(writes,8)
})().catch(e=>{console.error(e);process.exitCode=1})
"""
        subprocess.run(["node","-"],input=harness+js+checks,text=True,encoding="utf-8",check=True)

if __name__ == "__main__":
    unittest.main()
