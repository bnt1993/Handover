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


if __name__ == "__main__":
    unittest.main()
