import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from PIL import Image
from openpyxl import load_workbook
from app import discover, plan, export, NONE

class ExportTest(unittest.TestCase):
    def test_nested_and_flat(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp)
            for name in ('a/1.jpg','a/2.jpg','b/1.jpg','3.jpg'):
                p=root/name
                p.parent.mkdir(parents=True,exist_ok=True)
                Image.new('RGB',(100,80),'white').save(p)
            paths=discover(root)
            self.assertEqual(len(paths),4)
            for row,col in [(NONE,NONE),('階層1','ファイル名'),('階層1',NONE)]:
                layout=plan(paths,root,NONE,row,col,2)
                target=root/'report.xlsx'
                count,errors=export(layout,target,280,200,60,85,True)
                self.assertEqual((count,errors),(4,[]))
                self.assertEqual(len(load_workbook(target).active._images),4)

if __name__=='__main__':
    unittest.main()
