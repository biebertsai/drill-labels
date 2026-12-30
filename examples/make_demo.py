from pathlib import Path
from openpyxl import Workbook

folder=Path(__file__).resolve().parent
for duplicate in (False, True):
    w=Workbook()
    r=w.active
    r.title="回次岩心"
    r.append(["工程号","起深","止深","回次长","实测岩心长","RQD","采取率"])
    for a,b,core in [(0,2,1.8),(2,4,2.0),(4,6,1.9)]:
        r.append(["DEMO01",a,b,b-a,core,None,core/(b-a)*100])
    s=w.create_sheet("钻孔岩性")
    s.append(["工程号","层号","层位","起深","止深"])
    s.append(["DEMO01",1,"砂岩",0,3])
    s.append(["DEMO01",2,"泥岩",3,6])
    p=w.create_sheet("钻孔品位")
    p.append(["工程号","样号","起深","止深","岩心长","样长"])
    p.append(["DEMO01","H1",0,2,1.8,2])
    p.append(["DEMO01","H2",2,4,2,2])
    p.append(["DEMO01","H2" if duplicate else "H3",4,6,1.9,2])
    w.save(folder/("DEMO01-重复样号.xlsx" if duplicate else "DEMO01.xlsx"))
