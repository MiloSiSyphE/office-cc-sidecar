"""Build the synthetic W27 and W28 workbooks used in the acceptance run."""
import io
import pathlib
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import date
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

OUT = pathlib.Path(sys.argv[1]) if len(sys.argv)>1 else pathlib.Path(__file__).parent
OUT.mkdir(parents=True, exist_ok=True)

def make(week, net, contribution):
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = False
    trend = wb.active
    trend.title = "周趋势"
    trend.append(["周","净销售额","贡献额","贡献率"])
    for n, gross, result in [(23,10870,2510),(24,11220,2605),(25,11688,2690),(26,12810,2961),(week,net,contribution)]:
        trend.append([f"W{n}",gross,result,f"=C{trend.max_row+1}/B{trend.max_row+1}"])
        for col in "BC":
            trend[f"{col}{trend.max_row}"].number_format = '#,##0.00'
        trend[f"D{trend.max_row}"].number_format = "0.00%"
    wb.defined_names.add(DefinedName("TrendBlock",attr_text="'周趋势'!$A$1:$D$6"))
    channel=wb.create_sheet("渠道")
    for r in [["渠道","净销售额","贡献额"],["直营",6800,1630],["分销",4200,925],["商城",net-11000,contribution-2555]]:
        channel.append(r)
    table=Table(displayName="ChannelTable",ref="A1:C4")
    table.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True)
    channel.add_table(table)
    refund=wb.create_sheet("商品退款")
    for r in [["商品","退款单数","退款率"],["轻便包",15,0.072],["双肩包",9,0.041],["收纳盒",4,0.019],["配件",0,0]]:
        refund.append(r)
        if refund.max_row>1:refund[f"C{refund.max_row}"].number_format="0.0%"
    wb.defined_names.add(DefinedName("RefundMix",attr_text="'商品退款'!$A$1:$C$5"))
    service=wb.create_sheet("售后")
    service["A1"]="选区示例在 F2:G6"
    for i,row in enumerate([["原因","件数"],["改址",11],["延迟",8],["破损",5],["咨询",24]],2):
        for j,value in enumerate(row,6):service.cell(i,j,value)
    service["B2"]="周起始";service["B3"]=date(2026,6,29)
    mem=io.BytesIO();wb.save(mem)
    # Excel-compatible programmatically calculated caches for the synthetic formulas.
    with zipfile.ZipFile(mem) as book, zipfile.ZipFile(OUT/f"W{week}.xlsx","w",zipfile.ZIP_DEFLATED) as out:
        ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        for name in book.namelist():
            part=book.read(name)
            if name=="xl/worksheets/sheet1.xml":
                root=ET.fromstring(part)
                for row, (sales,margin) in enumerate([(10870,2510),(11220,2605),(11688,2690),(12810,2961),(net,contribution)],2):
                    root.find(f'.//s:c[@r="D{row}"]/s:v',ns).text=str(margin/sales)
                part=ET.tostring(root,encoding="utf-8",xml_declaration=True)
            out.writestr(name,part)
make(27,13205.40,3117.99)
make(28,13305.40,3228.34)
