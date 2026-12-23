import sys
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt, Emu
p=Presentation(); p.slide_width=Emu(12192000); p.slide_height=Emu(6858000)
s=p.slides.add_slide(p.slide_layouts[5]); s.shapes.title.text='Chart'
cd=CategoryChartData(); cd.categories=['Q1','Q2','Q3','Q4']; cd.add_series('Sales',(4.3,2.5,3.5,4.5)); cd.add_series('Cost',(2.4,4.4,1.8,2.8))
gf=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(60),Pt(110),Pt(600),Pt(380),cd); gf.name='Chart1'
p.save(sys.argv[1])
