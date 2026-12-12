# 차트에 95% 신뢰구간 오차막대(사용자 지정 값) 추가
import sys, zipfile, shutil, re
src = sys.argv[1]
# 차트 순서: chart1=평균속도(7번), chart2=표준편차(8번), chart3=모형비교(A2)
ERR = {
    "ppt/charts/chart1.xml": ([0.210,0.217,0.2855,0.334,0.739,0.3215],[0.210,0.217,0.2855,0.334,0.739,0.3215]),
    "ppt/charts/chart2.xml": ([10.72,9.85,15.29,9.29,19.12,16.07],[9.58,8.97,13.45,8.56,16.49,13.92]),
    "ppt/charts/chart3.xml": ([6.58,6.38,6.32],[6.20,6.02,5.95]),
}
def lit(vals):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals))
    return f'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{len(vals)}"/>{pts}</c:numLit>'
def errbars(plus, minus):
    return ('<c:errBars><c:errBarType val="both"/><c:errValType val="cust"/><c:noEndCap val="0"/>'
            f'<c:plus>{lit(plus)}</c:plus><c:minus>{lit(minus)}</c:minus>'
            '<c:spPr><a:ln w="22225"><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln></c:spPr></c:errBars>')
tmp = src + ".tmp"
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename in ERR:
            x = data.decode("utf-8")
            assert x.count("<c:cat>") == 1, item.filename
            x = x.replace("<c:cat>", errbars(*ERR[item.filename]) + "<c:cat>", 1)
            data = x.encode("utf-8")
            print("errBars added:", item.filename)
        zout.writestr(item, data)
shutil.move(tmp, src)
