import json, os, subprocess, sys
from openpyxl import load_workbook
REC="/root/.claude/skills/synced/90d43b23-1aa1-4263-921f-3b0b555441a9_dc446f0a-9726-4d29-bf2d-4bb9b5a63bcb/xlsx/scripts/recalc.py"
scns=[
 ("A. 기본안(권장 품질)", "L=250m, 기둥 @3.0m, 비가림시설 600,000원/m", {}),
 ("B. 기둥간격 확대", "L=250m, 기둥 @3.6m(구조계산 조건), 비가림시설 570,000원/m", {"S":3.6,"CAN":570000}),
 ("C. 제품 경쟁 단가", "L=250m, 기둥 @3.6m, 비가림시설 480,000원/m(2단계 경쟁·PC 복층 6T)", {"S":3.6,"CAN":480000}),
 ("D. C안 + 예비비 미계상", "C안 조건, 설계변경 대비 예비비 0원(낙찰차액으로 대응)", {"S":3.6,"CAN":480000,"RES":0}),
 ("E. 1단계 구간 축소", "L=200m(이용 집중구간 우선), 기둥 @3.0m, 비가림시설 600,000원/m", {"L":200}),
]
out=[]
for n,c,ov in scns:
    f=f"/tmp/claude-0/s/562311953144/scratchpad/scn.xlsx"
    env=dict(os.environ, OV=json.dumps(ov)); env.pop("SCN",None)
    subprocess.run(["python3","build_xlsx.py",f],env=env,check=True,capture_output=True)
    r=json.loads(subprocess.run(["python3",REC,f,"90"],capture_output=True,text=True).stdout)
    assert r["status"]=="success", r
    ws=load_workbook(f,data_only=True)["사업비총괄"]
    tot=ws["B10"].value
    out.append({"name":n,"cond":c,"total":tot,"diff":250000000-tot,
               "contract":ws["B4"].value,"gov":ws["B5"].value})
    print(n, f"{tot:,}", f"도급 {ws['B4'].value:,} 관급 {ws['B5'].value:,}")
json.dump(out,open("scn.json","w"),ensure_ascii=False)
