"""日本語版の生成スクリプトを英語版に置き換える。訳語は translations_en.json で管理する。"""
import json, os, re

HERE = os.path.dirname(os.path.abspath(__file__))


def to_english(s):
    table = json.load(open(os.path.join(HERE, "translations_en.json"), encoding="utf-8"))
    table.sort(key=lambda t: -len(t[0]))          # 長い文から先に置き換える
    for n, (ja, _) in enumerate(table):
        s = s.replace(ja, f"\x01{n}\x02")
    s=re.sub('\x01(\\d+)\x02',lambda m:table[int(m[1])][1].replace("requester's","requester"),s)
    s=s.replace('Notes*','Memo').replace("グループ業務管理表.xlsx","Group_Task_Tracker.xlsx")
    s=s.replace("('Priority',8","('Priority',10").replace("('Days left',8","('Days left',10").replace("('Task No.',9)","('Task No.',10)").replace("('First review',10)","('First review',12)").replace("('Category',14","('Category',16").replace("('Requester',12","('Requester',14").replace("('Assignee',12)","('Assignee',14)").replace("('Open',11)","('Open',11)")
    s=s.replace("A=20,B=3,C=20,D=15,E=20,F=3,G=26,H=2,I=2,J=24,K=14,L=72,M=3,N=14,O=3,P=22","A=20,B=3,C=21,D=20,E=20,F=3,G=32,H=2,I=2,J=24,K=14,L=88,M=3,N=19,O=3,P=24").replace("column_dimensions['L'].width=28","column_dimensions['L'].width=34").replace("('Done, last 30 days',15)","('Done, last 30 days',19)").replace("B'].width=105","B'].width=130")
    s=s.replace("('Cause of\\ndelay / rework',22)","('Cause of\\ndelay / rework',30)")
    assert s.count('return f"Task Log!$')==1; s=s.replace('return f"Task Log!$',"return f\"'Task Log'!$")
    assert s.count("H.column_dimensions['A'].width=30")==1; s=s.replace("H.column_dimensions['A'].width=30","H.column_dimensions['A'].width=38")
    s=s.replace("('Effective due',12)","('Effective due',14)")
    return s
