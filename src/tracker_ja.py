"""グループ業務管理表（日本語版）を作る。直接実行せず、build.py から呼び出す。"""
from openpyxl import Workbook
from openpyxl.styles import *
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation as DV
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import get_column_letter as L, column_index_from_string as ci
from datetime import date as D
FN="Meiryo UI"
def f(**k): k.setdefault('size',10); return Font(name=FN,**k)
def fill(c): return PatternFill('solid',fgColor=c)
NAVY,TEAL,SL,GREY,INP='1F3A5F','2E6F6A','667085','F2F4F7','FFF9E5'
th=Side(style='thin',color='D0D5DD'); BD=Border(left=th,right=th,top=th,bottom=th)
C=Alignment(horizontal='center',vertical='center',wrap_text=True)
LW=Alignment(horizontal='left',vertical='center',wrap_text=True)
PL=Alignment(vertical='center')
wb=Workbook(); V=wb.active; V.title='会議ビュー'
T=wb.create_sheet('業務台帳'); M=wb.create_sheet('担当者別'); K=wb.create_sheet('月次KPI'); S=wb.create_sheet('設定'); H=wb.create_sheet('使い方')
def put(w,a,v,font=None,al=None,fl=None,nf=None,bd=None):
    c=w[a]; c.value=v; c.font=font or f(); c.alignment=al or LW
    if fl:c.fill=fill(fl)
    if nf:c.number_format=nf
    if bd:c.border=BD
def head(w,a,v,col=NAVY): put(w,a,v,f(bold=True,color='FFFFFF'),C,col,bd=1)
def note(w,a,v,**k): put(w,a,v,f(color=SL,size=9),PL)
for w,t in((V,'グループ業務 会議ビュー'),(T,'業務台帳'),(M,'担当者別の状況'),(K,'月次KPI'),(S,'設定'),(H,'使い方')):
    w.sheet_view.showGridLines=False; put(w,'A1',t,f(bold=True,size=16,color=NAVY),PL); w.row_dimensions[1].height=30
R0,R1=5,1004
def r(c): return f"業務台帳!${c}${R0}:${c}${R1}"
BASE,NEAR='設定!$K$25','設定!$K$12'; DF='yyyy/mm/dd'; NM=30
import os
SAMPLE=os.environ.get('TRACKER_SAMPLE')=='1'   # 1=サンプル入り、それ以外=空欄
# ---- 設定
note(S,'A2','黄色のセルを編集すると、台帳の選択肢と判定に反映されます。')
for a,v in {'A4':'依頼者','C4':'担当者（メンバー）','D4':'使える日数/週','N4':'会社の休日','P4':'ステータス（変更不可）','E4':'業務種別','G4':'遅れ・差戻しの原因','J4':'項目','K4':'値','L4':'説明'}.items(): head(S,a,v)
put(S,'C5','全員',f(color=SL),fl=GREY,bd=1)
CA=['依頼内容・要件の不足','仕様・優先度の変更','見積りの甘さ','他業務の割り込み','他部署・情報待ち','確認不足・ミス','その他']
TY=['開発・設計','評価・試験','調査・解析','資料作成','会議・調整','その他']
put(S,'E5','全種別',f(color=SL),fl=GREY,bd=1)
for i in range(15): put(S,f'E{6+i}',TY[i] if i<6 else None,fl=INP,bd=1)
ST=['Not Started','In Progress','Completed','Cancelled']
for i in range(NM):
    put(S,f'A{5+i}',f'依頼者{"ABC"[i]}' if i<3 else None,fl=INP,bd=1); put(S,f'C{6+i}',f'メンバー{"ABCD"[i]}' if i<4 else None,fl=INP,bd=1)
for i in range(10): put(S,f'G{5+i}',CA[i] if i<7 else None,fl=INP,bd=1)
for i,s in enumerate(ST): put(S,f'P{5+i}',s,fl=GREY,bd=1)
SROW={0: 25, 1: 12, 2: 6, 3: 8, 4: 9, 5: 10, 6: 13, 7: 22, 8: 17, 9: 18, 10: 19, 11: 23, 12: 7, 13: 16, 14: 15, 15: 20}
for i,(a,b,nf,d) in enumerate([('基準日','=TODAY()',DF,'通常はこのまま（今日の日付）。過去時点で見たいときだけ上書き'),
('期限間近とみなす日数',3,'0"日前"','暦日。残日数がこの値以下で「期限間近」と表示'),
('KPI集計の開始月',D(2026,4,1),'yyyy/mm','この月から集計する。日付は月のどの日でもよい（例: 2026/4/1）'),
('OTD目標',.9,'0%','仮置きの値。実際の目標に変更'),('FCA目標',.9,'0%','仮置きの値。実際の目標に変更'),('FTR目標',.9,'0%','仮置きの値。実際の目標に変更'),('着手遅れとみなす日数',7,'0"日前"','暦日。Not Startedのまま残日数がこの値以下で「着手遅れ」と表示'),
('使える日数の標準',3,'0.0"日/週"','会議や定常業務を除き、台帳の業務に使える日数。担当者ごとの欄が空欄の人に使う'),
('サイズS',1,'0.0#"日"','1日程度の業務'),('サイズM',2,'0.0#"日"','2日程度の業務。サイズが空欄の業務もMとして計算'),('サイズL',5,'0.0#"日"','1週間程度の業務'),
('In Progressの残り',.5,'0%','In Progressの業務は、サイズの日数にこの割合を掛けて残りの作業とみなす'),('KPIの表示月数',24,'0"か月"','KPI集計の開始月から何か月分を表示するか。1〜36の整数で入力'),('サイズSS',.5,'0.0#"日"','半日程度の業務'),('サイズSSS',.25,'0.0#"日"','2時間程度の業務'),('サイズLL',10,'0.0#"日"','2週間程度の業務')]):
    put(S,f'J{SROW[i]}',a,bd=1); put(S,f'K{SROW[i]}',b,al=C,fl=INP,nf=nf,bd=1); put(S,f'L{SROW[i]}',d,f(color=SL),bd=1)
for q,t in [(5, 'KPI'), (11, 'アラート'), (14, '業務サイズ（日数の目安）'), (21, '業務負荷'), (24, '基準日（通常は変更しない）')]:
    S.merge_cells(f'J{q}:L{q}'); put(S,f'J{q}',t,f(bold=True,color=NAVY),PL,'DCE6F1',bd=1)
    for c in 'KL': S[f'{c}{q}'].border=BD
for c,w in dict(A=20,B=3,C=20,D=15,E=20,F=3,G=26,H=2,I=2,J=24,K=14,L=72,M=3,N=14,O=3,P=22).items(): S.column_dimensions[c].width=w
for i in range(NM): put(S,f'D{6+i}',2 if (i==1 and SAMPLE) else None,al=C,fl=INP,nf='0.0"日"',bd=1)
put(S,'D5',None,fl=GREY,bd=1)
for i in range(40): put(S,f'N{5+i}',None,al=C,fl=INP,nf=DF,bd=1)
# ---- 台帳
note(T,'A2','黄色は必ず入力、青は状況に応じて入力、白は任意です。灰色は自動計算のため入力できません。業務No.は記入済みなので、上の空行から順に使ってください。')
ORG='FFC78A'
REQ,SIT,OPT='FFF2B8','DCEBFA','FFFFFF'   # 必須・状況に応じて・任意
KIND=dict.fromkeys('CDEHI','必須'); KIND.update(dict.fromkeys('JKLMNOP','状況')); KIND.update(dict.fromkeys('BFGQ','任意'))
CELL={'必須':REQ,'状況':SIT,'任意':OPT}; HEAD={'必須':'F5C842','状況':'8FBCE6','任意':'E9ECF0'}
lg=lambda a,v,c,t='1F2937': put(T,a,v,f(bold=True,size=9,color=t),C,c,bd=1)
lg('C1','必須',REQ); lg('D1','入力もれ（今すぐ入力が必要）',ORG,'7A3E00'); lg('E1','状況に応じて',SIT); lg('F1','任意',OPT)
T.merge_cells('G1:H1'); lg('G1','自動（入力しない）','DDE1E7','475467'); T['H1'].border=BD
def band(a,b,v,col): T.merge_cells(f'{a}3:{b}3'); put(T,a+'3',v,f(bold=True,color='FFFFFF'),C,col)
band('A','I','① 登録するときに入力する',NAVY); band('J','Q','② 進捗に応じて入力する',TEAL); band('R','Y','入力しない（自動計算）',SL)
HD=[('業務No.',9),('依頼者\n（任意）',14),('担当者\n（必須）',14),('業務内容\n（必須）',36),('業務種別\n（必須）',16),('優先度\n（任意・空欄＝中）',18),('サイズ\n（任意・空欄＝M）',18),('依頼日\n（必須）',12),('完了期日（当初）\n（必須）',16),
('調整後の期限\n（変更時のみ）',14),('ステータス\n（着手・中止したとき）',21),('完了日\n（完了時に必須）',15),('初回確認\n（完了時に必須）',15),('次アクション\n（着手したら）',34),('次アクション期日\n（着手したら）',17),('遅れ・差戻しの原因\n（該当時に必須）',30),('メモ\n（任意）',28),
('有効期限',12),('残日数',8),('アラート',19),('OTD',7),('FCA',7),('FTR',7),('並び順',9),('ステータス\n（自動判定）',15),('残り作業',9),('今週',9),('来週',9),('2週後',9),('3週後',9),('種別キー',9),('担当キー',9)]
for i,(h,w) in enumerate(HD):
    c=L(i+1); T.column_dimensions[c].width=w
    if c in KIND: put(T,c+'4',h,f(bold=True,color='1F2937'),C,HEAD[KIND[c]],bd=1)
    else: head(T,c+'4',h,SL)
T.row_dimensions[4].height=40
d=lambda m,x,y=2026:D(y,m,x)
A_,B_,C_='依頼者A','依頼者B','依頼者C'; a_,b_,c_,d_=['メンバー'+x for x in'ABCD']
SM=[
(A_,a_,'診断仕様書の改訂','中',d(10,1),d(10,16),None,'Completed',d(10,15),'OK',None,None,None,None),
(B_,b_,'評価データの集計と報告','高',d(10,5),d(10,23),d(10,30),'Completed',d(10,29),'OK',None,None,CA[4],'測定データの受領が1週間遅れ'),
(A_,c_,'テストケース作成（50件）','中',d(10,12),d(10,30),None,'Completed',d(11,4),'差戻し',None,None,CA[0],'期待値の記載ルールが未定だった'),
(C_,d_,'操作マニュアルの更新','低',d(11,2),d(11,13),None,'Completed',d(11,12),'OK',None,None,None,None),
(B_,b_,'不具合ログの一次解析','高',d(11,9),d(11,20),None,'Completed',d(11,20),'差戻し',None,None,CA[5],None),
(A_,c_,'他車種との比較表作成','中',d(11,16),d(11,27),d(12,4),'Completed',d(12,3),'OK',None,None,CA[1],'対象車種を追加'),
(C_,a_,'技術資料の翻訳','低',d(11,24),d(12,11),None,'Completed',d(12,10),'OK',None,None,None,None),
(B_,c_,'試験結果のグラフ化','高',d(12,1),d(12,18),None,'In Progress',None,'差戻し','軸の単位を直して再提出',d(12,25),None,None),
(A_,b_,'評価手順書のレビュー反映','中',d(12,7),d(12,22),d(12,28),'In Progress',None,None,'依頼者Aに最終確認を依頼',d(12,28),None,None),
(C_,a_,'部品リストの整備','中',d(12,14),d(12,30),None,'In Progress',None,None,'型番不明の3点を問い合わせ',d(12,29),None,None),
(B_,b_,'会議資料テンプレートの作成','低',d(12,18),d(1,15,2027),None,'In Progress',None,None,'構成案を共有',d(1,8,2027),None,None),
(A_,d_,'データベース項目の棚卸し','中',d(12,25),d(1,22,2027),None,None,None,None,'対象範囲を決める',d(1,7,2027),None,None),
(C_,c_,'月次報告の数値取りまとめ','高',d(12,24),d(1,4,2027),None,None,None,None,'集計元データを依頼',d(12,28),None,None),
(B_,a_,'過去不具合の傾向調査','中',d(12,21),d(1,13,2027),None,'In Progress',None,None,None,None,None,None),
]
SM=[(*x[:3],TY[k],x[3],z,*x[4:]) for x,k,z in zip(SM,[0,1,1,3,2,2,3,1,1,3,3,2,3,2],['L','L','M','M','M','L','M','SS','M','M','L','M','L','L'])]
if not SAMPLE: SM=[]   # 空欄版はサンプルを入れない
STALL=['次アクション遅れ','着手遅れ','次アクション未設定']
INVALID=['業務内容未入力','担当者未入力','期日未入力','完了日未入力','完了日が未来','初回確認未入力','原因未入力','一覧にない値','依頼日未入力']
MON=f'({BASE}-WEEKDAY({BASE},2)+1)'
WS=lambda k: BASE if k==0 else f'({MON}+{7*k})'
WD=lambda a,b: f'IF({b}<{a},0,NETWORKDAYS({a},{b},設定!$N$5:$N$44))'
for i in range(R0,R1+1):
    n=i-R0; vals=[f'T-{n+1:04d}',*(SM[n] if n<len(SM) else [None]*16)]
    for j,v in enumerate(vals):
        c=T.cell(i,j+1,v); c.font=f(); c.border=BD; c.fill=fill(GREY if j==0 else CELL[KIND[L(j+1)]]); c.alignment=LW if j in(3,13,15,16) else C
        if j in(7,8,9,11,14): c.number_format=DF
    e=f'$Y{i}=""'; done=f'$Y{i}="Completed"'
    chk=[('$D{i}=""','業務内容未入力')]
    al='""'
    BADV=f'OR(COUNTIF(設定!$P$5:$P$8,$Y{i})=0,AND($F{i}<>"",$F{i}<>"高",$F{i}<>"中",$F{i}<>"低"),AND($G{i}<>"",$G{i}<>"SSS",$G{i}<>"SS",$G{i}<>"S",$G{i}<>"M",$G{i}<>"L",$G{i}<>"LL"),AND($M{i}<>"",$M{i}<>"OK",$M{i}<>"差戻し"))'
    OUT=f'AND(NOT({done}),OR(COUNTIF(設定!$C$6:$C$35,$C{i})=0,AND($E{i}<>"",COUNTIF(設定!$E$6:$E$20,$E{i})=0)))'
    for cond,msg in reversed([(e,''),(f'$D{i}=""','業務内容未入力'),(BADV,''.join(['一覧にない値'])),(f'$Y{i}="Cancelled"',''),(f'$C{i}=""','担当者未入力'),(OUT,'一覧にない値'),(f'$H{i}=""','依頼日未入力'),(f'$I{i}=""','期日未入力'),
      (f'AND({done},$L{i}="")','完了日未入力'),(f'$L{i}>{BASE}','完了日が未来'),
      (f'AND({done},$M{i}="")','初回確認未入力'),(f'AND({done},$P{i}="",OR($U{i}="×",$V{i}="×",$W{i}="×"))','原因未入力'),(done,''),
      (f'$S{i}<0','期限超過'),(f'$S{i}=0','本日期限'),(f'$S{i}<={NEAR}','期限間近'),(f'AND($O{i}<>"",$O{i}<{BASE})','次アクション遅れ'),
      (f'AND($Y{i}="Not Started",$S{i}<=設定!$K$13)','着手遅れ'),(f'AND($Y{i}="In Progress",$N{i}="")','次アクション未設定')]):
        al=f'IF({cond},"{msg}",{al})'
    al=al.replace(f'$L{i}>{BASE}',f'N($L{i})>{BASE}')
    fm=[f'=IF($J{i}<>"",$J{i},IF($I{i}<>"",$I{i},""))',
     f'=IF(OR({e},{done},$Y{i}="Cancelled",$L{i}<>"",$R{i}=""),"",$R{i}-{BASE})','='+al,
     *[f'=IF(OR({e},$Y{i}="Cancelled",${x}{i}=""),"",IF($L{i}<>"",IF($L{i}<=${x}{i},"○","×"),IF({done},"",IF(${x}{i}<{BASE},"×",""))))' for x in 'RI'],
     f'=IF(OR({e},$Y{i}="Cancelled",$L{i}=""),"",IF($M{i}="OK","○",IF($M{i}="差戻し","×","")))',
     f'=IF(OR({e},AND(OR({done},$Y{i}="Cancelled"),$T{i}="")),"",IF(OR(会議ビュー!$C$2="全員",会議ビュー!$C$2=$C{i}),IF($R{i}="",99999,$R{i})+IF($F{i}="高",0,IF($F{i}="低",0.2,0.1))+ROW()/100000,""))',
     f'=IF(COUNTA($B{i}:$Q{i})=0,"",IF(AND($L{i}<>"",$K{i}<>"Cancelled"),"Completed",IF($K{i}="","Not Started",$K{i})))',
     f'=IF(OR($Y{i}="Not Started",$Y{i}="In Progress"),IF($G{i}="SSS",設定!$K$15,IF($G{i}="SS",設定!$K$16,IF($G{i}="S",設定!$K$17,IF($G{i}="L",設定!$K$19,IF($G{i}="LL",設定!$K$20,設定!$K$18)))))*IF($Y{i}="In Progress",設定!$K$23,1),"")',
     *[f'=IF(OR($Z{i}="",$R{i}=""),"",'+(f'IF({WD(BASE,f"$R{i}")}<=0,$Z{i},' if k==0 else f'IF({WD(BASE,f"$R{i}")}<=0,0,')+f'IF($R{i}<{WS(k)},0,$Z{i}*MAX(0,{WD(WS(k),f"MIN($R{i},{MON}+{7*k+6})")})/{WD(BASE,f"$R{i}")})))' for k in range(4)],
     f'=IF($Y{i}="","",IF(OR($E{i}="",COUNTIF(設定!$E$6:$E$20,$E{i})=0),"§未",$E{i}))',
     f'=IF(OR($Y{i}="",$C{i}=""),"",IF(COUNTIF(設定!$C$6:$C$35,$C{i})=0,"§外",$C{i}))']
    for j,v in enumerate(fm):
        c=T.cell(i,18+j,v); c.font=f(color='475467'); c.fill=fill(GREY); c.border=BD; c.alignment=C
    T.cell(i,18).number_format=DF; T.cell(i,19).number_format='0'
    T.row_dimensions[i].height=30 if n<len(SM) else 22
for x in('X','Z','AA','AB','AC','AD','AE','AF'): T.column_dimensions[x].hidden=True
T.freeze_panes='E5'; T.auto_filter.ref=f'A4:Y{R1}'
def dv(w,rng,msg=None,**k):
    x=DV(allow_blank=True,showErrorMessage=True,errorTitle='入力値の確認',**k)
    if msg: x.promptTitle,x.prompt,x.showInputMessage=msg[0],msg[1],True
    w.add_data_validation(x); x.add(rng)
def lst(col,s,n): return f'OFFSET(設定!${col}${s},0,0,MAX(1,COUNTA(設定!${col}${s}:${col}${s+n-1})),1)'
PICK='一覧から選んでください。'
for col,src,m,err in(('B',lst('A',5,NM),None,'「設定」の依頼者に追加してください。'),('C',lst('C',6,NM),None,'「設定」の担当者に追加してください。'),('E',lst('E',6,15),None,'「設定」の業務種別に追加してください。'),('F','"高,中,低"',None,PICK),('G','"SSS,SS,S,M,L,LL"',('サイズ','SSS=2時間、SS=半日、S=1日、M=2日、L=1週間、LL=2週間が目安（設定で変更可）。空欄はMとして計算'),PICK),
 ('K','設定!$P$5:$P$8',None,PICK),('M','"OK,差戻し"',('初回確認','依頼者による1回目の確認結果。再提出でOKになっても「差戻し」のまま残す'),PICK),
 ('P',lst('G',5,10),('原因','期限変更・遅れ・差戻しがあった業務だけ選ぶ'),PICK)):
    dv(T,f'{col}{R0}:{col}{R1}',m,type='list',formula1=src,error=err)
for col,m in {'H':None,'I':('完了期日（当初）','最初に約束した期日。後から変更しない（FCAの基準）'),'J':('調整後の期限','期限を変えたときだけ入力。空欄なら当初期日で判定'),'L':('完了日','依頼者がOKした日。入力すると、自動でCompletedとして扱う（ステータスの変更は不要）'),'O':None}.items():
    dv(T,f'{col}{R0}:{col}{R1}',m,type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/12/28）。')
RED,AMB,PUR,GRN=('FDE2E0','B42318'),('FFEFC7','93590A'),('E9E3FB','5B34B5'),('DDF3E4','1B6E3C')
def cf(w,rng,x,co,b=True): w.conditional_formatting.add(rng,FormulaRule(formula=[x],fill=fill(co[0]) if co[0] else None,font=Font(color=co[1],bold=b)))
def alerts(w,rng,c):
    cf(w,rng,f'{c}="期限超過"',RED); cf(w,rng,f'OR({c}="本日期限",{c}="期限間近",{c}="次アクション遅れ",{c}="着手遅れ",{c}="次アクション未設定")',AMB); cf(w,rng,f'{c}<>""',PUR)
alerts(T,f'T{R0}:T{R1}',f'$T{R0}')
cf(T,f'U{R0}:W{R1}',f'U{R0}="×"',RED); cf(T,f'U{R0}:W{R1}',f'U{R0}="○"',GRN)
cf(T,f'A{R0}:A{R1}',f'$Y{R0}=""',(None,'B8C0CC'),False)
LIVE=f'$Y{R0}<>"",$Y{R0}<>"Cancelled"'
for c in 'CDEHI': cf(T,f'{c}{R0}:{c}{R1}',f'AND({LIVE},${c}{R0}="")',(ORG,'7A3E00'),False)
T.conditional_formatting.add(f'K{R0}:K{R1}',FormulaRule(formula=[f'AND($L{R0}<>"",$Y{R0}="Completed",$K{R0}<>"Completed")'],font=Font(color='98A2B3',strike=True)))
for c in 'LM': cf(T,f'{c}{R0}:{c}{R1}',f'AND($Y{R0}="Completed",${c}{R0}="")',(ORG,'7A3E00'),False)
cf(T,f'N{R0}:N{R1}',f'AND($Y{R0}="In Progress",$N{R0}="")',(ORG,'7A3E00'),False)
cf(T,f'P{R0}:P{R1}',f'AND($Y{R0}="Completed",$P{R0}="",OR($U{R0}="×",$V{R0}="×",$W{R0}="×"))',(ORG,'7A3E00'),False)
cf(T,f'A{R0}:Q{R1}',f'OR($Y{R0}="Completed",$Y{R0}="Cancelled")',(None,'98A2B3'),False)
cf(T,f'F{R0}:F{R1}',f'$F{R0}="高"',(None,RED[1]))
dv(S,'D6:D35',('使える日数/週','会議や定常業務を除き、台帳の業務に使える日数。空欄なら標準の日数で計算'),type='decimal',operator='between',formula1='0.1',formula2='7',error='0.1〜7の数字で入力してください。')
dv(S,'K7',('KPIの表示月数','1〜36の整数。例: 6＝半年、12＝1年、24＝2年'),type='whole',operator='between',formula1='1',formula2='36',error='1〜36の整数で入力してください。')
dv(S,'N5:N44',('会社の休日','土日以外の休みを1日ずつ入力。負荷率の計算から除く'),type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/12/29）。')
# ---- KPI
from openpyxl.chart import LineChart
from openpyxl.chart.axis import DateAxis
MX=36; K0,K1=8,8+MX-1; KT,KG=6,7   # 月の行、合計行、目標行
put(K,'A2','担当者で絞り込み',f(bold=True),PL); K.merge_cells('C2:D2'); put(K,'C2','全員',f(bold=True),C,INP,bd=1); K['D2'].border=BD
dv(K,'C2',type='list',formula1=lst('C',5,NM+1),error=PICK)
def sel(s): return f'{r("C")},IF({s}="全員","<>§",{s})'
KS=sel('$C$2')+f',{r("E")},IF($H$2="全種別","<>§",$H$2)'
K.merge_cells('F2:G2'); put(K,'F2','業務種別で絞り込み',f(bold=True),Alignment(horizontal='right',vertical='center')); K.merge_cells('H2:I2'); put(K,'H2','全種別',f(bold=True),C,INP,bd=1); K['I2'].border=BD
dv(K,'H2',type='list',formula1=lst('E',5,16),error=PICK)
note(K,'A3','=TEXT($BA$2,"yyyy/mm")&" 〜 "&TEXT(EDATE($BA$2,$BA$3-1),"yyyy/mm")&"（"&$BA$3&"か月）。期間は「設定」のKPI集計の開始月と表示月数で変えられます。"')
K['BA2']='=DATE(YEAR(設定!$K$6),MONTH(設定!$K$6),1)'; K['BA2'].number_format=DF
K['BA3']='=IF(N(設定!$K$7)<1,24,MIN(36,INT(設定!$K$7)))'
K.merge_cells('A4:A5'); head(K,'A4','月'); K['A5'].border=BD
for k,(c,h,j,m) in enumerate([('B','OTD（調整後の期限の順守率）','U','R'),('E','FCA（当初期日の順守率）','V','I'),('H','FTR（一発OK率）','W','L')]):
    a,b,p=[L(ci(c)+q) for q in range(3)]
    K.merge_cells(f'{a}4:{p}4'); head(K,f'{a}4',h)
    for x,t in zip((a,b,p),('対象件数','○件数','率')): head(K,f'{x}5',t,SL)
    for i in range(K0,K1+1):
        q=f'{r(m)},">="&$A{i},{r(m)},"<"&EDATE($A{i},1),{KS}'; e=f'IF($A{i}="","",'
        put(K,f'{b}{i}',f'={e}COUNTIFS({r(j)},"○",{q}))',al=C); put(K,f'{a}{i}',f'={e}{b}{i}+COUNTIFS({r(j)},"×",{q}))',al=C)
        put(K,f'{p}{i}',f'={e}IF({a}{i}=0,"-",{b}{i}/{a}{i}))',f(bold=True),C,nf='0.0%')
    for x in(a,b): put(K,f'{x}{KT}',f'=SUM({x}{K0}:{x}{K1})',f(bold=True),C,GREY,bd=1); put(K,f'{x}{KG}',None,fl=GREY,bd=1)
    put(K,f'{p}{KT}',f'=IF({a}{KT}=0,"-",{b}{KT}/{a}{KT})',f(bold=True),C,GREY,'0.0%',1); put(K,f'{p}{KG}',f'=設定!$K${8+k}',f(),C,GREY,'0%',1)
    for rg,t in((f'{p}{K0}:{p}{K1}',f'{p}{K0}'),(f'{p}{KT}',f'{p}{KT}')): cf(K,rg,f'AND(ISNUMBER({t}),{t}<{p}${KG})',RED)
    hc=['BC','BD','BE'][k]
    for i in range(K0,K1+1): K[f'{hc}{i}']=f'=設定!$K${8+k}'
for i in range(K0,K1+1):
    n=i-K0
    put(K,f'A{i}',f'=IF({n}<$BA$3,EDATE($BA$2,{n}),"")',f(bold=True),C,nf='yyyy/mm')
    K[f'BB{i}']=f'=EDATE($BA$2,MIN({n},$BA$3-1))'; K[f'BB{i}'].number_format='yyyy/mm'
K.conditional_formatting.add(f'A{K0}:A{K1}',FormulaRule(formula=[f'$A{K0}<>""'],fill=fill(GREY),border=BD))
K.conditional_formatting.add(f'B{K0}:J{K1}',FormulaRule(formula=[f'$A{K0}<>""'],border=BD))
put(K,f'A{KT}','合計',f(bold=True),C,GREY,bd=1); put(K,f'A{KG}','目標',f(bold=True),C,GREY,bd=1)
K.merge_cells('L4:M4'); head(K,'L4','遅れ・差戻しの原因（表示期間）'); K['M4'].border=BD; head(K,'L5','原因',SL); head(K,'M5','件数',SL)
PR=f'{r("Y")},"<>Cancelled",{r("R")},">="&$BA$2,{r("R")},"<"&EDATE($BA$2,$BA$3),{KS}'
for i in range(10):
    put(K,f'L{6+i}',f'=IF(設定!$G${5+i}="","",設定!$G${5+i})',bd=1)
    put(K,f'M{6+i}',f'=IF(L{6+i}="","",COUNTIFS({r("P")},L{6+i},{PR}))',al=C,bd=1)
K.conditional_formatting.add('M6:M15',DataBarRule(start_type='num',start_value=0,end_type='max',color='E08E2B'))
put(K,'L16','一覧にない原因',bd=1); put(K,'M16',f'=COUNTIFS({r("P")},"<>",{PR})-SUM(M6:M15)',al=C,bd=1)
for i,t in enumerate(['有効期限の月で集計','【集計のルール】','OTD：有効期限の月','FCA：当初期日の月','FTR：完了日の月','未完了で期限を過ぎた業務は×','期限前の業務は対象外','目標未達は赤']): note(K,f'L{17+i+(i>0)}',t)
for c in 'ABCDEFGHIJ': K.column_dimensions[c].width=12
K.column_dimensions['K'].width=3; K.column_dimensions['L'].width=28; K.column_dimensions['M'].width=14; K.column_dimensions['N'].width=3
for c in('BA','BB','BC','BD','BE'): K.column_dimensions[c].hidden=True
def kdate(ch):
    ch.x_axis=DateAxis(crossAx=100); ch.x_axis.number_format='yyyy/mm'; ch.x_axis.baseTimeUnit='months'; ch.x_axis.majorTimeUnit='months'; ch.x_axis.delete=False; ch.y_axis.crossAx=500
    ch.set_categories(Reference(K,min_col=ci('BB'),min_row=K0,max_row=K1))
def kbar(t,cols,at,h,tg=None):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.height=h; ch.width=27; ch.roundedCorners=False; ch.gapWidth=60
    for p,n,co in cols:
        ch.add_data(Reference(K,min_col=ci(p),min_row=K0,max_row=K1)); s=ch.series[-1]; s.tx=SeriesLabel(v=n); s.graphicalProperties.solidFill=co
    kdate(ch); ch.y_axis.delete=False
    ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1; ch.y_axis.majorUnit=.2; ch.y_axis.number_format='0%'
    ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC'))
    ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False
    if tg:
        lc=LineChart(); lc.add_data(Reference(K,min_col=ci(tg),min_row=K0,max_row=K1)); z=lc.series[0]; z.tx=SeriesLabel(v='目標'); z.smooth=False; z.marker.symbol='none'
        z.graphicalProperties.line.solidFill='D92D20'; z.graphicalProperties.line.width=25400; z.graphicalProperties.line.dashStyle='dash'
        kdate(lc); ch+=lc
    ch.visible_cells_only=False; K.add_chart(ch,at)
kbar('OTD / FCA / FTR の月次推移',[('D','OTD','1F3A5F'),('G','FCA','E08E2B'),('J','FTR','3A9D8F')],'O3',8)
kbar('OTD（調整後の期限の順守率）と目標',[('D','OTD','1F3A5F')],'O20',7.5,'BC')
kbar('FCA（当初期日の順守率）と目標',[('G','FCA','E08E2B')],'O36',7.5,'BD')
kbar('FTR（一発OK率）と目標',[('J','FTR','3A9D8F')],'O52',7.5,'BE')
K.freeze_panes='B8'
# ---- 担当者別
note(M,'A2','メンバーは「設定」から自動で表示されます。業務の偏りと遅れの確認用です。')
MH=[('担当者',18),('未完了',11),('Not Started',12),('In Progress',12),('優先度「高」',12),('期限超過',11),('7日以内に期限',14),('入力要確認',12),('直近30日の完了',15)]
for i,(h,w) in enumerate(MH): head(M,f'{L(i+1)}4',h); M.column_dimensions[L(i+1)].width=w
M.row_dimensions[4].height=24
def bad(q): return '+'.join(f'COUNTIFS({r("T")},"{x}",{q})' for x in INVALID)
def two(core,q): return '+'.join(f'COUNTIFS({r("Y")},"{x}",{core}{q})' for x in ST[:2])
for i in range(5,5+NM+3):
    if i==5+NM+2: nm='合計'
    elif i==5+NM+1: nm='一覧にない担当者'
    elif i==5+NM: nm='担当者未入力'
    else: nm=f'=IF(設定!$C${i+1}="","",設定!$C${i+1})'
    tot=i==5+NM+2
    q=f'{r("AF")},""' if i==5+NM else f'{r("AF")},"§外"' if i==5+NM+1 else f'{r("AF")},$A{i}'
    put(M,f'A{i}',nm,f(bold=True),fl=GREY if i>=5+NM else None,bd=1)
    Q=f'{r("S")}'
    fs=[f'C{i}+D{i}',f'COUNTIFS({r("Y")},"Not Started",{q})',f'COUNTIFS({r("Y")},"In Progress",{q})',two(f'{r("F")},"高",',q),f'COUNTIFS({Q},"<0",{q})',f'COUNTIFS({Q},">=0",{Q},"<=7",{q})',bad(q),
        f'COUNTIFS({r("Y")},"Completed",{r("L")},">"&{BASE}-30,{r("L")},"<="&{BASE},{q})']
    for j,x in enumerate(fs):
        c=L(j+2); put(M,f'{c}{i}',f'=SUM({c}5:{c}{i-1})' if tot else f'=IF($A{i}="","",{x})',f(bold=tot or j==0),C,GREY if i>=5+NM else None,bd=1)
    if not tot and i<5+NM and i>=5+10: M.row_dimensions[i].hidden=True
M.merge_cells('R3:V3'); put(M,'R3','期限が来る週（未完了の件数）',f(bold=True,color='FFFFFF'),C,TEAL)
M.column_dimensions['J'].width=3
def wkc(k,q):
    if k==4: return f'COUNTIFS({r("S")},">="&({MON}+28-{BASE}),{q})'
    lo='0' if k==0 else f'({MON}+{7*k}-{BASE})'
    return f'COUNTIFS({r("S")},">="&{lo},{r("S")},"<"&({MON}+{7*k+7}-{BASE}),{q})'
for k in range(5):
    c='RSTUV'[k]; M.column_dimensions[c].width=14
    nm=['今週','来週','2週後','3週後'][k] if k<4 else ''
    head(M,c+'4',f'="{nm}"&CHAR(10)&TEXT({BASE if k==0 else f"{MON}+{7*k}"},"m/d")&"〜"&TEXT({MON}+{7*k+6},"m/d")' if k<4 else 'それ以降',TEAL)
    for i in range(5,5+NM+3):
        tot=i==5+NM+2; q=f'{r("AF")},""' if i==5+NM else f'{r("AF")},"§外"' if i==5+NM+1 else f'{r("AF")},$A{i}'
        put(M,f'{c}{i}',f'=SUM({c}5:{c}{i-1})' if tot else f'=IF($A{i}="","",{wkc(k,q)})',f(bold=tot),C,GREY if i>=5+NM else None,bd=1)
M.row_dimensions[4].height=34
from openpyxl.formatting.rule import ColorScaleRule
M.conditional_formatting.add(f'R5:U{5+NM+1}',ColorScaleRule(start_type='num',start_value=0,start_color='FFFFFF',end_type='num',end_value=5,end_color='F08C2E'))
note(M,f'R{5+NM+3}','月〜日で集計。色は件数が多いほど濃く、5件以上で最も濃くなります。期限超過は含みません。')
M.merge_cells('K3:P3'); put(M,'K3','負荷率（その週の作業日数 ÷ 使える日数）',f(bold=True,color='FFFFFF'),C,NAVY); M.column_dimensions['J'].width=3; M.column_dimensions['Q'].width=3
for c,w in zip('KLMNOP',[14,13,13,13,13,14]): M.column_dimensions[c].width=w
head(M,'K4','使える日数\n/週'); head(M,'P4','残り作業\n（日）')
LK=['AA','AB','AC','AD']
WDW=f'MAX(1,{WD(BASE,f"({MON}+4)")})'
for k in range(4):
    head(M,'LMNO'[k]+'4',f'="{["今週","来週","2週後","3週後"][k]}"&CHAR(10)&TEXT({WS(k)},"m/d")&"〜"&TEXT({MON}+{7*k+6},"m/d")')
e=5+NM
for i in range(5,e+3):
    tot=i==e+2; oth=i in(e,e+1); g=GREY if i>=e else None
    crit='""' if i==e else '"§外"' if i==e+1 else f'$A{i}'
    put(M,f'K{i}',f'=SUM(K5:K{e-1})' if tot else '-' if oth else f'=IF($A{i}="","",IF(設定!$D${i+1}="",設定!$K$22,設定!$D${i+1}))',f(bold=tot),C,g,'0.0',1)
    put(M,f'P{i}',f'=SUM(P5:P{i-1})' if tot else f'=IF($A{i}="","",SUMIFS({r("Z")},{r("AF")},{crit}))',f(bold=tot),C,g,'0.0',1)
    for k in range(4):
        c='LMNO'[k]
        days=f'MAX(1,{WD(WS(k),f"({MON}+{7*k+4})")})/5'
        num=f'SUM({r(LK[k])})' if tot else f'SUMIFS({r(LK[k])},{r("AF")},{crit})'
        put(M,f'{c}{i}','-' if oth else f'=IF(K{i}=0,"-",{num}/(K{i}*{days}))' if tot else f'=IF($A{i}="","",{num}/(K{i}*{days}))',f(bold=True),C,g,'0%',1)
rg=f'L5:O{e-1}'
cf(M,rg,'AND(ISNUMBER(L5),ROUND(L5,2)>1)',RED); cf(M,rg,'AND(ISNUMBER(L5),ROUND(L5,2)>=0.8)',AMB); cf(M,rg,'AND(ISNUMBER(L5),L5>0)',GRN)
note(M,f'K{e+3}','赤：100%超　黄：80〜100%　緑：80%未満。期限超過の業務は今週に含めます。')
note(M,f'K{e+4}','残り作業を期限までの平日（休日を除く）に均等に割り振った目安です。担当者が未定の業務は「残り作業」だけ表示します。')
ch=BarChart(); ch.type='col'; ch.title='担当者別の負荷率（今後4週間）'; ch.height=8.5; ch.width=30; ch.roundedCorners=False
for c,n,co in zip('LMNO',['今週','来週','2週後','3週後'],['1F3A5F','5B8DB8','A9C4DC','D5DFEA']):
    ch.add_data(Reference(M,min_col=ci(c),min_row=5,max_row=e-1)); x=ch.series[-1]; x.tx=SeriesLabel(v=n); x.graphicalProperties.solidFill=co
ch.set_categories(Reference(M,min_col=1,min_row=5,max_row=e-1)); ch.x_axis.delete=ch.y_axis.delete=False
ch.y_axis.scaling.min=0; ch.y_axis.majorUnit=.5; ch.y_axis.number_format='0%'; ch.gapWidth=60
ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='C3CAD5'))
ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; M.add_chart(ch,f'A{e+6}')
e=5+NM
M.conditional_formatting.add(f'B5:B{e-1}',DataBarRule(start_type='num',start_value=0,end_type='max',color='8FB3D9'))
cf(M,f'F5:F{e+1}','AND(ISNUMBER(F5),F5>0)',RED); cf(M,f'H5:H{e+1}','AND(ISNUMBER(H5),H5>0)',PUR)
note(M,f'A{e+3}','メンバーが11人以上のときは、行番号14〜35を選び、右クリック→「再表示」で残りを表示します。'); M.freeze_panes='B5'
# ---- 業務種別別
Y=wb.create_sheet('業務種別別',3); Y.sheet_view.showGridLines=False
put(Y,'A1','業務種別ごとの進捗とKPI',f(bold=True,size=16,color=NAVY),PL); Y.row_dimensions[1].height=30
for a,t,b,v,nf in (('A','期間（開始月）','B','=設定!$K$6','yyyy/mm'),('C','期間（終了月）','D','=EDATE(B2,11)','yyyy/mm'),('F','担当者','G','全員',None)):
    put(Y,a+'2',t,f(bold=True),Alignment(horizontal='right',vertical='center')); put(Y,b+'2',v,f(bold=True),C,INP,nf,1)
Y.merge_cells('G2:H2'); Y['H2'].border=BD; Y.row_dimensions[2].height=22
dv(Y,'G2',type='list',formula1=lst('C',5,NM+1),error=PICK)
dv(Y,'B2',('期間','月初日を入力（例: 2027/4/1）'),type='date',operator='greaterThan',formula1='36526',error='月初日を入力してください（例: 2027/4/1）。')
dv(Y,'D2',('期間','月初日を入力（例: 2028/3/1）。その月末までを集計'),type='date',operator='greaterThan',formula1='36526',error='月初日を入力してください（例: 2028/3/1）。')
put(Y,'A3','=IF(D2<B2,"終了月が開始月より前になっています。",IF(COUNTA(設定!$E$6:$E$20)>8,"業務種別が9種類以上あります。行番号13〜21を選び、右クリック→「再表示」で残りの行とグラフが表示されます。","期限が期間内の業務を集計（Cancelledは除く）。黄色のセルで期間と担当者を変えられます。"))',f(color=SL,size=9),PL)
Y.merge_cells('A4:A5'); head(Y,'A4','業務種別'); Y['A5'].border=BD
Y.merge_cells('B4:G4'); head(Y,'B4','進捗'); Y.merge_cells('H4:J4'); head(Y,'H4','KPI',TEAL)
for c in 'CDEFGIJ': Y[c+'4'].border=BD
for c,h in zip('BCDEFGHIJ',['件数','Completed','In Progress','Not Started','完了率','期限超過','OTD','FCA','FTR']): head(Y,c+'5',h,SL)
Y0,YU,YT=6,21,22
FR,TO='DATE(YEAR($B$2),MONTH($B$2),1)','EDATE(DATE(YEAR($D$2),MONTH($D$2),1),1)'
for i in range(Y0,YT+1):
    tot=i==YT; un=i==YU
    put(Y,f'A{i}','合計' if tot else '未入力・一覧外' if un else f'=IF(設定!$E${i}="","",設定!$E${i})',f(bold=True),fl=GREY if tot or un else None,bd=1)
    q=sel('$G$2')+('' if tot else f',{r("AE")},'+('"§未"' if un else f'$A{i}'))
    per=lambda c:f'{r(c)},">="&{FR},{r(c)},"<"&{TO},{q}'
    def kpi(j,m):
        o,x=[f'COUNTIFS({r(j)},"{z}",{per(m)})' for z in '○×']; return f'IF({o}+{x}=0,"-",{o}/({o}+{x}))'
    fs=[f'C{i}+D{i}+E{i}',*[f'COUNTIFS({r("Y")},"{z}",{per("R")})' for z in('Completed','In Progress','Not Started')],f'IF(B{i}=0,"-",C{i}/B{i})',f'COUNTIFS({r("S")},"<0",{per("R")})',kpi('U','R'),kpi('V','I'),kpi('W','L')]
    for c,x in zip('BCDEFGHIJ',fs):
        put(Y,f'{c}{i}','='+x if tot or un else f'=IF($A{i}="","",{x})',f(bold=tot or c in'BF'),C,GREY if tot or un else None,'0.0%' if c in 'FHIJ' else '0',1)
    if Y0+8<=i<YU: Y.row_dimensions[i].hidden=True
put(Y,'A23','KPI目標',f(bold=True),fl=GREY,bd=1)
for c in 'BCDEFG': put(Y,c+'23',None,fl=GREY,bd=1)
for k,c in enumerate('HIJ'):
    put(Y,c+'23',f'=設定!$K${8+k}',f(),C,GREY,'0%',1); cf(Y,f'{c}{Y0}:{c}{YT}',f'AND(ISNUMBER({c}{Y0}),{c}{Y0}<{c}$23)',RED)
cf(Y,f'G{Y0}:G{YT}',f'AND(ISNUMBER(G{Y0}),G{Y0}>0)',RED)
note(Y,'A24','件数・完了率・期限超過・OTDは有効期限、FCAは当初期日、FTRは完了日が期間内の業務で計算します。')
def bar(t,cols,stack,at):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.height=8.5; ch.width=25; ch.roundedCorners=False
    for c,n,co in cols:
        ch.add_data(Reference(Y,min_col=ci(c),min_row=Y0,max_row=YU)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
    ch.set_categories(Reference(Y,min_col=1,min_row=Y0,max_row=YU)); ch.x_axis.delete=ch.y_axis.delete=False
    ch.y_axis.scaling.min=0; ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC')); ch.gapWidth=60
    if stack: ch.grouping='stacked'; ch.overlap=100; ch.y_axis.number_format='0'; ch.y_axis.title='件数'; ch.y_axis.title.overlay=False
    else: ch.y_axis.scaling.max=1; ch.y_axis.majorUnit=.2; ch.y_axis.number_format='0%'
    ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; Y.add_chart(ch,at)
bar('業務種別ごとの進捗（件数）',[('C','Completed','3A9D8F'),('D','In Progress','5B8DB8'),('E','Not Started','C3CAD5')],True,'A26')
bar('業務種別ごとの OTD / FCA / FTR',[('H','OTD','1F3A5F'),('I','FCA','E08E2B'),('J','FTR','3A9D8F')],False,'A45')
Y.column_dimensions['A'].width=20
for c in 'BCDEFGHIJ': Y.column_dimensions[c].width=13
Y.freeze_panes='B6'; Y.sheet_properties.tabColor='E08E2B'
Y.page_setup.orientation='portrait'; Y.page_setup.paperSize=9; Y.page_setup.fitToWidth=1; Y.page_setup.fitToHeight=1; Y.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
# ---- 推移
from openpyxl.chart import LineChart
G=wb.create_sheet('推移グラフ',5); G.sheet_view.showGridLines=False
put(G,'A1','業務の推移',f(bold=True,size=16,color=NAVY),PL); G.row_dimensions[1].height=30; G.row_dimensions[2].height=22
RT=Alignment(horizontal='right',vertical='center')
for a,t,b,v in (('A','集計単位','B','月次'),('C','担当者','D','全員'),('E','業務種別','F','全種別')):
    put(G,a+'2',t,f(bold=True),RT); put(G,b+'2',v,f(bold=True),C,INP,bd=1)
dv(G,'B2',('集計単位','月次＝直近12か月、週次＝直近12週（月〜日）'),type='list',formula1='"月次,週次"',error=PICK)
dv(G,'D2',type='list',formula1=lst('C',5,NM+1),error=PICK); dv(G,'F2',type='list',formula1=lst('E',5,16),error=PICK)
note(G,'A3','黄色のセルで切り替えられます。一番下の行は、基準日（今日）時点の途中経過です。')
for c,h,co in zip('ABCDEF',['期間','未完了件数\n（期間末）','期限超過件数\n（期間末）','新規依頼件数','完了件数','平均リードタイム\n（日）'],[NAVY,NAVY,NAVY,TEAL,TEAL,SL]): head(G,c+'4',h,co)
G.row_dimensions[4].height=36
g_q=sel('$D$2')+f',{r("E")},IF($F$2="全種別","<>§",$F$2),{r("Y")},"<>Cancelled"'
for i in range(5,17):
    b=16-i
    G[f'X{i}']=f'=IF($B$2="週次",{MON}-{7*b},EDATE({BASE}-DAY({BASE})+1,-{b}))'
    G[f'Y{i}']=f'=MIN({BASE},IF($B$2="週次",X{i}+6,EDATE(X{i},1)-1))'
    for c in 'XY': G[f'{c}{i}'].number_format=DF
    put(G,f'A{i}',f'=IF($B$2="週次",TEXT(X{i},"m/d")&"〜",TEXT(X{i},"yyyy/mm"))',f(bold=True),C,GREY,bd=1)
    lv=lambda ex:f'COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{ex}{g_q})-COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{r("L")},">0",{r("L")},"<="&$Y{i},{ex}{g_q})-COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{r("L")},"",{r("Y")},"Completed",{ex}{g_q})'
    dn=f'{r("Y")},"Completed",{r("L")},">="&$X{i},{r("L")},"<="&$Y{i},{g_q}'
    lt=f'{r("H")},">0",{dn}'
    for c,x,nf in (('B',lv(''),'0'),('C',lv(f'{r("R")},"<"&$Y{i},'),'0'),('D',f'COUNTIFS({r("H")},">="&$X{i},{r("H")},"<="&$Y{i},{g_q})','0'),('E',f'COUNTIFS({dn})','0'),
      ('F',f'IF(COUNTIFS({lt})=0,"-",(SUMIFS({r("L")},{lt})-SUMIFS({r("H")},{lt}))/COUNTIFS({lt}))','0.0')):
        put(G,f'{c}{i}','='+x,f(bold=c in 'BC'),C,nf=nf,bd=1)
cf(G,'C5:C16','C5>0',(None,RED[1]))
note(G,'A17','Cancelledと依頼日が空欄の業務は含みません。')
note(G,'A18','平均リードタイム：その期間に完了した業務の、依頼日から完了日までの暦日の平均。')
note(G,'A19','過去の期限超過は、今の期限（調整後）で計算。期限を延ばすと、過去の件数も減ります。')
def gchart(cls,t,cols,at,yt,wd=19):
    ch=cls(); ch.title=t; ch.height=8.5; ch.width=wd; ch.roundedCorners=False
    for c,n,co in cols:
        ch.add_data(Reference(G,min_col=ci(c),min_row=5,max_row=16)); z=ch.series[-1]; z.tx=SeriesLabel(v=n)
        if cls is LineChart:
            z.graphicalProperties.line.solidFill=co; z.graphicalProperties.line.width=28000; z.smooth=False
            z.marker.symbol='circle'; z.marker.size=6; z.marker.graphicalProperties=GraphicalProperties(solidFill=co); z.marker.graphicalProperties.line.solidFill=co
        else: z.graphicalProperties.solidFill=co
    ch.set_categories(Reference(G,min_col=1,min_row=5,max_row=16)); ch.x_axis.delete=ch.y_axis.delete=False
    ch.y_axis.scaling.min=0; ch.y_axis.number_format='0'; ch.y_axis.title=yt; ch.y_axis.title.overlay=False; ch.title.overlay=False
    ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC'))
    if cls is BarChart: ch.type='col'; ch.gapWidth=60
    if len(cols)>1: ch.legend.position='b'; ch.legend.overlay=False
    else: ch.legend=None
    G.add_chart(ch,at)
gchart(LineChart,'未完了・期限超過件数の推移',[('B','未完了','1F3A5F'),('C','期限超過','D92D20')],'H3','件数')
gchart(BarChart,'新規依頼件数と完了件数',[('D','新規依頼','E08E2B'),('E','完了','3A9D8F')],'A21','件数',16.8)
gchart(BarChart,'平均リードタイム',[('F','平均リードタイム','5B8DB8')],'H21','日')
for c,w in zip('ABCDEFG',[13,14,15,15,13,17,3]): G.column_dimensions[c].width=w
G.column_dimensions['X'].hidden=True; G.column_dimensions['Y'].hidden=True
G.sheet_properties.tabColor=TEAL; G.page_setup.orientation='landscape'; G.page_setup.paperSize=9; G.page_setup.fitToWidth=1; G.page_setup.fitToHeight=1; G.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
# ---- 会議ビュー
V.merge_cells('A2:B2'); put(V,'A2','担当者',f(bold=True),C); put(V,'C2','全員',f(bold=True,size=11),C,INP,bd=1)
dv(V,'C2',type='list',formula1=lst('C',5,NM+1),error=PICK); note(V,'D2','← 入力できるのはこの黄色のセルだけ（選んだ人の業務だけ表示）。業務の内容は、一覧の右端の「開く」から業務台帳で更新します。')
V.merge_cells('E1:F1'); put(V,'E1','入力する',f(bold=True,size=9),C,INP,bd=1); V['F1'].border=BD
V.merge_cells('G1:H1'); put(V,'G1','入力しない（自動）',f(bold=True,size=9,color='475467'),C,'DDE1E7',bd=1); V['H1'].border=BD
V.merge_cells('K1:N1'); put(V,'K1',f'={BASE}',f(bold=True,size=12),Alignment(horizontal='right',vertical='center'),nf=DF); V.row_dimensions[2].height=22
s=sel('$C$2')
def al(x): return f'COUNTIFS({r("T")},"{x}",{s})'
def rate(j,m):
    b=f'{r(m)},">="&EOMONTH({BASE},-1)+1,{r(m)},"<"&EOMONTH({BASE},0)+1,{s}'; o,x=[f'COUNTIFS({r(j)},"{z}",{b})' for z in '○×']
    return f'IF({o}+{x}=0,"-",TEXT({o}/({o}+{x}),"0%"))'
wk=lambda c,ex='':f'COUNTIFS({r(c)},">"&{BASE}-7,{r(c)},"<="&{BASE},{ex}{s})'
for a,b,t,x,co in [('A','B','未完了','='+two('',s),NAVY),('C','C','今月の OTD / FCA / FTR','='+rate('U','R')+'&" / "&'+rate('V','I')+'&" / "&'+rate('W','L'),NAVY),
 ('D','D','期限超過',f'=COUNTIFS({r("S")},"<0",{s})',RED[1]),('E','F','本日・期限間近',f'=COUNTIFS({r("S")},">=0",{r("S")},"<="&{NEAR},{s})',AMB[1]),('G','H','優先度「高」','='+two(f'{r("F")},"高",',s),NAVY),
 ('I','I','入力要確認','='+bad(s),PUR[1]),('J','J','直近7日の 新規 / 完了',f'={wk("H")}&" / "&{wk("L",r("Y")+",\"Completed\",")}',NAVY),
 ('K','L','Not Started / In Progress',f'=COUNTIFS({r("Y")},"Not Started",{s})&" / "&COUNTIFS({r("Y")},"In Progress",{s})',NAVY),('M','N','停滞','='+'+'.join(al(x) for x in STALL),AMB[1])]:
    for q in(4,5):
        if a!=b: V.merge_cells(f'{a}{q}:{b}{q}')
        for z in range(ci(a),ci(b)+1): V.cell(q,z).border=BD
    put(V,a+'4',t,f(size=9,color='475467'),C,GREY,bd=1); put(V,a+'5',x,f(bold=True,size=18,color=co),C,GREY,bd=1)
V.row_dimensions[4].height=20; V.row_dimensions[5].height=36; V.row_dimensions[6].height=20
N=60; last=8+N-1; cnt=f'COUNT({r("X")})'
note(V,'A6',f'=IF({cnt}>{N},"表示は期限の早い{N}件までです。残り"&({cnt}-{N})&"件は業務台帳で確認してください。","未完了と入力要確認の業務を、期限の早い順（同日なら優先度順）に表示。更新は右端の「開く」から台帳で行います。")')
VH=[('#',5,None),('業務No.',10,'A'),('業務内容',38,'D'),('担当者',13,'C'),('優先度',8,'F'),('期限',10,'R'),('残日数',8,'S'),('ステータス',13,'Y'),('アラート',19,'T'),('次アクション',38,'N'),('次アクション\n期日',12,'O'),('業務種別',14,'E'),('依頼者',12,'B'),('台帳',8,None)]
for i,(h,w,_) in enumerate(VH): head(V,f'{L(i+1)}7',h); V.column_dimensions[L(i+1)].width=w
V.row_dimensions[7].height=32
for i in range(8,last+1):
    V[f'O{i}']=f'=IFERROR(MATCH(SMALL({r("X")},ROW()-7),{r("X")},0),"")'
    put(V,f'A{i}',f'=IF($O{i}="","",ROW()-7)',f(color='98A2B3'),C)
    for q,(h,w,src) in enumerate(VH):
        if src:
            ix=f'INDEX({r(src)},$O{i})'; put(V,f'{L(q+1)}{i}',f'=IF($O{i}="","",IF({ix}="","",{ix}))',f(bold=q==2),LW if q in(2,9) else C,nf='mm/dd' if src in'RO' else '0' if src=='S' else None)
    put(V,f'N{i}',f'=IF($O{i}="","",HYPERLINK("#\'業務台帳\'!K"&($O{i}+{R0-1}),"開く"))',f(color='1D5FBF',underline='single'),C); V.row_dimensions[i].height=32
alerts(V,f'I8:I{last}','$I8'); cf(V,f'G8:G{last}','AND(ISNUMBER($G8),$G8<0)',(GREY,RED[1])); cf(V,f'E8:E{last}','$E8="高"',(GREY,RED[1]))
cf(V,f'K8:K{last}',f'AND(ISNUMBER($K8),$K8<{BASE})',(GREY,RED[1]))
V.conditional_formatting.add(f'A8:N{last}',FormulaRule(formula=['$O8<>""'],border=Border(bottom=th),fill=fill(GREY)))
V.column_dimensions['O'].hidden=True; V.freeze_panes='A8'
# ---- 使い方
rows=[('最初の準備',None),('1','「設定」の依頼者・担当者・業務種別・KPI目標を書き換え、使える日数と会社の休日を入れる'),
('色の意味',None),('黄色','必ず入力する。業務台帳は担当者・業務内容・業務種別・依頼日・完了期日。ほかのシートでは、変更できるセル'),('青','状況に応じて入力する（業務台帳のみ）。着手したら次アクション、完了したら完了日と初回確認など'),('白','任意。空欄でも使える（業務台帳のみ）。優先度は中、サイズはMとして扱う'),('オレンジ','入力もれ。今すぐ入力が必要（業務台帳のみ）'),('灰色','入力しない（自動）。自動で計算・表示され、ロックされている'),('業務を登録する',None),('1','台帳の次の空行に、担当者・業務内容・業務種別・依頼日・完了期日（黄色）を入力する。依頼者・優先度・サイズ（白）は必要に応じて入れる'),
('毎日の会議',None),('1','会議前に、各自が台帳のステータスと次アクションを更新する'),('2','「会議ビュー」で期限超過・本日期限・期限間近の業務から確認する'),('3','決まったことは「開く」から台帳へ移動し、次アクションとその期日に書く'),
('業務が終わったら',None),('1','完了日と初回確認（OK／差戻し）を入力する。完了日を入れると自動でCompletedになる（ステータスの変更は不要）'),('2','遅れ・期限変更・差戻しがあった業務は、原因を選ぶ'),
('KPIの定義',None),('OTD','完了日 ≦ 調整後の期限 の割合。調整後が空欄なら当初期日で判定'),('FCA','完了日 ≦ 当初の完了期日 の割合。当初期日は後から書き換えない'),('FTR','完了した業務のうち、初回確認が「OK」の割合'),('対象外','Cancelledは全KPIから除外'),
('業務負荷の見方',None),('負荷率','「担当者別」で赤（100%超）のメンバーを確認し、業務の振り直しか期限の調整を相談する'),('計算方法','残り作業（サイズの日数。In Progressは50%）を、期限までの平日に均等に割り振り、使える日数で割る'),('推移の見方',None),('推移グラフ','未完了・期限超過・新規依頼・完了の件数と平均リードタイムを、月次か週次で確認する'),('業務種別ごとの進捗',None),('見方','「業務種別別」シートで、期間と担当者を選ぶと表とグラフが切り替わる'),('注意',None),('行数',f'台帳は{R1-R0+1}件分'),('編集できるセル','業務台帳のB〜Q列と、ほかのシートの黄色のセルだけ編集できる（数式を守るため）。台帳は並べ替えできないが、絞り込みはできる'),('保護の解除','校閲タブの「シート保護の解除」で解除できる（パスワードなし）'),('一覧にない値','「設定」にない担当者・業務種別や、選択肢にない値が入っている。未完了の業務は会議ビューにも表示される'),('停滞アラート','次アクション遅れ：次アクションの期日超過 ／ 着手遅れ：期限が近いのにNot Started ／ 次アクション未設定：In Progressで次アクションが空欄')]
if SAMPLE: rows.insert(2,('2',f'「業務台帳」のサンプル（B{R0}〜Q{R0+len(SM)-1}）を選択し、Deleteキーで消す（業務No.は残し、行ごと削除しない）'))
for i,(a,b) in enumerate(rows,3):
    if b is None: put(H,f'A{i}',a,f(bold=True,color='FFFFFF'),fl=NAVY); H[f'B{i}'].fill=fill(NAVY)
    else: put(H,f'A{i}',a,f(bold=True),C); put(H,f'B{i}',b)
    H.row_dimensions[i].height=22
H.column_dimensions['A'].width=20; H.column_dimensions['B'].width=105
for w,t,h in((V,'7:7',0),(T,'3:4',0),(M,None,1),(K,None,1),(S,None,1),(H,None,1)):
    w.page_setup.orientation='landscape'; w.page_setup.paperSize=9; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=h; w.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
    if t: w.print_title_rows=t
for w,c in zip([V,T,M,K,S,H],[RED[1],NAVY,'E08E2B',TEAL,'98A2B3','98A2B3']): w.sheet_properties.tabColor=c
U=Protection(locked=False)
for row in T[f'B{R0}:Q{R1}']:
    for c in row: c.protection=U
for w,cs in ((V,['C2']),(K,['C2','D2','H2','I2']),(Y,['B2','D2','G2','H2']),(G,['B2','D2','F2'])):
    for a in cs: w[a].protection=U
for row in S.iter_rows():
    for c in row:
        if c.fill.fgColor.rgb=='00'+INP: c.protection=U
for w in wb:
    w.protection.sheet=True; w.protection.formatCells=True; w.protection.formatColumns=False; w.protection.formatRows=False; w.protection.autoFilter=False
wb.save(os.environ['TRACKER_OUT'])
