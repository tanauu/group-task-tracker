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
def fill(c): return PatternFill('solid',fgColor=c,bgColor=c)   # Excelの条件付き書式はbgColorを塗り色に使うため、両方に指定する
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
RP="'月次報告'!"
MIN="'議事録'!"
def r(c): return f"業務台帳!${c}${R0}:${c}${R1}"
# 原因ごとの件数（主な原因・原因2・原因3の合計）。同じ業務で同じ原因を重ねて選んでも1回と数える。one=主な原因だけにする条件
def cau(x,q,one=None):
    more_=f'COUNTIFS({r("Q")},{x},{r("P")},"<>"&{x},{q})+COUNTIFS({r("R")},{x},{r("P")},"<>"&{x},{r("Q")},"<>"&{x},{q})'
    return f'COUNTIFS({r("P")},{x},{q})+'+(f'IF({one},0,{more_})' if one else more_)
BASE,NEAR='設定!$K$25','設定!$K$12'; DF='yyyy/mm/dd'; NM=30
import os
NTY,NCA=20,15   # 「設定」に入れられる業務種別と原因の上限
SAMPLE=os.environ.get('TRACKER_SAMPLE')=='1'   # 1=サンプル入り、それ以外=空欄
# ---- 設定
note(S,'C1','黄色のセルを変えると、すべてのシートに反映されます。')
for a,v in {'A4':'依頼者','C4':'担当者（メンバー）','D4':'使える日数/週','N4':'会社の休日','P4':'ステータス（変更不可）','E4':'業務種別','G4':'遅れ・差戻しの原因','J4':'項目','K4':'値','L4':'説明'}.items(): head(S,a,v)
put(S,'C5','全員',f(color=SL),fl=GREY,bd=1)
CA=['依頼内容・要件の不足','仕様・優先度の変更','見積りの甘さ','他業務の割り込み','他部署・情報待ち','確認不足・ミス','その他']
TY=['開発・設計','評価・試験','調査・解析','資料作成','会議・調整','その他']
put(S,'E5','全種別',f(color=SL),fl=GREY,bd=1)
for i in range(NTY): put(S,f'E{6+i}',TY[i] if i<6 else None,fl=INP,bd=1)
ST=['Not Started','In Progress','Completed','Cancelled']
for i in range(NM):
    put(S,f'A{5+i}',f'依頼者{"ABC"[i]}' if i<3 else None,fl=INP,bd=1); put(S,f'C{6+i}',f'メンバー{"ABCD"[i]}' if i<4 else None,fl=INP,bd=1)
for i in range(NCA): put(S,f'G{5+i}',CA[i] if i<7 else None,fl=INP,bd=1)
for i,s in enumerate(ST): put(S,f'P{5+i}',s,fl=GREY,bd=1)
SROW={0: 25, 1: 12, 2: 6, 3: 8, 4: 9, 5: 10, 6: 13, 7: 22, 8: 17, 9: 18, 10: 19, 11: 23, 12: 7, 13: 16, 14: 15, 15: 20, 16: 27}
for i,(a,b,nf,d) in enumerate([('基準日','=TODAY()',DF,'通常はこのまま（今日の日付）。過去時点で見たいときだけ上書き'),
('期限間近とみなす日数',3,'0"日前"','暦日。残日数がこの値以下で「期限間近」と表示'),
('KPI集計の開始月',D(2026,4,1),'yyyy/mm','この月から集計する。日付は月のどの日でもよい（例: 2026/4/1）'),
('OTD目標',.9,'0%','90%は仮の値。グラフの目標線と、未達（赤）の判定に使う'),('FCA目標',.9,'0%','90%は仮の値。グラフの目標線と、未達（赤）の判定に使う'),('FTR目標',.9,'0%','90%は仮の値。グラフの目標線と、未達（赤）の判定に使う'),('着手遅れとみなす日数',7,'0"日前"','暦日。Not Startedのまま残日数がこの値以下で「着手遅れ」と表示'),
('使える日数の標準',3,'0.0"日/週"','会議や定常業務を除き、台帳の業務に使える日数。担当者ごとの欄が空欄の人に使う'),
('サイズS',1,'0.0#"日"','1日程度の業務'),('サイズM',2,'0.0#"日"','2日程度の業務。サイズが空欄の業務もMとして計算'),('サイズL',5,'0.0#"日"','1週間程度の業務'),
('In Progressの残り',.5,'0%','In Progressの業務は、サイズの日数にこの割合を掛けて残りの作業とみなす'),('KPIの表示月数',24,'0"か月"','KPI集計の開始月から何か月分を表示するか。1〜36の整数で入力'),('サイズSS',.5,'0.0#"日"','半日程度の業務'),('サイズSSS',.25,'0.0#"日"','2時間程度の業務'),('サイズLL',10,'0.0#"日"','2週間程度の業務'),('ガントチャートの表示期間',2,'0"か月"','1〜12の整数。1〜3か月は1マス＝平日1日、4か月以上は1マス＝1週間で表示')]):
    put(S,f'J{SROW[i]}',a,bd=1); put(S,f'K{SROW[i]}',b,al=C,fl=INP,nf=nf,bd=1); put(S,f'L{SROW[i]}',d,f(color=SL),bd=1)
for q,t in [(5, 'KPI'), (11, 'アラート'), (14, '業務サイズ（日数の目安）'), (21, '業務負荷'), (24, '基準日（通常は変更しない）'), (26, 'ガントチャート')]:
    S.merge_cells(f'J{q}:L{q}'); put(S,f'J{q}',t,f(bold=True,color=NAVY),PL,'DCE6F1',bd=1)
    for c in 'KL': S[f'{c}{q}'].border=BD
for c,w in dict(A=20,B=3,C=20,D=15,E=20,F=3,G=26,H=2,I=2,J=24,K=14,L=72,M=3,N=14,O=3,P=22).items(): S.column_dimensions[c].width=w
for i in range(NM): put(S,f'D{6+i}',2 if (i==1 and SAMPLE) else None,al=C,fl=INP,nf='0.0"日"',bd=1)
put(S,'D5',None,fl=GREY,bd=1)
for i in range(40): put(S,f'N{5+i}',None,al=C,fl=INP,nf=DF,bd=1)
# ---- 台帳
note(T,'E2','黄色は必ず入力、青は状況に応じて入力、白は任意です。灰色は自動計算のため入力できません。業務No.は記入済みなので、上の空行から順に使ってください。')
ORG='FFC78A'
REQ,SIT,OPT='FFF2B8','DCEBFA','FFFFFF'   # 必須・状況に応じて・任意
KIND=dict.fromkeys('CDEHI','必須'); KIND.update(dict.fromkeys('JKLMNOP','状況')); KIND.update(dict.fromkeys('BFGQRSTU','任意'))
CELL={'必須':REQ,'状況':SIT,'任意':OPT}; HEAD={'必須':'F5C842','状況':'8FBCE6','任意':'E9ECF0'}
lg=lambda a,v,c,t='1F2937': put(T,a,v,f(bold=True,size=9,color=t),C,c,bd=1)
lg('C1','必須',REQ); lg('D1','入力もれ（今すぐ入力が必要）',ORG,'7A3E00'); lg('E1','状況に応じて',SIT); lg('F1','任意',OPT)
T.merge_cells('G1:H1'); lg('G1','自動（入力しない）','DDE1E7','475467'); T['H1'].border=BD
def band(a,b,v,col): T.merge_cells(f'{a}3:{b}3'); put(T,a+'3',v,f(bold=True,color='FFFFFF'),C,col)
band('A','I','① 登録するときに入力する',NAVY); band('J','U','② 進捗に応じて入力する',TEAL); band('V','AC','入力しない（自動計算）',SL)
HD=[('業務No.',9),('依頼者\n（任意）',14),('担当者\n（必須）',14),('業務内容\n（必須）',36),('業務種別\n（必須）',16),('優先度\n（任意・空欄＝中）',18),('サイズ\n（任意・空欄＝M）',18),('依頼日\n（必須）',12),('完了期日（当初）\n（必須）',16),
('調整後の期限\n（変更時のみ）',17),('ステータス\n（着手・中止したとき）',21),('完了日\n（完了時に必須）',15),('初回確認\n（完了時に必須）',15),('次アクション\n（着手したら）',34),('次アクション期日\n（着手したら）',17),('遅れ・差戻しの主な原因\n（該当時に必須）',30),('原因2\n（任意）',26),('原因3\n（任意）',26),('メモ\n（任意）',28),('実際のサイズ\n（見積りと違ったとき）',22),('関連資料リンク\n（任意）',34),
('有効期限',12),('残日数',8),('アラート',19),('OTD',7),('FCA',7),('FTR',7),('並び順',9),('ステータス\n（自動判定）',15),('残り作業',9),('今週',9),('来週',9),('2週後',9),('3週後',9),('種別キー',9),('担当キー',9),('報告用',9),('議事録用',13),('原因の数',9)]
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
(B_,c_,'試験結果のグラフ化','高',d(12,1),d(12,18),None,'In Progress',None,'差戻し','軸の単位を直して再提出',d(12,25),CA[5],None),
(A_,b_,'評価手順書のレビュー反映','中',d(12,7),d(12,22),d(12,28),'In Progress',None,None,'依頼者Aに最終確認を依頼',d(12,28),CA[4],None),
(C_,a_,'部品リストの整備','中',d(12,14),d(12,30),None,'In Progress',None,None,'型番不明の3点を問い合わせ',d(12,29),None,None),
(B_,b_,'会議資料テンプレートの作成','低',d(12,18),d(1,15,2027),None,'In Progress',None,None,'構成案を共有',d(1,8,2027),None,None),
(A_,d_,'データベース項目の棚卸し','中',d(12,25),d(1,22,2027),None,None,None,None,'対象範囲を決める',d(1,7,2027),None,None),
(C_,c_,'月次報告の数値取りまとめ','高',d(12,24),d(1,4,2027),None,None,None,None,'集計元データを依頼',d(12,28),None,None),
(B_,a_,'過去不具合の傾向調査','中',d(12,21),d(1,13,2027),None,'In Progress',None,None,None,None,None,None),
]
SM=[(*x[:3],TY[k],x[3],z,*x[4:-1],{1:CA[3],7:CA[0]}.get(n),None,x[-1],{2:'L',4:'L',5:'M'}.get(n),{0:'https://example.com/spec/',7:'https://example.com/graph/'}.get(n)) for n,(x,k,z) in enumerate( zip(SM,[0,1,1,3,2,2,3,1,1,3,3,2,3,2],['L','L','M','M','M','L','M','SS','M','M','L','M','L','L']))]
if not SAMPLE: SM=[]   # 空欄版はサンプルを入れない
STALL=['次アクション遅れ','着手遅れ','次アクション未設定']
INVALID=['業務内容未入力','担当者未入力','期日未入力','完了日未入力','完了日が未来','初回確認未入力','原因未入力','一覧にない値','依頼日未入力','原因の重複']
MON=f'({BASE}-WEEKDAY({BASE},2)+1)'
WS=lambda k: BASE if k==0 else f'({MON}+{7*k})'
WD=lambda a,b: f'IF({b}<{a},0,NETWORKDAYS({a},{b},設定!$N$5:$N$44))'
# Excelは、リンクを入れると「Hyperlink」、開くと「Followed Hyperlink」のスタイルをセルに付ける。
# 標準のスタイルはロックありなので、そのままだとリンクを入れたセルを直せなくなる。両方ともロックなしにしておく。
class LinkStyle(NamedStyle):
    def as_name(self): z=super().as_name(); z.customBuiltin=True; return z
for n_,b_,co_ in (('Hyperlink',8,'1D5FBF'),('Followed Hyperlink',9,'6B3FA0')):
    wb.add_named_style(LinkStyle(name=n_,builtinId=b_,font=f(color=co_,underline='single'),fill=fill(OPT),border=BD,alignment=Alignment(horizontal='left',vertical='center'),protection=Protection(locked=False)))
for i in range(R0,R1+1):
    n=i-R0; vals=[f'T-{n+1:04d}',*(SM[n] if n<len(SM) else [None]*20)]
    for j,v in enumerate(vals):
        c=T.cell(i,j+1,v); c.font=f(); c.border=BD; c.fill=fill(GREY if j==0 else CELL[KIND[L(j+1)]]); c.alignment=LW if j in(3,13,15,16,17,18) else C
        if j in(7,8,9,11,14): c.number_format=DF
        if j==20:   # 関連資料リンク：Excelがリンクに付けるスタイルを、そのまま使う
            c.style='Hyperlink'
            if v: c.hyperlink=v
    e=f'$AC{i}=""'; done=f'$AC{i}="Completed"'
    chk=[('$D{i}=""','業務内容未入力')]
    al='""'
    BADV=f'OR(COUNTIF(設定!$P$5:$P$8,$AC{i})=0,AND($F{i}<>"",$F{i}<>"高",$F{i}<>"中",$F{i}<>"低"),AND($G{i}<>"",$G{i}<>"SSS",$G{i}<>"SS",$G{i}<>"S",$G{i}<>"M",$G{i}<>"L",$G{i}<>"LL"),AND($M{i}<>"",$M{i}<>"OK",$M{i}<>"差戻し"),AND($T{i}<>"",$T{i}<>"SSS",$T{i}<>"SS",$T{i}<>"S",$T{i}<>"M",$T{i}<>"L",$T{i}<>"LL"))'
    OUT=f'AND(NOT({done}),OR(COUNTIF(設定!$C$6:$C$35,$C{i})=0,AND($E{i}<>"",COUNTIF(設定!$E$6:$E$25,$E{i})=0)))'
    for cond,msg in reversed([(e,''),(f'$D{i}=""','業務内容未入力'),(BADV,''.join(['一覧にない値'])),(f'$AC{i}="Cancelled"',''),(f'$C{i}=""','担当者未入力'),(OUT,'一覧にない値'),(f'$H{i}=""','依頼日未入力'),(f'$I{i}=""','期日未入力'),
      (f'AND({done},$L{i}="")','完了日未入力'),(f'$L{i}>{BASE}','完了日が未来'),
      (f'AND({done},$M{i}="")','初回確認未入力'),(f'AND($P{i}="",$Q{i}&$R{i}<>"")','原因未入力'),(f'OR(AND($Q{i}<>"",$Q{i}=$P{i}),AND($R{i}<>"",OR($R{i}=$P{i},$R{i}=$Q{i})))','原因の重複'),(f'AND({done},$P{i}="",OR($Y{i}="×",$Z{i}="×",$AA{i}="×"))','原因未入力'),(done,''),
      (f'$W{i}<0','期限超過'),(f'$W{i}=0','本日期限'),(f'$W{i}<={NEAR}','期限間近'),(f'AND($O{i}<>"",$O{i}<{BASE})','次アクション遅れ'),
      (f'AND($AC{i}="Not Started",$W{i}<=設定!$K$13)','着手遅れ'),(f'AND($AC{i}="In Progress",$N{i}="")','次アクション未設定')]):
        al=f'IF({cond},"{msg}",{al})'
    al=al.replace(f'$L{i}>{BASE}',f'N($L{i})>{BASE}')
    fm=[f'=IF($J{i}<>"",$J{i},IF($I{i}<>"",$I{i},""))',
     f'=IF(OR({e},{done},$AC{i}="Cancelled",$L{i}<>"",$V{i}=""),"",$V{i}-{BASE})','='+al,
     *[f'=IF(OR({e},$AC{i}="Cancelled",${x}{i}=""),"",IF($L{i}<>"",IF($L{i}<=${x}{i},"○","×"),IF({done},"",IF(${x}{i}<{BASE},"×",""))))' for x in 'VI'],
     f'=IF(OR({e},$AC{i}="Cancelled",$L{i}=""),"",IF($M{i}="OK","○",IF($M{i}="差戻し","×","")))',
     f'=IF(OR({e},AND(OR({done},$AC{i}="Cancelled"),$X{i}="")),"",IF(OR(会議ビュー!$C$2="全員",会議ビュー!$C$2=$C{i}),IF($V{i}="",99999,$V{i})+IF($F{i}="高",0,IF($F{i}="低",0.2,0.1))+ROW()/100000,""))',
     f'=IF(COUNTA($B{i}:$U{i})=0,"",IF(AND($L{i}<>"",$K{i}<>"Cancelled"),"Completed",IF($K{i}="","Not Started",$K{i})))',
     f'=IF(OR($AC{i}="Not Started",$AC{i}="In Progress"),IF($G{i}="SSS",設定!$K$15,IF($G{i}="SS",設定!$K$16,IF($G{i}="S",設定!$K$17,IF($G{i}="L",設定!$K$19,IF($G{i}="LL",設定!$K$20,設定!$K$18)))))*IF($AC{i}="In Progress",設定!$K$23,1),"")',
     *[f'=IF(OR($AD{i}="",$V{i}=""),"",'+(f'IF({WD(BASE,f"$V{i}")}<=0,$AD{i},' if k==0 else f'IF({WD(BASE,f"$V{i}")}<=0,0,')+f'IF($V{i}<{WS(k)},0,$AD{i}*MAX(0,{WD(WS(k),f"MIN($V{i},{MON}+{7*k+6})")})/{WD(BASE,f"$V{i}")})))' for k in range(4)],
     f'=IF($AC{i}="","",IF(OR($E{i}="",COUNTIF(設定!$E$6:$E$25,$E{i})=0),"§未",$E{i}))',
     f'=IF(OR($AC{i}="",$C{i}=""),"",IF(COUNTIF(設定!$C$6:$C$35,$C{i})=0,"§外",$C{i}))',
     f'=IF(OR($AC{i}="",$AC{i}="Cancelled"),"",IF(OR(AND($Y{i}="×",$V{i}>={RP}$AA$10,$V{i}<={RP}$AC$10),AND($Z{i}="×",$I{i}>={RP}$AA$10,$I{i}<={RP}$AC$10),AND($AA{i}="×",$L{i}>={RP}$AA$10,$L{i}<={RP}$AC$10)),N($V{i})+ROW()/100000,""))',
     f'=IF(OR($AC{i}="",$AC{i}="Cancelled"),"",IF($AC{i}="Completed",IF(AND(N($L{i})>={MIN}$V$2,N($L{i})<={BASE}),$L{i}+ROW()/100000,""),IF(AND(N($H{i})>={MIN}$V$2,N($H{i})<={BASE}),1000000+IF($V{i}="",99999,$V{i})+ROW()/100000,IF(OR({MIN}$H$2<>"要対応だけ",$X{i}<>"",$F{i}="高",N($W{i})<=7),2000000+IF($V{i}="",99999,$V{i})+ROW()/100000,""))))',
     f'=IF(OR($AC{i}="",$AC{i}="Cancelled"),"",($P{i}<>"")+AND($Q{i}<>"",$Q{i}<>$P{i})+AND($R{i}<>"",$R{i}<>$P{i},$R{i}<>$Q{i}))']
    for j,v in enumerate(fm):
        c=T.cell(i,22+j,v); c.font=f(color='475467'); c.fill=fill(GREY); c.border=BD; c.alignment=C
    T.cell(i,22).number_format=DF; T.cell(i,23).number_format='0'
    T.row_dimensions[i].height=30 if n<len(SM) else 22
for x in('AB','AD','AE','AF','AG','AH','AI','AJ','AK','AL','AM'): T.column_dimensions[x].hidden=True
# 上に固定する移動ボタン（次の空行、会議ビュー）
fr=f'MATCH(TRUE,INDEX($AC${R0}:$AC${R1}="",0),0)'
T.merge_cells('A2:C2'); put(T,'A2',f'=IFERROR(HYPERLINK("#\'{T.title}\'!B"&({fr}+{R0-1}),"＋ 新規登録（"&INDEX($A${R0}:$A${R1},{fr})&" へ移動）"),"空いている行がありません")',f(bold=True,color='FFFFFF'),C,'1D5FBF',bd=1)
put(T,'D2',f'=HYPERLINK("#\'{V.title}\'!A1","← 会議ビューへ戻る")',f(bold=True,color='1D5FBF'),C,'E8F0FB',bd=1)
for x in 'BC': T[f'{x}2'].border=BD
T.row_dimensions[2].height=26
T.freeze_panes='E5'; T.auto_filter.ref=f'A4:AC{R1}'
def dv(w,rng,msg=None,**k):
    x=DV(allow_blank=True,showErrorMessage=True,errorTitle='入力値の確認',**k)
    if msg: x.promptTitle,x.prompt,x.showInputMessage=msg[0],msg[1],True
    w.add_data_validation(x); x.add(rng)
def lst(col,s,n): return f'OFFSET(設定!${col}${s},0,0,MAX(1,COUNTA(設定!${col}${s}:${col}${s+n-1})),1)'
PICK='一覧から選んでください。'
for col,src,m,err in(('B',lst('A',5,NM),None,'「設定」の依頼者に追加してください。'),('C',lst('C',6,NM),None,'「設定」の担当者に追加してください。'),('E',lst('E',6,NTY),None,'「設定」の業務種別に追加してください。'),('F','"高,中,低"',None,PICK),('G','"SSS,SS,S,M,L,LL"',('サイズ','SSS=2時間、SS=半日、S=1日、M=2日、L=1週間、LL=2週間が目安（設定で変更可）。空欄はMとして計算'),PICK),
 ('T','"SSS,SS,S,M,L,LL"',('実際のサイズ','終わってみて、見積りのサイズと違ったときだけ選ぶ。空欄は見積りどおりとみなす'),PICK),
 ('K','設定!$P$5:$P$8',None,PICK),('M','"OK,差戻し"',('初回確認','依頼者による1回目の確認結果。再提出でOKになっても「差戻し」のまま残す'),PICK),
 ('P',lst('G',5,NCA),('主な原因','期限変更・遅れ・差戻しがあった業務だけ選ぶ。原因が複数あるときは、いちばん大きいものをここに'),PICK),
 ('Q',lst('G',5,NCA),('原因2','ほかにも原因があるときだけ選ぶ'),PICK),('R',lst('G',5,NCA),('原因3','ほかにも原因があるときだけ選ぶ'),PICK)):
    dv(T,f'{col}{R0}:{col}{R1}',m,type='list',formula1=src,error=err)
dv(T,f'U{R0}:U{R1}',('関連資料リンク','SharePointやTeamsなどのファイルかフォルダーのURL。F2を押してから貼り付けてEnterを押すと、青いリンクになる'))   # 入力の制限はしない
for col,m in {'H':None,'I':('完了期日（当初）','最初に約束した期日。後から変更しない（FCAの基準）'),'J':('調整後の期限','期限を変えたときだけ入力。空欄なら当初期日で判定'),'L':('完了日','依頼者がOKした日。入力すると、自動でCompletedとして扱う（ステータスの変更は不要）'),'O':None}.items():
    dv(T,f'{col}{R0}:{col}{R1}',m,type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/12/28）。')
RED,AMB,PUR,GRN=('FDE2E0','B42318'),('FFEFC7','93590A'),('E9E3FB','5B34B5'),('DDF3E4','1B6E3C')
def cf(w,rng,x,co,b=True): w.conditional_formatting.add(rng,FormulaRule(formula=[x],fill=fill(co[0]) if co[0] else None,font=Font(color=co[1],bold=b)))
def alerts(w,rng,c):
    cf(w,rng,f'{c}="期限超過"',RED); cf(w,rng,f'OR({c}="本日期限",{c}="期限間近",{c}="次アクション遅れ",{c}="着手遅れ",{c}="次アクション未設定")',AMB); cf(w,rng,f'{c}<>""',PUR)
alerts(T,f'X{R0}:X{R1}',f'$X{R0}')
cf(T,f'Y{R0}:AA{R1}',f'Y{R0}="×"',RED); cf(T,f'Y{R0}:AA{R1}',f'Y{R0}="○"',GRN)
cf(T,f'A{R0}:A{R1}',f'$AC{R0}=""',(None,'B8C0CC'),False)
LIVE=f'$AC{R0}<>"",$AC{R0}<>"Cancelled"'
for c in 'CDEHI': cf(T,f'{c}{R0}:{c}{R1}',f'AND({LIVE},${c}{R0}="")',(ORG,'7A3E00'),False)
T.conditional_formatting.add(f'K{R0}:K{R1}',FormulaRule(formula=[f'AND($L{R0}<>"",$AC{R0}="Completed",$K{R0}<>"Completed")'],font=Font(color='98A2B3',strike=True)))
for c in 'LM': cf(T,f'{c}{R0}:{c}{R1}',f'AND($AC{R0}="Completed",${c}{R0}="")',(ORG,'7A3E00'),False)
cf(T,f'N{R0}:N{R1}',f'AND($AC{R0}="In Progress",$N{R0}="")',(ORG,'7A3E00'),False)
cf(T,f'P{R0}:P{R1}',f'AND($P{R0}="",OR(AND({LIVE},$Q{R0}&$R{R0}<>""),AND($AC{R0}="Completed",OR($Y{R0}="×",$Z{R0}="×",$AA{R0}="×"))))',(ORG,'7A3E00'),False)
cf(T,f'Q{R0}:R{R1}',f'AND({LIVE},Q{R0}<>"",COUNTIF($P{R0}:Q{R0},Q{R0})>1)',(ORG,'7A3E00'),False)
cf(T,f'A{R0}:U{R1}',f'OR($AC{R0}="Completed",$AC{R0}="Cancelled")',(None,'98A2B3'),False)
cf(T,f'F{R0}:F{R1}',f'$F{R0}="高"',(None,RED[1]))
dv(S,'D6:D35',('使える日数/週','会議や定常業務を除き、台帳の業務に使える日数。空欄なら標準の日数で計算'),type='decimal',operator='between',formula1='0.1',formula2='7',error='0.1〜7の数字で入力してください。')
dv(S,'K27',('表示期間','1〜12の整数（か月）'),type='whole',operator='between',formula1='1',formula2='12',error='1〜12の整数で入力してください。')
dv(S,'K7',('KPIの表示月数','1〜36の整数。例: 6＝半年、12＝1年、24＝2年'),type='whole',operator='between',formula1='1',formula2='36',error='1〜36の整数で入力してください。')
dv(S,'N5:N44',('会社の休日','土日以外の休みを1日ずつ入力。負荷率の計算から除く'),type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/12/29）。')
# ---- 設定の案内と自動チェック（セルの位置は変えない）
for a,b,t,co in (('A','E','① 最初に書き換える（途中を空けず、上から詰める）','B45309'),('G','G','② 必要なら直す','475467'),('J','L','③ 基準の値（まずは目標だけ決めれば使える）','475467'),('N','N','④ 年1回','B45309'),('P','P','変更しない','98A2B3')):
    if a!=b: S.merge_cells(f'{a}3:{b}3')
    put(S,f'{a}3',t,f(bold=True,color=co),PL)
S.row_dimensions[3].height=20; S.row_dimensions[2].height=22; S.freeze_panes='A5'
LS=[('依頼者','$A$5:$A$34',4),('担当者','$C$6:$C$35',5),('業務種別','$E$6:$E$25',5),('原因','$G$5:$G$19',4)]
each=lambda fn:'&'.join(f'IF({fn(g,z)},"{n} ","")' for n,g,z in LS)
gap=each(lambda g,z:f'SUMPRODUCT(MAX(({g}<>"")*ROW({g})))-{z}<>COUNTA({g})')
dup=each(lambda g,z:f'SUMPRODUCT(({g}<>"")*((COUNTIF({g},{g}&"")>1)+({g}<>TRIM({g}))))>0')
rng=lambda c,lo,hi:f'IF(ISNUMBER({c}),AND({c}>={lo},{c}<={hi}),FALSE)'
nums=[('$K$6',36526,2958465,'KPI集計の開始月'),('$K$7',1,36,'KPIの表示月数'),('$K$8',.01,1,'OTD目標'),('$K$9',.01,1,'FCA目標'),('$K$10',.01,1,'FTR目標'),('$K$12',0,60,'期限間近とみなす日数'),('$K$13',0,60,'着手遅れとみなす日数'),('$K$22',.1,7,'使える日数の標準'),('$K$23',.01,1,'In Progressの残り'),('$K$27',1,12,'ガントチャートの表示期間')]
badn='&'.join(f'IF({rng(c,a,b)},"","{n} ")' for c,a,b,n in nums)
CK=[('仮の名前','COUNTIF($A$5:$A$34,"依頼者?")+COUNTIF($C$6:$C$35,"メンバー?")>0','"「依頼者A」「メンバーA」などの仮の名前を、実際の名前に書き換えてください（"&COUNTIF($A$5:$A$34,"依頼者?")+COUNTIF($C$6:$C$35,"メンバー?")&"件）"'),
 ('一覧の空欄',f'LEN({gap})>0',f'"途中の空欄をなくし、上から詰めてください（下の名前が選べなくなります）："&{gap}'),
 ('重複・余分な空白',f'LEN({dup})>0',f'"同じ名前か、前後に空白のある名前があります："&{dup}'),
 ('使える日数','SUMPRODUCT(($D$6:$D$35<>"")*($C$6:$C$35=""))>0','"担当者が空欄の行に、使える日数が残っています"'),
 ('基準の値',f'LEN({badn})>0',f'"空欄か、範囲外の値です："&{badn}'),
 ('業務サイズ','NOT(IF(COUNT($K$15:$K$20)=6,AND($K$15>0,$K$15<$K$16,$K$16<$K$17,$K$17<$K$18,$K$18<$K$19,$K$19<$K$20),FALSE))','"SSSからLLまで、日数が順に大きくなるようにしてください"'),
 ('会社の休日','COUNTIF($N$5:$N$44,">="&TODAY())=0','"今日以降の休日が登録されていません。負荷率が実際より低く出ます（N列）"'),
 ('基準日','IF(ISNUMBER($K$25),$K$25<>TODAY(),TRUE)','"今日の日付ではありません。過去時点を見終わったら =TODAY() に戻してください"')]
CK0=30; CK1=CK0+len(CK)-1
S.merge_cells('J29:L29'); put(S,'J29','設定チェック（自動）',f(bold=True,color=NAVY),PL,'DCE6F1',bd=1)
for c in 'KL': S[f'{c}29'].border=BD
for i,(n,bad_,msg) in enumerate(CK,CK0):
    put(S,f'J{i}',n,bd=1); put(S,f'K{i}',f'=IF({bad_},"要確認","OK")',f(bold=True),C,bd=1); put(S,f'L{i}',f'=IF(K{i}="OK","",{msg})',bd=1); S.row_dimensions[i].height=30
cf(S,f'K{CK0}:K{CK1}',f'K{CK0}="要確認"',AMB); cf(S,f'K{CK0}:K{CK1}',f'K{CK0}="OK"',GRN)
ngc=f'COUNTIF($K${CK0}:$K${CK1},"要確認")'
put(S,'A2',f'=IF({ngc}=0,"設定チェック：問題ありません","設定チェック：要確認が"&{ngc}&"件あります → J{CK0-1}の表を見て直してください")',f(bold=True,size=11),PL)
cf(S,'A2',f'{ngc}>0',(None,AMB[1])); cf(S,'A2',f'{ngc}=0',(None,GRN[1]))
# 直すセルをオレンジで示す（仮の名前・途中の空欄・重複・余分な空白）
for g,c,a,b,ph in (('$A$5:$A$34','A',5,34,'依頼者?'),('$C$6:$C$35','C',6,35,'メンバー?'),('$E$6:$E$25','E',6,5+NTY,None),('$G$5:$G$19','G',5,4+NCA,None)):
    q=[f'AND({c}{a}="",COUNTA({c}{a}:{c}${b})>0)',f'AND({c}{a}<>"",OR(COUNTIF({g},{c}{a}&"")>1,{c}{a}<>TRIM({c}{a})))']+([f'COUNTIF({c}{a},"{ph}")>0'] if ph else [])
    S.conditional_formatting.add(f'{c}{a}:{c}{b}',FormulaRule(formula=['OR('+','.join(q)+')'],fill=fill(ORG)))
for g,ty,lo,hi,e in (('K8:K10','decimal','0.01','1','1%〜100%で入力してください。'),('K12:K13','whole','0','60','0〜60の整数で入力してください。'),('K15:K20','decimal','0.05','60','0.05〜60の数字で入力してください。'),('K22','decimal','0.1','7','0.1〜7の数字で入力してください。'),('K23','decimal','0.01','1','1%〜100%で入力してください。')):
    dv(S,g,type=ty,operator='between',formula1=lo,formula2=hi,error=e)
dv(S,'K6',type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/4/1）。')
# ---- KPI
from openpyxl.chart import LineChart
from openpyxl.chart.axis import DateAxis
MX=36; K0,K1=8,8+MX-1; KT,KG=6,7   # 月の行、合計行、目標行
put(K,'A2','担当者で絞り込み',f(bold=True),PL); K.merge_cells('C2:D2'); put(K,'C2','全員',f(bold=True),C,INP,bd=1); K['D2'].border=BD
dv(K,'C2',type='list',formula1=lst('C',5,NM+1),error=PICK)
def sel(s): return f'{r("C")},IF({s}="全員","<>§",{s})'
KS=sel('$C$2')+f',{r("E")},IF($H$2="全種別","<>§",$H$2)'
K.merge_cells('F2:G2'); put(K,'F2','業務種別で絞り込み',f(bold=True),Alignment(horizontal='right',vertical='center')); K.merge_cells('H2:I2'); put(K,'H2','全種別',f(bold=True),C,INP,bd=1); K['I2'].border=BD
dv(K,'H2',type='list',formula1=lst('E',5,NTY+1),error=PICK)
note(K,'A3','=TEXT($BA$2,"yyyy/mm")&" 〜 "&TEXT(EDATE($BA$2,$BA$3-1),"yyyy/mm")&"（"&$BA$3&"か月）。期間は「設定」のKPI集計の開始月と表示月数で変えられます。"')
K['BA2']='=DATE(YEAR(設定!$K$6),MONTH(設定!$K$6),1)'; K['BA2'].number_format=DF
K['BA3']='=IF(N(設定!$K$7)<1,24,MIN(36,INT(設定!$K$7)))'
K.merge_cells('A4:A5'); head(K,'A4','月'); K['A5'].border=BD
for k,(c,h,j,m) in enumerate([('B','OTD（調整後の期限の順守率）','Y','V'),('E','FCA（当初期日の順守率）','Z','I'),('H','FTR（一発OK率）','AA','L')]):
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
PR=f'{r("AC")},"<>Cancelled",{r("V")},">="&$BA$2,{r("V")},"<"&EDATE($BA$2,$BA$3),{KS}'
for i in range(NCA):
    put(K,f'L{6+i}',f'=IF(設定!$G${5+i}="","",設定!$G${5+i})',bd=1)
    put(K,f'M{6+i}',f'=IF(L{6+i}="","",{cau(f"L{6+i}",PR)})',al=C,bd=1)
K.conditional_formatting.add('M6:M20',DataBarRule(start_type='num',start_value=0,end_type='max',color='E08E2B'))
put(K,'L21','一覧にない原因',bd=1); put(K,'M21',f'=SUMIFS({r("AM")},{PR})-SUM(M6:M20)',al=C,bd=1)
for i,t in enumerate(['有効期限の月で集計','【集計のルール】','OTD：有効期限の月','FCA：当初期日の月','FTR：完了日の月','未完了で期限を過ぎた業務は×','期限前の業務は対象外','目標未達は赤']): note(K,f'L{22+i+(i>0)}',t)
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
def bad(q): return '+'.join(f'COUNTIFS({r("X")},"{x}",{q})' for x in INVALID)
def two(core,q): return '+'.join(f'COUNTIFS({r("AC")},"{x}",{core}{q})' for x in ST[:2])
for i in range(5,5+NM+3):
    if i==5+NM+2: nm='合計'
    elif i==5+NM+1: nm='一覧にない担当者'
    elif i==5+NM: nm='担当者未入力'
    else: nm=f'=IF(設定!$C${i+1}="","",設定!$C${i+1})'
    tot=i==5+NM+2
    q=f'{r("AJ")},""' if i==5+NM else f'{r("AJ")},"§外"' if i==5+NM+1 else f'{r("AJ")},$A{i}'
    put(M,f'A{i}',nm,f(bold=True),fl=GREY if i>=5+NM else None,bd=1)
    Q=f'{r("W")}'
    fs=[f'C{i}+D{i}',f'COUNTIFS({r("AC")},"Not Started",{q})',f'COUNTIFS({r("AC")},"In Progress",{q})',two(f'{r("F")},"高",',q),f'COUNTIFS({Q},"<0",{q})',f'COUNTIFS({Q},">=0",{Q},"<=7",{q})',bad(q),
        f'COUNTIFS({r("AC")},"Completed",{r("L")},">"&{BASE}-30,{r("L")},"<="&{BASE},{q})']
    for j,x in enumerate(fs):
        c=L(j+2); put(M,f'{c}{i}',f'=SUM({c}5:{c}{i-1})' if tot else f'=IF($A{i}="","",{x})',f(bold=tot or j==0),C,GREY if i>=5+NM else None,bd=1)
    if not tot and i<5+NM and i>=5+10: M.row_dimensions[i].hidden=True
M.merge_cells('R3:V3'); put(M,'R3','期限が来る週（未完了の件数）',f(bold=True,color='FFFFFF'),C,TEAL)
M.column_dimensions['J'].width=3
def wkc(k,q):
    if k==4: return f'COUNTIFS({r("W")},">="&({MON}+28-{BASE}),{q})'
    lo='0' if k==0 else f'({MON}+{7*k}-{BASE})'
    return f'COUNTIFS({r("W")},">="&{lo},{r("W")},"<"&({MON}+{7*k+7}-{BASE}),{q})'
for k in range(5):
    c='RSTUV'[k]; M.column_dimensions[c].width=14
    nm=['今週','来週','2週後','3週後'][k] if k<4 else ''
    head(M,c+'4',f'="{nm}"&CHAR(10)&TEXT({BASE if k==0 else f"{MON}+{7*k}"},"m/d")&"〜"&TEXT({MON}+{7*k+6},"m/d")' if k<4 else 'それ以降',TEAL)
    for i in range(5,5+NM+3):
        tot=i==5+NM+2; q=f'{r("AJ")},""' if i==5+NM else f'{r("AJ")},"§外"' if i==5+NM+1 else f'{r("AJ")},$A{i}'
        put(M,f'{c}{i}',f'=SUM({c}5:{c}{i-1})' if tot else f'=IF($A{i}="","",{wkc(k,q)})',f(bold=tot),C,GREY if i>=5+NM else None,bd=1)
M.row_dimensions[4].height=34
from openpyxl.formatting.rule import ColorScaleRule
M.conditional_formatting.add(f'R5:U{5+NM+1}',ColorScaleRule(start_type='num',start_value=0,start_color='FFFFFF',end_type='num',end_value=5,end_color='F08C2E'))
note(M,f'R{5+NM+3}','月〜日で集計。色は件数が多いほど濃く、5件以上で最も濃くなります。期限超過は含みません。')
M.merge_cells('K3:P3'); put(M,'K3','負荷率（その週の作業日数 ÷ 使える日数）',f(bold=True,color='FFFFFF'),C,NAVY); M.column_dimensions['J'].width=3; M.column_dimensions['Q'].width=3
for c,w in zip('KLMNOP',[14,13,13,13,13,14]): M.column_dimensions[c].width=w
head(M,'K4','使える日数\n/週'); head(M,'P4','残り作業\n（日）')
LK=['AE','AF','AG','AH']
WDW=f'MAX(1,{WD(BASE,f"({MON}+4)")})'
for k in range(4):
    head(M,'LMNO'[k]+'4',f'="{["今週","来週","2週後","3週後"][k]}"&CHAR(10)&TEXT({WS(k)},"m/d")&"〜"&TEXT({MON}+{7*k+6},"m/d")')
e=5+NM
for i in range(5,e+3):
    tot=i==e+2; oth=i in(e,e+1); g=GREY if i>=e else None
    crit='""' if i==e else '"§外"' if i==e+1 else f'$A{i}'
    put(M,f'K{i}',f'=SUM(K5:K{e-1})' if tot else '-' if oth else f'=IF($A{i}="","",IF(設定!$D${i+1}="",設定!$K$22,設定!$D${i+1}))',f(bold=tot),C,g,'0.0',1)
    put(M,f'P{i}',f'=SUM(P5:P{i-1})' if tot else f'=IF($A{i}="","",SUMIFS({r("AD")},{r("AJ")},{crit}))',f(bold=tot),C,g,'0.0',1)
    for k in range(4):
        c='LMNO'[k]
        days=f'MAX(1,{WD(WS(k),f"({MON}+{7*k+4})")})/5'
        num=f'SUM({r(LK[k])})' if tot else f'SUMIFS({r(LK[k])},{r("AJ")},{crit})'
        put(M,f'{c}{i}','-' if oth else f'=IF(K{i}=0,"-",{num}/(K{i}*{days}))' if tot else f'=IF($A{i}="","",{num}/(K{i}*{days}))',f(bold=True),C,g,'0%',1)
rg=f'L5:O{e-1}'
cf(M,rg,'AND(ISNUMBER(L5),ROUND(L5,2)>1)',RED); cf(M,rg,'AND(ISNUMBER(L5),ROUND(L5,2)>=0.8)',AMB); cf(M,rg,'AND(ISNUMBER(L5),L5>0)',GRN)
note(M,f'K{e+3}','赤：100%超　黄：80〜100%　緑：80%未満。期限超過の業務は今週に含めます。')
note(M,f'K{e+4}','残り作業を期限までの平日（休日を除く）に均等に割り振った目安です。担当者が未定の業務は「残り作業」だけ表示します。')
# グラフの範囲を件数に合わせて伸び縮みさせる（名前の定義+OFFSET）。cnt=件数のセル、cat=項目名の列
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart.data_source import NumDataSource,NumRef,AxDataSource,StrRef
def dyn(ws,ch,row,cnt,cat):
    def nm_(col):
        n=f'CH_{col}'; ws.defined_names[n]=DefinedName(n,attr_text=f"OFFSET('{ws.title}'!${col}${row},0,0,'{ws.title}'!{cnt},1)"); return f"'{ws.title}'!{n}"
    for c_ in ch._charts:
        for z in c_.ser:
            z.val=NumDataSource(numRef=NumRef(f=nm_(re.search(r'\$([A-Z]+)\$',z.val.numRef.f)[1]))); z.cat=AxDataSource(strRef=StrRef(f=nm_(cat)))
    ch.visible_cells_only=False
import re
ch=BarChart(); ch.type='col'; ch.title='担当者別の負荷率（今後4週間）'; ch.height=8.5; ch.width=30; ch.roundedCorners=False
for c,n,co in zip('LMNO',['今週','来週','2週後','3週後'],['1F3A5F','5B8DB8','A9C4DC','D5DFEA']):
    ch.add_data(Reference(M,min_col=ci(c),min_row=5,max_row=e-1)); x=ch.series[-1]; x.tx=SeriesLabel(v=n); x.graphicalProperties.solidFill=co
ch.set_categories(Reference(M,min_col=1,min_row=5,max_row=e-1)); ch.x_axis.delete=ch.y_axis.delete=False
ch.y_axis.scaling.min=0; ch.y_axis.majorUnit=.5; ch.y_axis.number_format='0%'; ch.gapWidth=60
ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='C3CAD5'))
# 100%の線。値はQ列（細い余白の列）に見えない書式で置く（隠した列はグラフに出ないため）
for i in range(5,e): M[f'Q{i}']=1; M[f'Q{i}'].number_format=';;;'
lc=LineChart(); lc.add_data(Reference(M,min_col=ci('Q'),min_row=5,max_row=e-1)); x=lc.series[0]; x.tx=SeriesLabel(v='100%（上限の目安）'); x.smooth=False; x.marker.symbol='none'
x.graphicalProperties.line.solidFill='D92D20'; x.graphicalProperties.line.width=28000; x.graphicalProperties.line.dashStyle='dash'; ch+=lc
M['Q3']='=MAX(1,COUNTA(設定!$C$6:$C$35))'; M['Q3'].number_format=';;;'; dyn(M,ch,5,'$Q$3','A')
ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; M.add_chart(ch,f'A{e+6}')
e=5+NM
M.conditional_formatting.add(f'B5:B{e-1}',DataBarRule(start_type='num',start_value=0,end_type='max',color='8FB3D9'))
cf(M,f'F5:F{e+1}','AND(ISNUMBER(F5),F5>0)',RED); cf(M,f'H5:H{e+1}','AND(ISNUMBER(H5),H5>0)',PUR)
note(M,f'A{e+3}','メンバーが11人以上のときは、行番号14〜35を選び、右クリック→「再表示」で残りを表示します（グラフには全員出ます）。'); M.freeze_panes='B5'
# ---- 業務種別別
Y=wb.create_sheet('業務種別別',3); Y.sheet_view.showGridLines=False
put(Y,'A1','業務種別ごとの進捗とKPI',f(bold=True,size=16,color=NAVY),PL); Y.row_dimensions[1].height=30
for a,t,b,v,nf in (('A','期間（開始月）','B','=設定!$K$6','yyyy/mm'),('C','期間（終了月）','D','=EDATE(B2,11)','yyyy/mm'),('F','担当者','G','全員',None)):
    put(Y,a+'2',t,f(bold=True),Alignment(horizontal='right',vertical='center')); put(Y,b+'2',v,f(bold=True),C,INP,nf,1)
Y.merge_cells('G2:H2'); Y['H2'].border=BD; Y.row_dimensions[2].height=22
dv(Y,'G2',type='list',formula1=lst('C',5,NM+1),error=PICK)
dv(Y,'B2',('期間','月初日を入力（例: 2027/4/1）'),type='date',operator='greaterThan',formula1='36526',error='月初日を入力してください（例: 2027/4/1）。')
dv(Y,'D2',('期間','月初日を入力（例: 2028/3/1）。その月末までを集計'),type='date',operator='greaterThan',formula1='36526',error='月初日を入力してください（例: 2028/3/1）。')
put(Y,'A3','=IF(D2<B2,"終了月が開始月より前になっています。",IF(COUNTA(設定!$E$6:$E$25)>8,"業務種別が9種類以上あります。行番号13〜26を選び、右クリック→「再表示」で残りの行が表示されます（グラフには全部出ます）。","期限が期間内の業務を集計（Cancelledは除く）。黄色のセルで期間と担当者を変えられます。"))',f(color=SL,size=9),PL)
Y.merge_cells('A4:A5'); head(Y,'A4','業務種別'); Y['A5'].border=BD
Y.merge_cells('B4:G4'); head(Y,'B4','進捗'); Y.merge_cells('H4:J4'); head(Y,'H4','KPI',TEAL)
for c in 'CDEFGIJ': Y[c+'4'].border=BD
for c,h in zip('BCDEFGHIJ',['件数','Completed','In Progress','Not Started','完了率','期限超過','OTD','FCA','FTR']): head(Y,c+'5',h,SL)
Y0,YU,YT=6,6+NTY,7+NTY
FR,TO='DATE(YEAR($B$2),MONTH($B$2),1)','EDATE(DATE(YEAR($D$2),MONTH($D$2),1),1)'
for i in range(Y0,YT+1):
    tot=i==YT; un=i==YU
    put(Y,f'A{i}','合計' if tot else '未入力・一覧外' if un else f'=IF(設定!$E${i}="","",設定!$E${i})',f(bold=True),fl=GREY if tot or un else None,bd=1)
    q=sel('$G$2')+('' if tot else f',{r("AI")},'+('"§未"' if un else f'$A{i}'))
    per=lambda c:f'{r(c)},">="&{FR},{r(c)},"<"&{TO},{q}'
    def kpi(j,m):
        o,x=[f'COUNTIFS({r(j)},"{z}",{per(m)})' for z in '○×']; return f'IF({o}+{x}=0,"-",{o}/({o}+{x}))'
    fs=[f'C{i}+D{i}+E{i}',*[f'COUNTIFS({r("AC")},"{z}",{per("V")})' for z in('Completed','In Progress','Not Started')],f'IF(B{i}=0,"-",C{i}/B{i})',f'COUNTIFS({r("W")},"<0",{per("V")})',kpi('Y','V'),kpi('Z','I'),kpi('AA','L')]
    for c,x in zip('BCDEFGHIJ',fs):
        put(Y,f'{c}{i}','='+x if tot or un else f'=IF($A{i}="","",{x})',f(bold=tot or c in'BF'),C,GREY if tot or un else None,'0.0%' if c in 'FHIJ' else '0',1)
    if Y0+8<=i<YU: Y.row_dimensions[i].hidden=True
put(Y,'A28','KPI目標',f(bold=True),fl=GREY,bd=1)
for c in 'BCDEFG': put(Y,c+'28',None,fl=GREY,bd=1)
for k,c in enumerate('HIJ'):
    put(Y,c+'28',f'=設定!$K${8+k}',f(),C,GREY,'0%',1); cf(Y,f'{c}{Y0}:{c}{YT}',f'AND(ISNUMBER({c}{Y0}),{c}{Y0}<{c}$28)',RED)
cf(Y,f'G{Y0}:G{YT}',f'AND(ISNUMBER(G{Y0}),G{Y0}>0)',RED)
note(Y,'A29','件数・完了率・期限超過・OTDは有効期限、FCAは当初期日、FTRは完了日が期間内の業務で計算します。')
# グラフ用（非表示）：使っている業務種別だけを上から詰め、未入力・一覧外は件数があるときだけ最後に付ける
Y['AH2']='=COUNTA(設定!$E$6:$E$25)'; Y['AH3']=f'=MAX(1,$AH$2+($B${YU}>0))'
for i in range(Y0,YU+1):
    k=i-Y0+1
    for x,c in zip(('AA','AB','AC','AD','AE','AF','AG'),'ACDEHIJ'):
        v=lambda q:q if c=='A' else f'N({q})'
        Y[f'{x}{i}']=f'=IF({k}<=$AH$2,{v(f"INDEX(${c}${Y0}:${c}${YU},{k})")},IF({k}<=$AH$3,{v(f"${c}${YU}")},""))'
def bar(t,cols,stack,at):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.height=8.5; ch.width=25; ch.roundedCorners=False
    for c,n,co in cols:
        ch.add_data(Reference(Y,min_col=ci(c),min_row=Y0,max_row=YU)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
    ch.set_categories(Reference(Y,min_col=ci('AA'),min_row=Y0,max_row=YU)); dyn(Y,ch,Y0,'$AH$3','AA'); ch.x_axis.delete=ch.y_axis.delete=False
    ch.y_axis.scaling.min=0; ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC')); ch.gapWidth=60
    if stack: ch.grouping='stacked'; ch.overlap=100; ch.y_axis.number_format='0'; ch.y_axis.title='件数'; ch.y_axis.title.overlay=False
    else: ch.y_axis.scaling.max=1; ch.y_axis.majorUnit=.2; ch.y_axis.number_format='0%'
    ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; Y.add_chart(ch,at)
bar('業務種別ごとの進捗（件数）',[('AB','Completed','3A9D8F'),('AC','In Progress','5B8DB8'),('AD','Not Started','C3CAD5')],True,'A31')
bar('業務種別ごとの OTD / FCA / FTR',[('AE','OTD','1F3A5F'),('AF','FCA','E08E2B'),('AG','FTR','3A9D8F')],False,'A50')
Y.column_dimensions['A'].width=20
for x in ('AA','AB','AC','AD','AE','AF','AG','AH'): Y.column_dimensions[x].hidden=True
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
dv(G,'D2',type='list',formula1=lst('C',5,NM+1),error=PICK); dv(G,'F2',type='list',formula1=lst('E',5,NTY+1),error=PICK)
note(G,'A3','黄色のセルで切り替えられます。一番下の行は、基準日（今日）時点の途中経過です。')
for c,h,co in zip('ABCDEF',['期間','未完了件数\n（期間末）','期限超過件数\n（期間末）','新規依頼件数','完了件数','平均リードタイム\n（日）'],[NAVY,NAVY,NAVY,TEAL,TEAL,SL]): head(G,c+'4',h,co)
G.row_dimensions[4].height=36
g_q=sel('$D$2')+f',{r("E")},IF($F$2="全種別","<>§",$F$2),{r("AC")},"<>Cancelled"'
for i in range(5,17):
    b=16-i
    G[f'X{i}']=f'=IF($B$2="週次",{MON}-{7*b},EDATE({BASE}-DAY({BASE})+1,-{b}))'
    G[f'Y{i}']=f'=MIN({BASE},IF($B$2="週次",X{i}+6,EDATE(X{i},1)-1))'
    for c in 'XY': G[f'{c}{i}'].number_format=DF
    put(G,f'A{i}',f'=IF($B$2="週次",TEXT(X{i},"m/d")&"〜",TEXT(X{i},"yyyy/mm"))',f(bold=True),C,GREY,bd=1)
    lv=lambda ex:f'COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{ex}{g_q})-COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{r("L")},">0",{r("L")},"<="&$Y{i},{ex}{g_q})-COUNTIFS({r("H")},">0",{r("H")},"<="&$Y{i},{r("L")},"",{r("AC")},"Completed",{ex}{g_q})'
    dn=f'{r("AC")},"Completed",{r("L")},">="&$X{i},{r("L")},"<="&$Y{i},{g_q}'
    lt=f'{r("H")},">0",{dn}'
    for c,x,nf in (('B',lv(''),'0'),('C',lv(f'{r("V")},"<"&$Y{i},'),'0'),('D',f'COUNTIFS({r("H")},">="&$X{i},{r("H")},"<="&$Y{i},{g_q})','0'),('E',f'COUNTIFS({dn})','0'),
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
# ---- 原因分析（パレート図）
PA=wb.create_sheet('原因分析',6); PA.sheet_view.showGridLines=False
put(PA,'A1','遅れ・差戻しの原因分析',f(bold=True,size=16,color=NAVY),PL); PA.row_dimensions[1].height=30; PA.row_dimensions[2].height=22
for a,t,b,v in (('A','期間','B','直近6か月'),('C','担当者','D','全員'),('E','業務種別','F','全種別')):
    put(PA,a+'2',t,f(bold=True),RT); put(PA,b+'2',v,f(bold=True),C,INP,bd=1)
dv(PA,'B2',('期間','有効期限の月で絞り込む。直近は今月を含む'),type='list',formula1='"直近3か月,直近6か月,直近12か月,全期間"',error=PICK)
dv(PA,'D2',type='list',formula1=lst('C',5,NM+1),error=PICK); dv(PA,'F2',type='list',formula1=lst('E',5,NTY+1),error=PICK)
note(PA,'A3','黄色のセルで切り替えられます。1業務に原因が2つあれば、それぞれ1件と数えます（Cancelledは除く）。')
PA['X2']=f'=IF($B$2="全期間",0,EDATE({BASE}-DAY({BASE})+1,IF($B$2="直近3か月",-2,IF($B$2="直近12か月",-11,-5))))'
PA['X3']=f'=IF($B$2="全期間",2958465,EDATE({BASE}-DAY({BASE})+1,1))'
pq=sel('$D$2')+f',{r("E")},IF($F$2="全種別","<>§",$F$2),{r("AC")},"<>Cancelled",{r("V")},">="&$X$2,{r("V")},"<"&$X$3'
PA.merge_cells('H2:I2'); put(PA,'H2','数える原因',f(bold=True),RT); PA.merge_cells('J2:L2'); put(PA,'J2','すべての原因',f(bold=True),C,INP,bd=1)
for x in 'KL': PA[f'{x}2'].border=BD
dv(PA,'J2',('数える原因','すべて＝原因2・原因3も1件ずつ数える'),type='list',formula1='"すべての原因,主な原因だけ"',error=PICK)
ON1='$J$2="主な原因だけ"'
PA['X4']=f'=IF({ON1},COUNTIFS({r("P")},"<>",{pq}),SUMIFS({r("AM")},{pq}))'
for i in range(5,5+NCA):   # X=件数 Y=並べ替え用（同じ件数なら設定の並び順）。「その他」は順位に入れず最後に置く
    PA[f'X{i}']=f'=IF(OR(設定!$G${i}="",設定!$G${i}="その他"),"",{cau(f"設定!$G${i}",pq,ON1)})'
    PA[f'Y{i}']=f'=IF(X{i}="","",X{i}-ROW()/1000)'
for c,h in zip('ABCDEF',['順位','原因','件数','割合','累積比率','重点']): head(PA,c+'7',h)
PA.row_dimensions[7].height=24
# 8行目=合計、9行目〜=設定の原因をすべて件数順に、その次の行に「その他」（一覧にない原因を含む）
P0=9; P9=P0+NCA; PA['Z2']='=COUNT($Y$5:$Y$19)'; PO='($X$4-SUM($X$5:$X$19))'
for i in range(P0,P9+1):
    k=i-P0+1; at=lambda a,o:f'=IF({k}<=$Z$2,{a},IF({k}=$Z$2+1,{o},""))'
    PA[f'Z{i}']=f'=IFERROR(MATCH(LARGE($Y$5:$Y$19,{k}),$Y$5:$Y$19,0),"")'
    put(PA,f'A{i}',at(k,'"-"'),f(color=SL),C); put(PA,f'B{i}',at(f'INDEX(設定!$G$5:$G$19,$Z{i})','"その他"'),f(bold=True),PL)
    put(PA,f'C{i}',at(f'INDEX($X$5:$X$19,$Z{i})',PO),al=C,nf='0')
    put(PA,f'D{i}',f'=IF($C{i}="","",IF($X$4=0,0,$C{i}/$X$4))',al=C,nf='0%')
    put(PA,f'E{i}',f'=IF($C{i}="","",IF($X$4=0,0,SUM($C${P0}:$C{i})/$X$4))',al=C,nf='0%')
    put(PA,f'F{i}',f'=IF({k}>$Z$2,"",IF($C{i}=0,"",IF(ROUND($E{i}-$D{i},6)<0.8,"○","")))',f(bold=True,color=RED[1]),C); PA.row_dimensions[i].height=22
# グラフ用（非表示）：表の原因をすべて使う（「その他」は件数があるときだけ）。AE=名前 AA=重点 AB=それ以外 AD=累積 AC=80%
PB=P9; PA['Z3']=f'=MAX(1,$Z$2+({PO}>0))'
for i in range(P0,PB+1):
    PA[f'AE{i}']=f'=$B{i}&""'; PA[f'AA{i}']=f'=IF($F{i}="○",$C{i},0)'; PA[f'AB{i}']=f'=IF($F{i}="○",0,N($C{i}))'; PA[f'AD{i}']=f'=N($E{i})'; PA[f'AC{i}']=.8
    PA[f'AA{i}'].number_format=PA[f'AB{i}'].number_format='0;;;'
put(PA,'A8','',fl=GREY,bd=1); put(PA,'B8','合計',f(bold=True),PL,GREY,bd=1); put(PA,'C8','=$X$4',f(bold=True),C,GREY,nf='0',bd=1); PA.row_dimensions[8].height=22
PA.merge_cells('D8:F8'); put(PA,'D8',f'="対象の業務："&COUNTIFS({r("AM")},">0",{pq})&"件"',f(bold=True),C,GREY,bd=1)
for c in 'EF': PA[f'{c}8'].border=BD
PA.conditional_formatting.add(f'A{P0}:F{P9}',FormulaRule(formula=[f'$F{P0}="○"'],fill=fill('FDECEA'),border=BD)); PA.conditional_formatting.add(f'A{P0}:F{P9}',FormulaRule(formula=[f'$B{P0}<>""'],border=BD))
SEP='、'
nm='&'.join(f'IF(F{i}="○","{SEP}"&B{i},"")' for i in range(P0,P9))
put(PA,'A4',f'=IF($X$4=0,"この条件で、原因を選んだ業務はありません。",IF(COUNTIF(F{P0}:F{P9-1},"○")=0,"「その他」だけです。原因の分類を見直してください。","重点："&MID({nm},{len(SEP)+1},500)&"（合わせて"&TEXT(SUMIFS(D{P0}:D{P9-1},F{P0}:F{P9-1},"○"),"0%")&"）"))',f(bold=True,size=12,color=RED[1]),PL)
PA.row_dimensions[4].height=24
note(PA,'A5',f'=IF($X$4=0,"",IF($X$4<10,"件数が10件未満のため、順位は参考程度に見てください。",IF({PO}/$X$4>=0.3,"「その他」が3割以上です。原因の分類を見直すと、傾向が見えやすくなります。","")))')
note(PA,'H22','重点（○、赤）：件数の多い順に、累積比率が80%に届くまでの原因。')
note(PA,'H23','表とグラフには「設定」の原因がすべて出ます（まだ使っていない原因は0件）。')
note(PA,'H24',f'="原因が未入力の業務："&COUNTIFS({r("X")},"原因未入力",{pq})&"件（件数に含みません）"')
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph,ParagraphProperties,CharacterProperties,RichTextProperties
def ctx(sz,co,b=False): return RichText(bodyPr=RichTextProperties(rot=0,vert='horz'),p=[Paragraph(r=[],pPr=ParagraphProperties(defRPr=CharacterProperties(sz=sz,b=b,solidFill=co)),endParaRPr=CharacterProperties(sz=sz))])
def paret():
    ch=BarChart(); ch.type='col'; ch.grouping='stacked'; ch.overlap=100; ch.gapWidth=30; ch.title='遅れ・差戻しの原因（件数と累積比率）'; ch.height=11.5; ch.width=34; ch.roundedCorners=False
    cat=Reference(PA,min_col=ci('AE'),min_row=P0,max_row=PB)
    for c,n,co in (('AA','重点の原因','D92D20'),('AB','そのほかの原因','B8C1CE')):
        ch.add_data(Reference(PA,min_col=ci(c),min_row=P0,max_row=PB)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
        z.dLbls=DataLabelList(); z.dLbls.showVal=True; z.dLbls.position='inBase'; z.dLbls.txPr=ctx(1100,'FFFFFF' if c=='AA' else '1F2937',True)
        for q in ('showSerName','showCatName','showLegendKey','showPercent'): setattr(z.dLbls,q,False)
    ch.set_categories(cat); ch.x_axis.delete=False; ch.x_axis.txPr=ctx(900,'1F2937'); ch.y_axis.delete=True; ch.y_axis.scaling.min=0; ch.y_axis.majorGridlines=None
    lc=LineChart()
    for c,n,co,da in (('AD','累積比率','1F3A5F',None),('AC','80%','E08E2B','dash')):
        lc.add_data(Reference(PA,min_col=ci(c),min_row=P0,max_row=PB)); z=lc.series[-1]; z.tx=SeriesLabel(v=n); z.smooth=False
        z.graphicalProperties.line.solidFill=co; z.graphicalProperties.line.width=25400
        if da: z.graphicalProperties.line.dashStyle=da; z.marker.symbol='none'
        else: z.marker.symbol='circle'; z.marker.size=7; z.marker.graphicalProperties=GraphicalProperties(solidFill=co); z.marker.graphicalProperties.line.solidFill=co
    lc.set_categories(cat); a=lc.y_axis; a.axId=200; a.crosses='max'; a.delete=False; a.scaling.min=0; a.scaling.max=1; a.majorUnit=.2; a.number_format='0%'
    a.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC'))
    ch+=lc; dyn(PA,ch,P0,'$Z$3','AE'); ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; PA.add_chart(ch,'H6')
from openpyxl.chart.label import DataLabelList
paret()
for c,w in zip('ABCDEFG',[8,32,12,14,12,16,3]): PA.column_dimensions[c].width=w
for c in ('X','Y','Z','AA','AB','AC','AD','AE'): PA.column_dimensions[c].hidden=True
PA.sheet_properties.tabColor=RED[1]; PA.page_setup.orientation='landscape'; PA.page_setup.paperSize=9; PA.page_setup.fitToWidth=1; PA.page_setup.fitToHeight=1; PA.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
# ---- 月次報告
Q=wb.create_sheet('月次報告',7); Q.sheet_view.showGridLines=False
Q.column_dimensions['A'].width=2
for c in 'BCDEFGHIJKLM': Q.column_dimensions[c].width=12.5
def mg(a,b,v=None,font=None,al=None,fl=None,nf=None,bd=1,unlock=False):
    for row in Q[f'{a}:{b}']:
        for c in row:
            if bd: c.border=BD
            if fl: c.fill=fill(fl)
            if unlock: c.protection=Protection(locked=False)
    if a!=b: Q.merge_cells(f'{a}:{b}')
    put(Q,a,v,font or f(),al or C,fl,nf)
def sec(i,t): mg(f'B{i}',f'M{i}',t,f(bold=True,size=12,color='FFFFFF'),PL,NAVY,bd=0); Q.row_dimensions[i].height=22
def th_(a,b,v): mg(a,b,v,f(bold=True,color='FFFFFF'),C,SL)
mg('B1','H1','="月次報告　"&TEXT($AA$10,"yyyy年m月")',f(bold=True,size=18,color=NAVY),PL,bd=0); Q.row_dimensions[1].height=32
mg('I1','J1','対象月',f(bold=True),Alignment(horizontal='right',vertical='center'),bd=0)
mg('K1','L1',D(2026,12,1) if SAMPLE else f'=EDATE({BASE}-DAY({BASE})+1,-1)',f(bold=True,size=12),C,INP,'yyyy/mm',unlock=True)
dv(Q,'K1',('対象月','報告する月の日付を入力（例: 2027/1/1）。空欄にせず、日付は月のどの日でもよい'),type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2027/1/1）。')
note(Q,'B2',f'=IF($AA$10>{BASE},"対象月がまだ始まっていません。",IF($AC$10={BASE},"月の途中のため、基準日（今日）までの集計です。","対象月の月末時点の集計です。"))')
for c,h in zip(['AA','AB','AC','AD','AE','AF','AG','AI','AJ','AK','AL','AM','AN'],['月初','表示','月末','未完了','期限超過','新規','完了','OTD件数','OTD','FCA件数','FCA','FTR件数','FTR']): Q[c+'4']=h
MB="'担当者別'!"
NC=f'{r("AC")},"<>Cancelled"'
for i in range(5,11):
    b=10-i
    Q[f'AA{i}']=f'=EDATE(DATE(YEAR($K$1),MONTH($K$1),1),-{b})'; Q[f'AB{i}']=f'=TEXT(AA{i},"yyyy/mm")'; Q[f'AC{i}']=f'=IF(AA{i}>{BASE},EDATE(AA{i},1)-1,MIN({BASE},EDATE(AA{i},1)-1))'
    rq=f'{r("H")},">0",{r("H")},"<="&$AC{i}'
    lv=lambda ex:f'COUNTIFS({rq},{ex}{NC})-COUNTIFS({rq},{r("L")},">0",{r("L")},"<="&$AC{i},{ex}{NC})-COUNTIFS({rq},{r("L")},"",{r("AC")},"Completed"{","+ex.rstrip(",") if ex else ""})'
    dn=f'{r("AC")},"Completed",{r("L")},">="&$AA{i},{r("L")},"<="&$AC{i}'
    Q[f'AD{i}']='='+lv(''); Q[f'AE{i}']='='+lv(f'{r("V")},"<"&$AC{i},')
    Q[f'AF{i}']=f'=COUNTIFS({r("H")},">="&$AA{i},{r("H")},"<="&$AC{i},{NC})'; Q[f'AG{i}']=f'=COUNTIFS({dn})'
    for (n,v),j,m in zip((('AI','AJ'),('AK','AL'),('AM','AN')),('Y','Z','AA'),'VIL'):
        q=f'{r(m)},">="&$AA{i},{r(m)},"<"&EDATE($AA{i},1)'
        Q[f'{n}{i}']=f'=COUNTIFS({r(j)},"○",{q})+COUNTIFS({r(j)},"×",{q})'; Q[f'{v}{i}']=f'=IF({n}{i}=0,"-",COUNTIFS({r(j)},"○",{q})/{n}{i})'
# 1ページ目
sec(3,'1. 月間実績')
for k,(t,c,nf,co) in enumerate([('新規業務','AF','0',NAVY),('完了業務','AG','0',NAVY),('未完了業務（月末）','AD','0',NAVY),('期限超過（月末）','AE','0',RED[1]),('遅れ・差戻し',None,'0',AMB[1])]):
    a,b='BDFHK'[k],'CEGJM'[k]
    mg(f'{a}4',f'{b}4',t,f(size=9,color='475467'),C,GREY)
    mg(f'{a}5',f'{b}5',f'={c}10' if c else f'=COUNT({r("AK")})',f(bold=True,size=20,color=co),C,None,nf)
    mg(f'{a}6',f'{b}6',f'=IF(AND(ISNUMBER({c}9),ISNUMBER({c}10)),"前月 "&TEXT({c}9,"{nf}")&"（"&TEXT({c}10-{c}9,"+{nf};-{nf};±0")&"）","前月 "&{c}9)' if c else '一覧は3を参照',f(size=9,color=SL),C)
Q.row_dimensions[5].height=36
sec(8,'2. KPI')
for a,b,t in (('B','E','指標'),('F','G','実績'),('H','H','目標'),('I','I','目標との差'),('J','J','前月'),('K','K','対象件数'),('L','M','判定')): th_(f'{a}9',f'{b}9',t)
for k,(t,n,v) in enumerate([('OTD（調整後の期限の順守率）','AI','AJ'),('FCA（当初期日の順守率）','AK','AL'),('FTR（一発OK率）','AM','AN')]):
    i=10+k; Q.row_dimensions[i].height=24
    mg(f'B{i}',f'E{i}',t,f(bold=True),LW); mg(f'F{i}',f'G{i}',f'={v}10',f(bold=True,size=14),C,None,'0.0%'); mg(f'H{i}',f'H{i}',f'=設定!$K${8+k}',nf='0%')
    mg(f'I{i}',f'I{i}',f'=IF(ISNUMBER(F{i}),TEXT((F{i}-H{i})*100,"+0.0;-0.0;0.0")&"pt","-")'); mg(f'J{i}',f'J{i}',f'={v}9',nf='0.0%'); mg(f'K{i}',f'K{i}',f'={n}10',nf='0')
    mg(f'L{i}',f'M{i}',f'=IF(ISNUMBER(F{i}),IF(F{i}>=H{i},"達成","未達"),"対象なし")',f(bold=True))
    cf(Q,f'L{i}:M{i}',f'$L{i}="未達"',RED); cf(Q,f'L{i}:M{i}',f'$L{i}="達成"',GRN)
def rchart(t,cols,at,pct):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.height=8.2; ch.width=14.6; ch.roundedCorners=False; ch.gapWidth=60
    for c,n,co in cols:
        ch.add_data(Reference(Q,min_col=ci(c),min_row=5,max_row=10)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
    ch.set_categories(Reference(Q,min_col=ci('AB'),min_row=5,max_row=10)); ch.x_axis.delete=ch.y_axis.delete=False; ch.y_axis.scaling.min=0
    if pct: ch.y_axis.scaling.max=1; ch.y_axis.majorUnit=.2
    ch.y_axis.number_format='0%' if pct else '0'; ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC'))
    ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; ch.visible_cells_only=False; Q.add_chart(ch,at)
rchart('KPIの推移（直近6か月）',[('AJ','OTD','1F3A5F'),('AL','FCA','E08E2B'),('AN','FTR','3A9D8F')],'B14',True)
rchart('業務件数の推移（直近6か月）',[('AF','新規','E08E2B'),('AG','完了','3A9D8F'),('AD','未完了','1F3A5F')],'H14',False)
# 2ページ目
sec(32,'3. 業務傾向・原因分析')
mg('B33','F33','遅れ・差戻しの原因（上位5件）',f(bold=True),PL,bd=0); mg('H33','M33','業務負荷の高い担当者（基準日時点、上位5人）',f(bold=True),PL,bd=0)
th_('B34','E34','原因'); th_('F34','F34','件数'); th_('H34','I34','担当者'); th_('J34','J34','未完了'); th_('K34','K34','期限超過'); th_('L34','M34','最大の負荷率（4週間）')
cq=f'{NC},{r("V")},">="&$AA$10,{r("V")},"<"&EDATE($AA$10,1)'
for i in range(NCA): Q[f'AP{5+i}']=f'=IF(設定!$G${5+i}="","",{cau(f"設定!$G${5+i}",cq)}-ROW()/1000)'
for i in range(NM): Q[f'AQ{5+i}']=f'=IF(OR({MB}$A{5+i}="",{MB}$B{5+i}=0),"",MAX({MB}$L{5+i}:$O{5+i})-ROW()/100000)'
for k in range(5):
    i=35+k
    Q[f'AR{i}']=f'=IFERROR(IF(LARGE($AP$5:$AP$19,{k+1})>0,MATCH(LARGE($AP$5:$AP$19,{k+1}),$AP$5:$AP$19,0),""),"")'
    mg(f'B{i}',f'E{i}',f'=IF($AR{i}="","",INDEX(設定!$G$5:$G$19,$AR{i}))',al=LW); mg(f'F{i}',f'F{i}',f'=IF($AR{i}="","",ROUND(INDEX($AP$5:$AP$19,$AR{i}),0))',nf='0')
    Q[f'AS{i}']=f'=IFERROR(MATCH(LARGE($AQ$5:$AQ${4+NM},{k+1}),$AQ$5:$AQ${4+NM},0),"")'
    for a,b,c,nf in (('H','I','A',None),('J','J','B','0'),('K','K','F','0')): mg(f'{a}{i}',f'{b}{i}',f'=IF($AS{i}="","",INDEX({MB}${c}$5:${c}${4+NM},$AS{i}))',nf=nf)
    mg(f'L{i}',f'M{i}',f'=IF($AS{i}="","",ROUND(INDEX($AQ$5:$AQ${4+NM},$AS{i}),2))',f(bold=True),nf='0%')
cf(Q,'L35:M39','AND(ISNUMBER($L35),$L35>1)',RED); cf(Q,'L35:M39','AND(ISNUMBER($L35),$L35>=0.8)',AMB)
mg('B41','M41','業務種別ごとの状況と担当の偏り（期限が直近6か月の業務）',f(bold=True),PL,bd=0)
for a,b,t in (('B','D','業務種別'),('E','E','件数'),('F','F','OTD'),('G','G','FCA'),('H','J','最も多い担当者'),('K','K','割合'),('L','M','偏り')): th_(f'{a}42',f'{b}42',t)
ML='設定!$C$6:$C$35'
for i in range(NTY): Q[f'AT{5+i}']=f'=IF(設定!$E${6+i}="","",COUNTIFS({r("V")},">="&$AA$5,{r("V")},"<="&EDATE($AA$10,1)-1,{r("AI")},設定!$E${6+i},{NC})-ROW()/1000)'
for k in range(8):
    i=43+k; ct=f'$B{i}'; w6=f'{r("V")},">="&$AA$5,{r("V")},"<="&EDATE($AA$10,1)-1,{r("AI")},{ct}'; e=f'IF({ct}="","",'
    Q[f'AU{i}']=f'=IF(COUNTA(設定!$E$6:$E$25)<=8,{k+1},IFERROR(MATCH(LARGE($AT$5:$AT$24,{k+1}),$AT$5:$AT$24,0),""))'   # 9種類以上なら件数の多い順
    mg(f'B{i}',f'D{i}',f'=IF($AU{i}="","",IF(INDEX(設定!$E$6:$E$25,$AU{i})="","",INDEX(設定!$E$6:$E$25,$AU{i})))',al=LW); mg(f'E{i}',f'E{i}',f'={e}COUNTIFS({w6},{NC}))',nf='0')
    for c,j in (('F','Y'),('G','Z')): mg(f'{c}{i}',f'{c}{i}',f'={e}IF(COUNTIFS({r(j)},"○",{w6})+COUNTIFS({r(j)},"×",{w6})=0,"-",COUNTIFS({r(j)},"○",{w6})/(COUNTIFS({r(j)},"○",{w6})+COUNTIFS({r(j)},"×",{w6}))))',nf='0%')
    for n in range(NM): Q.cell(60+n,28+k,f'=IF(OR({ct}="",設定!$C${6+n}=""),0,COUNTIFS({w6},{NC},{r("C")},設定!$C${6+n}))')
    g=f'${L(28+k)}$60:${L(28+k)}${59+NM}'
    mg(f'H{i}',f'J{i}',f'={e}IF(MAX({g})=0,"-",INDEX({ML},MATCH(MAX({g}),{g},0))))'); mg(f'K{i}',f'K{i}',f'={e}IF($E{i}=0,"-",MAX({g})/$E{i}))',nf='0%')
    mg(f'L{i}',f'M{i}',f'={e}IF(AND(ISNUMBER($K{i}),$E{i}>=3,N($K{i})>=0.7),"要確認",""))',f(bold=True)); cf(Q,f'L{i}:M{i}',f'$L{i}="要確認"',AMB)
note(Q,'B51','偏り：3件以上あり、1人の担当が70%以上のとき「要確認」。属人化していないかを確かめる目安です。業務種別が9種類以上のときは、件数の多い8種類を表示します。')
mg('B53','M53',f'="遅れ・差戻しがあった業務（対象月、"&COUNT({r("AK")})&"件"&IF(COUNT({r("AK")})>10,"のうち期限の早い10件）","）")',f(bold=True),PL,bd=0)
for a,b,t in (('B','B','業務No.'),('C','E','業務内容'),('F','F','担当者'),('G','G','期限'),('H','H','完了日'),('I','I','未達のKPI'),('J','M','原因')): th_(f'{a}54',f'{b}54',t)
FIT=Alignment(horizontal='left',vertical='center',shrink_to_fit=True)
for k in range(10):
    i=55+k; Q[f'Y{i}']=f'=IFERROR(MATCH(SMALL({r("AK")},{k+1}),{r("AK")},0),"")'
    X=lambda c:f'INDEX({r(c)},$Y{i})'; g=lambda c:f'=IF($Y{i}="","",IF({X(c)}="","",{X(c)}))'
    for a,b,c,nf,al_ in (('B','B','A',None,C),('C','E','D',None,FIT),('F','F','C',None,C),('G','G','V','mm/dd',C),('H','H','L','mm/dd',C)): mg(f'{a}{i}',f'{b}{i}',g(c),al=al_,nf=nf)
    more_=lambda c,*o:f'IF(OR({X(c)}="",'+','.join(f'{X(c)}={X(q)}' for q in o)+f'),"","、"&{X(c)})'   # 同じ原因は1回だけ
    mg(f'J{i}',f'M{i}',f'=IF($Y{i}="","",{X("P")}&{more_("Q","P")}&{more_("R","P","Q")})',f(size=9),FIT)
    mg(f'I{i}',f'I{i}',f'=IF($Y{i}="","",TRIM(IF({X("Y")}="×","OTD ","")&IF({X("Z")}="×","FCA ","")&IF({X("AA")}="×","FTR","")))',f(size=9))
# 3ページ目
sec(66,'4. 振り返り（KPT）')
for a,b,t in (('B','E','Keep：良かったこと'),('F','I','Problem：問題点'),('J','M','Try：改善案')):
    th_(f'{a}67',f'{b}67',t); mg(f'{a}68',f'{b}76',None,f(),Alignment(horizontal='left',vertical='top',wrap_text=True),INP,unlock=True)
sec(78,'5. 翌月の重点改善施策（1〜2件に絞る）')
for a,b,t in (('B','F','改善テーマ'),('G','I','目標・完了の条件'),('J','K','担当'),('L','M','期日')): th_(f'{a}79',f'{b}79',t)
for i in (80,81):
    Q.row_dimensions[i].height=34
    for a,b,nf in (('B','F',None),('G','I',None),('J','K',None),('L','M',DF)): mg(f'{a}{i}',f'{b}{i}',None,al=LW if a in 'BG' else C,fl=INP,nf=nf,unlock=True)
sec(83,'6. 翌月の方針')
for a,b,t in (('B','G','重点業務'),('H','M','目標')):
    th_(f'{a}84',f'{b}84',t); mg(f'{a}85',f'{b}91',None,f(),Alignment(horizontal='left',vertical='top',wrap_text=True),INP,unlock=True)
note(Q,'B93','4〜6の黄色の欄は手で入力します。翌月は上書きするので、PDFに保存してから書き換えてください。決めた施策は業務台帳にも登録します。')
if SAMPLE:
    Q['B68']='・期限変更の理由を台帳に残せた\n・会議で停滞業務をその日に解消できた'; Q['F68']='・情報待ちによる遅れが発生\n・集計作業が1人に集中'; Q['J68']='・依頼時に必要な情報を確認する\n・集計手順書を作り、担当を2人にする'
    Q['B80']='情報待ちによる遅れを減らす'; Q['G80']='依頼受付時の確認項目を決めて運用開始'; Q['J80']='メンバーB'; Q['L80']=D(2027,1,15)
    Q['B85']='・試験結果のグラフ化の完了\n・月次報告の数値取りまとめ'; Q['H85']='・OTD 90%以上\n・期限超過を月末0件'
for c in ['Y','Z']+[L(k) for k in range(27,48)]: Q.column_dimensions[c].hidden=True
from openpyxl.worksheet.pagebreak import Break
Q.row_breaks.append(Break(id=31)); Q.row_breaks.append(Break(id=65)); Q.print_area='A1:M93'
Q.page_setup.orientation='landscape'; Q.page_setup.paperSize=9; Q.page_setup.fitToWidth=1; Q.page_setup.fitToHeight=0; Q.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
Q.page_margins.left=Q.page_margins.right=.4; Q.page_margins.top=.4; Q.page_margins.bottom=.5; Q.print_options.horizontalCentered=True
Q.oddFooter.center.text='&P / &N'; Q.sheet_properties.tabColor=RED[1]
# ---- ガントチャート
Z=wb.create_sheet('ガントチャート',2); Z.sheet_view.showGridLines=False
put(Z,'A1','ガントチャート',f(bold=True,size=16,color=NAVY),PL); Z.row_dimensions[1].height=30; Z.row_dimensions[2].height=22
ND,NG=65,50; F0=7; G0,G1=8,8+NG-1; CE=L(F0+ND-1); RT=Alignment(horizontal='right',vertical='center')
for a,t,b,v in (('B','担当者','C','全員'),('D','並び順','E','期限順')):
    put(Z,a+'2',t,f(bold=True),RT); put(Z,b+'2',v,f(bold=True),C,INP,bd=1); Z[b+'2'].protection=Protection(locked=False)
Z.merge_cells('G2:N2'); put(Z,'G2','表示を始める週',f(bold=True),RT); Z.merge_cells('O2:R2'); put(Z,'O2',0,f(bold=True),C,INP,'0"週後";0"週前";"今週"',bd=1)
for c in 'OPQR': Z[c+'2'].protection=Protection(locked=False); Z[c+'2'].border=BD
dv(Z,'C2',type='list',formula1=lst('C',5,NM+1),error=PICK); dv(Z,'E2',type='list',formula1='"期限順,担当者順"',error=PICK)
dv(Z,'O2',('表示を始める週','0＝今週、-4＝4週間前、4＝4週間後'),type='whole',operator='between',formula1='-52',formula2='52',error='-52〜52の整数で入力してください。')
# 計算用（非表示）：CG1=開始の月曜、CG2=1マスの日数-1、CG3=マスの数、CG4=表示月数
Z['CG1']=f'={MON}+7*N($O$2)'; Z['CG1'].number_format=DF
Z['CG4']='=IF(N(設定!$K$27)<1,2,MIN(12,INT(設定!$K$27)))'
Z['CG2']='=IF($CG$4>3,6,0)'; Z['CG3']='=ROUNDUP($CG$4*52/12,0)*IF($CG$4>3,1,5)'
note(Z,'A3','="未完了の業務の、依頼日から期限までの予定（"&IF($CG$2=0,"1マス＝平日1日","1マス＝1週間")&"）"')
BL,GY,RD,LB='5B8DB8','C3CAD5','E5534B','BFD4E6'
for k,t,co in ((7,'In Progress',BL),(16,'Not Started',GY),(25,'調整で延ばした期間',LB),(36,'期限超過',RD)):
    Z.cell(4,k).fill=fill(co); Z.cell(4,k+1).fill=fill(co); put(Z,f'{L(k+2)}4',t,f(size=9),PL)
Z['AQ4'].fill=fill('FCE4E1'); Z['AQ4'].border=Border(left=Side(style='thin',color='C00000'),right=Side(style='thin',color='C00000')); put(Z,'AR4','今日',f(size=9),PL)
put(Z,'B4','● 期限　▽ 当初の期日（変更した業務）',f(size=9),PL)
for a,h,w in zip('ABCDEF',['#','業務No.','業務内容','担当者','ステータス','期限'],[5,10,36,14,14,11]):
    Z.merge_cells(f'{a}6:{a}7'); head(Z,f'{a}6',h); Z[f'{a}7'].border=BD; Z.column_dimensions[a].width=w
for n in range(ND):
    c=L(F0+n); Z.column_dimensions[c].width=2.9
    put(Z,f'{c}7',f'=IF({n}>=$CG$3,"",$CG$1+IF($CG$2=6,{7*n},{7*(n//5)+n%5}))',f(size=8),C,nf='d')
    if n%5==0: Z.merge_cells(f'{c}6:{L(F0+n+4)}6'); put(Z,f'{c}6',f'=IF(ISNUMBER({c}7),TEXT({c}7,IF($CG$2=6,"yy/m/d","m/d"))&"〜","")',f(bold=True),C)
for i in range(R0,R1+1):
    x=lambda c:f"'業務台帳'!${c}{i}"
    Z[f'CA{i}']=f'=IF(AND(OR({x("AC")}="Not Started",{x("AC")}="In Progress"),ISNUMBER({x("V")}),N({x("H")})>0,OR($C$2="全員",$C$2={x("C")})),IF($E$2="担当者順",IFERROR(MATCH({x("C")},設定!$C$6:$C$35,0),99)*1000000,0)+{x("V")}+ROW()/100000,"")'
RK=f'$CA${R0}:$CA${R1}'
for i in range(G0,G1+1):
    Z[f'CB{i}']=f'=IFERROR(MATCH(SMALL({RK},{i-G0+1}),{RK},0),"")'
    g=lambda c:f'IF($CB{i}="","",INDEX({r(c)},$CB{i}))'
    Z[f'CC{i}']='='+g('H'); Z[f'CD{i}']='='+g('I'); Z[f'CE{i}']='='+g('V')
    for a,fm,al_,nf in (('A',f'=IF($CB{i}="","",{i-G0+1})',C,None),('B','='+g('A'),C,None),('C','='+g('D'),LW,None),('D','='+g('C'),C,None),('E','='+g('AC'),C,None),('F','='+g('V'),C,'mm/dd')):
        put(Z,f'{a}{i}',fm,f(bold=a=='C',color='98A2B3' if a=='A' else '1F2937'),al_,nf=nf); Z[f'{a}{i}'].border=Border(bottom=th)
    for n in range(ND):
        c=L(F0+n); h=f'{c}$7'; hit=lambda e:f'AND({h}<=WORKDAY({e}+1,-1),{h}+$CG$2>=WORKDAY({e}+1,-1))'
        put(Z,f'{c}{i}',f'=IF(OR($CB{i}="",{h}=""),"",IF({hit(f"$CE{i}")},"●",IF(AND($CD{i}<>$CE{i},{hit(f"$CD{i}")}),"▽","")))',f(size=8,color='1F2937'),C)
    Z.row_dimensions[i].height=22
rg=f'G{G0}:{CE}{G1}'; h='G$7'; on=f'$CB{G0}<>"",ISNUMBER({h})'; en=f'{h}+$CG$2'
def zc(x,area=rg,**k): Z.conditional_formatting.add(area,FormulaRule(formula=[x],**k))
# 今日の列（土日は直前の金曜）。棒の色と赤い縦線を同じ規則で指定し、線が棒の上でも途切れないようにする
TD=f'{h}<=WORKDAY({BASE}+1,-1),{en}>=WORKDAY({BASE}+1,-1)'
rl=Side(style='thin',color='C00000'); LINE=Border(left=rl,right=rl); BAND='FCE4E1'
BARS=[(f'{on},$CE{G0}<{BASE},{h}<={BASE},OR({h}>$CE{G0},{en}>={BASE})',RD,'FFFFFF'),
 (f'{on},$CE{G0}>$CD{G0},{h}>$CD{G0},{h}<=$CE{G0}',LB,'1F2937'),
 (f'{on},{en}>=$CC{G0},{h}<=$CE{G0},$E{G0}="In Progress"',BL,'FFFFFF'),
 (f'{on},{en}>=$CC{G0},{h}<=$CE{G0}',GY,'1F2937')]
for x,co,fc in BARS: zc(f'AND(ISNUMBER({h}),{TD},{x})',fill=fill(co),font=Font(color=fc),border=LINE)
zc(f'AND(ISNUMBER({h}),{TD})',fill=fill(BAND),border=LINE)
for x,co,fc in BARS: zc(f'AND({x})',fill=fill(co),font=Font(color=fc))
zc(f'AND($CG$2=0,ISNUMBER({h}),COUNTIF(設定!$N$5:$N$44,{h})>0)',fill=fill('EEF0F3'))
gl=Side(style='thin',color='98A2B3')
zc(f'AND(ISNUMBER({h}),MOD(COLUMN()-{F0},5)=0)',border=Border(left=gl,bottom=th)); zc(f'ISNUMBER({h})',border=Border(bottom=th))
hd=f'G7:{CE}7'
zc(f'AND(ISNUMBER({h}),{TD})',hd,fill=fill('C00000'),font=Font(color='FFFFFF',bold=True)); zc(f'ISNUMBER({h})',hd,fill=fill(SL),font=Font(color='FFFFFF'))
zc('G$6<>""',f'G6:{CE}6',fill=fill(NAVY),font=Font(color='FFFFFF',bold=True),border=Border(left=gl))
Z.conditional_formatting.add(f'F{G0}:F{G1}',FormulaRule(formula=[f'AND(ISNUMBER($F{G0}),$F{G0}<{BASE})'],font=Font(color='B42318',bold=True)))
note(Z,'A5',f'=IF(COUNT({RK})>{NG},"表示は{NG}件までです。残り"&(COUNT({RK})-{NG})&"件は、担当者で絞り込んで確認してください。","表示："&COUNT({RK})&"件。赤い縦線が今日です。期間は「設定」で変えられます。")')
for c in range(ci('CA'),ci('CG')+1): Z.column_dimensions[L(c)].hidden=True
Z.freeze_panes='G8'; Z.sheet_properties.tabColor='F5C842'; Z.print_title_rows='6:7'; Z.print_area=f'A1:{CE}{G1}'
Z.page_setup.orientation='landscape'; Z.page_setup.paperSize=9; Z.page_setup.fitToWidth=1; Z.page_setup.fitToHeight=0; Z.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
# ---- 会議ビュー
V.merge_cells('A2:B2'); put(V,'A2','担当者',f(bold=True),C); put(V,'C2','全員',f(bold=True,size=11),C,INP,bd=1)
dv(V,'C2',type='list',formula1=lst('C',5,NM+1),error=PICK); note(V,'D2','← 黄色のセルで担当者を選べます。業務の更新は、一覧の右端の「開く」から行います。')
V.merge_cells('K2:N2'); put(V,'K2','=HYPERLINK("#\'議事録\'!A5","会議の後：議事録を作る →")',f(bold=True,color='1D5FBF'),C,'E8F0FB',bd=1)
for x in 'LMN': V[f'{x}2'].border=BD
V.merge_cells('E1:F1'); put(V,'E1','入力する',f(bold=True,size=9),C,INP,bd=1); V['F1'].border=BD
V.merge_cells('G1:H1'); put(V,'G1','入力しない（自動）',f(bold=True,size=9,color='475467'),C,'DDE1E7',bd=1); V['H1'].border=BD
V.merge_cells('K1:N1'); put(V,'K1',f'={BASE}',f(bold=True,size=12),Alignment(horizontal='right',vertical='center'),nf=DF); V.row_dimensions[2].height=22
s=sel('$C$2')
def al(x): return f'COUNTIFS({r("X")},"{x}",{s})'
def rate(j,m):
    b=f'{r(m)},">="&EOMONTH({BASE},-1)+1,{r(m)},"<"&EOMONTH({BASE},0)+1,{s}'; o,x=[f'COUNTIFS({r(j)},"{z}",{b})' for z in '○×']
    return f'IF({o}+{x}=0,"-",TEXT({o}/({o}+{x}),"0%"))'
wk=lambda c,ex='':f'COUNTIFS({r(c)},">"&{BASE}-7,{r(c)},"<="&{BASE},{ex}{s})'
for a,b,t,x,co in [('A','B','未完了','='+two('',s),NAVY),('C','C','今月の OTD / FCA / FTR','='+rate('Y','V')+'&" / "&'+rate('Z','I')+'&" / "&'+rate('AA','L'),NAVY),
 ('D','D','期限超過',f'=COUNTIFS({r("W")},"<0",{s})',RED[1]),('E','F','本日・期限間近',f'=COUNTIFS({r("W")},">=0",{r("W")},"<="&{NEAR},{s})',AMB[1]),('G','H','優先度「高」','='+two(f'{r("F")},"高",',s),NAVY),
 ('I','I','入力要確認','='+bad(s),PUR[1]),('J','J','直近7日の 新規 / 完了',f'={wk("H")}&" / "&{wk("L",r("AC")+",\"Completed\",")}',NAVY),
 ('K','L','Not Started / In Progress',f'=COUNTIFS({r("AC")},"Not Started",{s})&" / "&COUNTIFS({r("AC")},"In Progress",{s})',NAVY),('M','N','停滞','='+'+'.join(al(x) for x in STALL),AMB[1])]:
    for q in(4,5):
        if a!=b: V.merge_cells(f'{a}{q}:{b}{q}')
        for z in range(ci(a),ci(b)+1): V.cell(q,z).border=BD
    put(V,a+'4',t,f(size=9,color='475467'),C,GREY,bd=1); put(V,a+'5',x,f(bold=True,size=18,color=co),C,GREY,bd=1)
V.row_dimensions[4].height=20; V.row_dimensions[5].height=36; V.row_dimensions[6].height=20
# 長い業務内容・次アクションは、下の行に続きを送って全文を表示する。
# O=台帳の行番号 P=順番 Q・S=この行から先の残りの文 R・T=この行に出す文字数（すべて非表示）
N=120; last=8+N-1; cnt=f'COUNT({r("AB")})'
CD,CJ=30,36   # 1行（2段）に出す文字数：業務内容、次アクション
more=lambda i:f'OR(LEN($Q{i})>$R{i},LEN($S{i})>$T{i})'
left=f'({cnt}-$P{last}+IF({more(last)},1,0))'
note(V,'A6',f'=IF(AND($O{last}<>"",{left}>0),"表示しきれない業務が"&{left}&"件あります。業務台帳で確認してください。","未完了と入力要確認の業務を、期限の早い順（同日なら優先度順）に表示。長い文は下の行に続きます。更新は右端の「開く」から台帳で行います。")')
VH=[('#',5,None),('業務No.',10,'A'),('業務内容',38,'D'),('担当者',13,'C'),('優先度',8,'F'),('期限',10,'V'),('残日数',8,'W'),('ステータス',13,'AC'),('アラート',19,'X'),('次アクション',46,'N'),('次アクション\n期日',17,'O'),('業務種別',14,'E'),('依頼者',12,'B'),('台帳',8,None)]
for i,(h,w,_) in enumerate(VH): head(V,f'{L(i+1)}7',h); V.column_dimensions[L(i+1)].width=w
V.row_dimensions[7].height=32
def cut(t,n):   # 改行で区切る。なければn文字で区切り、句読点は前の行に、英単語は途中で切らない
    nl=f'FIND(CHAR(10),{t}&CHAR(10))'; w=f'MID({t},{n-13},15)'; k=f'(LEN({w})-LEN(SUBSTITUTE({w}," ","")))'
    return f'=IF({t}="",0,IF({nl}<={n+1},MIN({nl},LEN({t})),IF(ISNUMBER(FIND(MID({t},{n+1},1),"、。，．」）")),{n+1},IF({k}=0,{n},{n-14}+FIND("§",SUBSTITUTE({w}," ","§",{k}))))))'
for i in range(8,last+1):
    top=i==8; new='TRUE' if top else f'$P{i}<>$P{i-1}'
    V[f'P{i}']=1 if top else f'=IF({more(i-1)},$P{i-1},$P{i-1}+1)'
    V[f'O{i}']=f'=IFERROR(MATCH(SMALL({r("AB")},$P{i}),{r("AB")},0),"")'
    for a,b,src,n in(('Q','R','D',CD),('S','T','N',CJ)):
        full=f'SUBSTITUTE(SUBSTITUTE(INDEX({r(src)},$O{i})&"",CHAR(13),""),CHAR(10)&CHAR(10),CHAR(10))'
        V[f'{a}{i}']=f'=IF($O{i}="","",'+(full if top else f'IF({new},{full},MID(${a}{i-1},${b}{i-1}+1,32767))')+')'
        V[f'{b}{i}']=cut(f'${a}{i}',n)
    G1st=f'OR($O{i}="",NOT({new}))'
    put(V,f'A{i}',f'=IF({G1st},"",$P{i})',f(color='98A2B3'),C)
    for q,(h,w,src) in enumerate(VH):
        if src in('D','N') and src:
            a,b=('Q','R') if src=='D' else('S','T')
            put(V,f'{L(q+1)}{i}',f'=SUBSTITUTE(LEFT(${a}{i},${b}{i}),CHAR(10),"")',f(bold=q==2),LW)
        elif src:
            ix=f'INDEX({r(src)},$O{i})'; put(V,f'{L(q+1)}{i}',f'=IF({G1st},"",IF({ix}="","",{ix}))',f(),C,nf='mm/dd' if src in'VO' else '0' if src=='W' else None)
    put(V,f'N{i}',f'=IF({G1st},"",HYPERLINK("#\'業務台帳\'!K"&($O{i}+{R0-1}),"開く"))',f(color='1D5FBF',underline='single'),C); V.row_dimensions[i].height=32
alerts(V,f'I8:I{last}','$I8'); cf(V,f'G8:G{last}','AND(ISNUMBER($G8),$G8<0)',(GREY,RED[1])); cf(V,f'E8:E{last}','$E8="高"',(GREY,RED[1]))
cf(V,f'K8:K{last}',f'AND(ISNUMBER($K8),$K8<{BASE})',(GREY,RED[1]))
V.conditional_formatting.add(f'A8:N{last}',FormulaRule(formula=['AND($O8<>"",$P8<>$P9)'],border=Border(bottom=th),fill=fill(GREY)))
V.conditional_formatting.add(f'A8:N{last}',FormulaRule(formula=['$O8<>""'],fill=fill(GREY)))
for x in 'OPQRST': V.column_dimensions[x].hidden=True; V.freeze_panes='A8'
# ---- 議事録（並びは台帳のAH列：完了→新規→継続。長い文は会議ビューと同じ方法で下の行に続ける）
# 左から A〜D列=出席、F〜M列=書く欄（5〜10行）とメール用の本文と表（14行〜）、Z列=チャット用の文章。O〜Y列は非表示の計算列
MI=wb.create_sheet('議事録'); MI.sheet_view.showGridLines=False
MW=[('区分',9),('業務No.',10),('業務内容',38),('担当者',13),('期限',10),('今の状況',18),('決定事項・次アクション',46),('次の期日',10)]
for (h,w_),x in zip(MW,'FGHIJKLM'): MI.column_dimensions[x].width=w_
MI.column_dimensions['E'].width=3; MI.column_dimensions['N'].width=3; MI.column_dimensions['Z'].width=110
for x,w_ in zip('ABCD',(6,18,6,18)): MI.column_dimensions[x].width=w_
M0,MN=22,120; M1=M0+MN-1; AH=r("AL"); NT=f'COUNT({AH})'
WK,WL='月火水木金土日',1
KL,KR,KC='（','）','、'
MD=f'TEXT({BASE},"m/d")&"{KL}"&MID("{WK}",(WEEKDAY({BASE},2)-1)*{WL}+1,{WL})&"{KR}"'
note(MI,'A1','① 出席と黄色の欄を直す　② 青いボタンを押して範囲を選ぶ　③ Ctrl+Cでコピーし、メールかチャットに貼り付ける（PDFは、印刷の設定で「選択した部分を印刷」を選ぶ）')
put(MI,'A2','議事録',f(bold=True,size=16,color=NAVY),PL)
MI.merge_cells('F2:G2'); put(MI,'F2','載せる業務',f(bold=True),RT); put(MI,'H2','未完了すべて',f(bold=True),C,INP,bd=1)
MI.merge_cells('I2:J2'); put(MI,'I2','前回の会議日',f(bold=True),RT); put(MI,'K2',None,f(bold=True),C,INP,nf=DF,bd=1)
MI['V2']=f'=IF(ISNUMBER($K$2),$K$2,WORKDAY({BASE},-1,設定!$N$5:$N$44))'
dv(MI,'H2',('載せる業務','「要対応だけ」は、アラートあり・優先度「高」・期限まで7日以内。会議中に更新してアラートが消えた業務は載らなくなる'),type='list',formula1='"未完了すべて,要対応だけ"',error=PICK)
dv(MI,'K2',('前回の会議日','空欄なら前の営業日。会議が空いたときだけ入力し、次の会議では消す'),type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/12/28）。')
btn=lambda a,z,rg,t:(MI.merge_cells(f'{a}:{z}'),[setattr(c_,'border',BD) for c_ in MI[f'{a}:{z}'][0]],put(MI,a,f'=HYPERLINK("#\'{MI.title}\'!{rg},"{t}")',f(bold=True,color='FFFFFF'),C,'1D5FBF',bd=1))
btn('F3','H3',f'F14:M"&MAX({M0},{M0-1}+COUNT($P${M0}:$P${M1}))','メール用の本文と表を選ぶ'); btn('I3','K3',f'Z14:Z"&MIN({M1},{M0-1}+MAX(1,{NT}))','チャット用の文章を選ぶ')
MI.merge_cells('L2:M3'); put(MI,'L2',f'=IF({NT}>MAX($P${M0}:$P${M1}),"表に載せきれない業務があります。「要対応だけ」に切り替えてください。","内容は毎日変わります。会議のたびに、その日のうちに送るか残してください。")',f(size=9,color=SL),LW)
MI.row_dimensions[2].height=28; MI.row_dimensions[3].height=28
def bar_(a,b,t): MI.merge_cells(f'{a}:{b}'); put(MI,a,t,f(bold=True,color='FFFFFF'),PL,NAVY)
bar_('F4','M4','書く欄（業務のことは台帳から入るので、書かなくてよい）'); bar_('F11','M11','メール用（自動で作成）'); put(MI,'Z11','チャット用（自動で作成）',f(bold=True,color='FFFFFF'),PL,NAVY)
for i_ in (4,11): MI.row_dimensions[i_].height=24
def mrow(i,t,v,yl,h,n=1):   # n行分をまとめて1つの欄にする
    e_=i+n-1
    for x in 'FGHIJKLM':
        for q in range(i,e_+1): MI[f'{x}{q}'].border=BD
    MI.merge_cells(f'F{i}:G{e_}'); MI.merge_cells(f'H{i}:M{e_}')
    put(MI,f'F{i}',t,f(bold=True),LW,GREY,bd=1); put(MI,f'H{i}',v,f(),LW,INP if yl else None,bd=1)
    for q in range(i,e_+1): MI.row_dimensions[q].height=h
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
# 参加者：名前は「設定」から。W=参加した担当者 X=欠席の担当者 Y=参加した依頼者（1行ずつつなげていく）
for a,b,t in (('A','B','出席：担当者'),('C','D','出席：依頼者')): bar_(f'{a}4',f'{b}4',t)
for i in range(5,5+NM):
    k=i==5
    put(MI,f'A{i}','☑',f(size=13),C); put(MI,f'C{i}','☐',f(size=13),C)
    put(MI,f'B{i}',f'=IF(設定!$C${i+1}="","",設定!$C${i+1})',f(),PL); put(MI,f'D{i}',f'=IF(設定!$A${i}="","",設定!$A${i})',f(),PL)
    pv=lambda x:'' if k else f'{x}{i-1}&'
    MI[f'W{i}']=f'={pv("W")}IF(AND($B{i}<>"",$A{i}="☑"),"{KC}"&$B{i},"")'
    MI[f'X{i}']=f'={pv("X")}IF(AND($B{i}<>"",$A{i}<>"☑"),"{KC}"&$B{i},"")'
    MI[f'Y{i}']=f'={pv("Y")}IF(AND($D{i}<>"",$C{i}="☑",COUNTIFS($B$5:$B${4+NM},$D{i},$A$5:$A${4+NM},"☑")=0),"{KC}"&$D{i},"")'
for a,b in (('A','B'),('C','D')):
    g=f'{a}5:{b}{4+NM}'
    MI.conditional_formatting.add(f'{a}5:{a}{4+NM}',Rule(type='expression',formula=[f'${b}5=""'],dxf=DifferentialStyle(font=Font(color='FFFFFF'),numFmt=NumberFormat(numFmtId=190,formatCode=';;;'))))
    MI.conditional_formatting.add(f'{a}5:{a}{4+NM}',FormulaRule(formula=[f'${b}5<>""'],fill=fill(INP),border=BD))
    MI.conditional_formatting.add(f'{b}5:{b}{4+NM}',FormulaRule(formula=[f'AND(${b}5<>"",${a}5<>"☑")'],font=Font(color='98A2B3'),border=BD))
    MI.conditional_formatting.add(f'{b}5:{b}{4+NM}',FormulaRule(formula=[f'${b}5<>""'],border=BD))
    dv(MI,f'{a}5:{a}{4+NM}',('出席','☑＝出席、☐＝欠席。前回の内容が残るので、変わった人だけ直す'),type='list',formula1='"☑,☐"',error=PICK)
LS_=4+NM; cutk=lambda x:f'MID({x},{len(KC)+1},2000)'
PT=f'=IF($W${LS_}&$Y${LS_}="","なし",IF($W${LS_}="","",{cutk(f"$W${LS_}")})&IF($Y${LS_}="","",IF($W${LS_}="","","{KC}")&{cutk(f"$Y${LS_}")}))&IF($X${LS_}="","","　欠席："&{cutk(f"$X${LS_}")})'
mrow(5,'件名の会議名','グループ業務 会議',True,24)
FD=[('決定事項・共有事項',6,18,50,3),('相談・未決事項',9,19,50,2)]
for t,a,b,h,n in FD: mrow(a,t,None,True,24,n); mrow(b,t,f'=IF($H${a}="","なし",$H${a})',False,h)
mrow(12,'件名',f'="【議事録】"&IF(TRIM($H$5)="","",TRIM($H$5)&" ")&TEXT({BASE},"yyyy/")&{MD}',False,26)
MI.merge_cells('F14:M14'); GR='お疲れさまです。本日の会議の議事録を共有します。担当業務の内容と期日をご確認ください。'
put(MI,'F14',GR,f(),PL); MI.row_dimensions[14].height=26
mrow(15,'会議日',f'=TEXT({BASE},"yyyy/")&{MD}',False,22)
al2=lambda x:f'COUNTIFS({r("X")},"{x}")'
ST_=f'"未完了 "&(COUNTIFS({r("AC")},"Not Started")+COUNTIFS({r("AC")},"In Progress"))&"件（期限超過 "&COUNTIFS({r("W")},"<0")&"、本日・期限間近 "&COUNTIFS({r("W")},">=0",{r("W")},"<="&{NEAR})&"、停滞 "&({"+".join(al2(x) for x in STALL)})&"）。前回（"&TEXT($V$2,"m/d")&"）以降の完了 "&COUNTIFS({AH},"<1000000")&"件、新規 "&COUNTIFS({AH},">=1000000",{AH},"<2000000")&"件"'
mrow(16,'参加者',PT,False,36)
mrow(17,'全体状況','='+ST_,False,26)
MI.merge_cells('F20:M20'); put(MI,'F20','■ 業務ごとの決定事項・次アクション',f(bold=True,size=11,color=NAVY),PL); MI.row_dimensions[20].height=26
for (h,_),x in zip(MW,'FGHIJKLM'): head(MI,f'{x}21',h)
MI.row_dimensions[21].height=24
one_=lambda x:f'SUBSTITUTE(SUBSTITUTE({x}&"",CHAR(13),""),CHAR(10)," / ")'   # 改行があると貼り付けで崩れるため1行にする
for i,v in ((14,f'=$H$12'),(15,'本日の会議の議事録です。'),(16,'="参加者："&$H$16'),(17,'="全体状況："&$H$17'),(18,f'="決定事項・共有事項："&{one_("$H$18")}'),(19,f'="相談・未決事項："&{one_("$H$19")}'),(20,'=""'),(21,'■ 業務ごとの決定事項・次アクション')):
    put(MI,f'Z{i}',v,f(bold=i in(14,21)),Alignment(vertical='center',indent=1))
KB=lambda ah:f'IF({ah}<1000000,"完了",IF({ah}<2000000,"新規","継続"))'
for i in range(M0,M1+1):
    top=i==M0; new='TRUE' if top else f'$P{i}<>$P{i-1}'; k=i-M0+1
    MI[f'P{i}']=f'=IF({NT}=0,"",1)' if top else f'=IF($P{i-1}="","",IF({more(i-1)},$P{i-1},IF($P{i-1}<{NT},$P{i-1}+1,"")))'
    MI[f'O{i}']=f'=IF($P{i}="","",MATCH(SMALL({AH},$P{i}),{AH},0))'
    ix=lambda c,o='O':f'INDEX({r(c)},${o}{i})'
    act=lambda o:f'IF({ix("AC",o)}="Completed","初回確認："&{ix("M",o)},{ix("N",o)})'
    now=lambda o:f'IF({ix("AC",o)}="Completed","完了 "&TEXT({ix("L",o)},"m/d"),IF({ix("X",o)}<>"",{ix("X",o)},{ix("AC",o)}))'
    for a,b,src,n in(('Q','R',ix('D'),CD),('S','T',act('O'),CJ)):
        full=f'SUBSTITUTE(SUBSTITUTE({src}&"",CHAR(13),""),CHAR(10)&CHAR(10),CHAR(10))'
        MI[f'{a}{i}']=f'=IF($O{i}="","",'+(full if top else f'IF({new},{full},MID(${a}{i-1},${b}{i-1}+1,32767))')+')'
        MI[f'{b}{i}']=cut(f'${a}{i}',n)
    sk=f'OR($O{i}="",NOT({new}))'
    for x,v,nf in (('F',KB(ix('AL')),None),('G',ix('A'),None),('I',f'{ix("C")}&""',None),('J',ix('V'),'mm/dd'),('K',now('O'),None),('M',f'IF(OR({ix("AC")}="Completed",{ix("O")}=""),"",{ix("O")})','mm/dd')):
        put(MI,f'{x}{i}',f'=IF({sk},"",{v})',f(),C,nf=nf)
    for x,a,b in (('H','Q','R'),('L','S','T')): put(MI,f'{x}{i}',f'=SUBSTITUTE(LEFT(${a}{i},${b}{i}),CHAR(10),"")',f(bold=x=='H'),LW)
    # 文章：1業務1行
    MI[f'U{i}']=f'=IF({k}>{NT},"",MATCH(SMALL({AH},{k}),{AH},0))'
    dt=lambda c:f'IF(ISNUMBER({ix(c,"U")}),TEXT({ix(c,"U")},"m/d"),"未定")'
    put(MI,f'Z{i}',f'=IF($U{i}="","","・【"&{KB(ix("AL","U"))}&"】"&{ix("A","U")}&" "&{one_(ix("D","U"))}&"{KL}"&{ix("C","U")}&"、期限 "&{dt("V")}&"{KC}"&{now("U")}&"{KR}"&IF({act("U")}="",""," → "&{one_(act("U"))}&IF(OR({ix("AC","U")}="Completed",{ix("O","U")}=""),"","（期日 "&TEXT({ix("O","U")},"m/d")&"）")))',f(),Alignment(vertical='center',indent=1))
    MI.row_dimensions[i].height=32
cf(MI,f'K{M0}:K{M1}',f'$K{M0}="期限超過"',(None,RED[1])); cf(MI,f'F{M0}:F{M1}',f'$F{M0}="完了"',(None,GRN[1])); cf(MI,f'F{M0}:F{M1}',f'$F{M0}="新規"',(None,'1D5FBF'))
MI.conditional_formatting.add(f'F{M0}:M{M1}',FormulaRule(formula=[f'AND($O{M0}<>"",$P{M0}<>$P{M0+1})'],border=Border(bottom=th)))
for x in 'OPQRSTUVWXY': MI.column_dimensions[x].hidden=True
MI.freeze_panes='A4'; MI.sheet_properties.tabColor=RED[1]; MI.print_title_rows='21:21'; MI.print_area=f'F14:M{M1}'
MI.page_setup.orientation='landscape'; MI.page_setup.paperSize=9; MI.page_setup.fitToWidth=1; MI.page_setup.fitToHeight=0; MI.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
wb.move_sheet(MI,offset=2-wb.index(MI))
# ---- 担当の偏り（縦=業務種別、横=担当者）
CO=wb.create_sheet('担当の偏り'); CO.sheet_view.showGridLines=False
put(CO,'A1','担当の偏り（担当者×業務種別）',f(bold=True,size=16,color=NAVY),PL); CO.row_dimensions[1].height=30; CO.row_dimensions[2].height=22
put(CO,'A2','依頼日の期間',f(bold=True),RT); put(CO,'B2','直近6か月',f(bold=True),C,INP,bd=1)
dv(CO,'B2',('依頼日の期間','依頼日の月で絞り込む。直近は今月を含む'),type='list',formula1='"直近3か月,直近6か月,直近12か月,全期間"',error=PICK)
note(CO,'D2','← 切り替えられます。台帳の担当者と業務種別から自動で数えます（完了も含み、Cancelledは除く）。')
CO['AL2']=f'=IF($B$2="全期間",0,EDATE({BASE}-DAY({BASE})+1,IF($B$2="直近3か月",-2,IF($B$2="直近12か月",-11,-5))))'
c0,c1,CM=L(7),L(6+NM),3   # 担当者の列（G〜AJ）、判定に必要な件数
for x,h,w_ in zip('ABCDEF',['業務種別','件数','担当した\n人数','最も多い人','その人の\n割合','判定'],[22,12,12,18,12,16]): head(CO,x+'10',h); CO.column_dimensions[x].width=w_
CO.row_dimensions[10].height=38
for k in range(NM):
    x=L(7+k); put(CO,f'{x}10',f'=IF(設定!$C${6+k}="","",設定!$C${6+k})',f(bold=True),C); CO.column_dimensions[x].width=14
for i in range(13,13+NTY):
    s_=i-7; b=f'$A{i}=""'; CO.row_dimensions[i].height=24
    put(CO,f'A{i}',f'=IF(設定!$E${s_}="","",設定!$E${s_})',f(bold=True),LW)
    for k in range(NM):
        x=L(7+k); put(CO,f'{x}{i}',f'=IF(OR({b},{x}$10=""),"",COUNTIFS({r("C")},{x}$10,{r("E")},$A{i},{r("AC")},"<>Cancelled",{r("H")},">="&$AL$2))',f(),C,nf='0;;')
    g=f'${c0}{i}:${c1}{i}'
    put(CO,f'B{i}',f'=IF({b},"",SUM({g}))',f(bold=True),C,nf='0'); put(CO,f'C{i}',f'=IF({b},"",COUNTIF({g},">0"))',f(),C,nf='0')
    put(CO,f'D{i}',f'=IF({b},"",IF($B{i}=0,"-",INDEX(${c0}$10:${c1}$10,MATCH(MAX({g}),{g},0))&IF(COUNTIF({g},MAX({g}))>1," ほか","")))',f(),C)
    put(CO,f'E{i}',f'=IF({b},"",IF($B{i}=0,"-",MAX({g})/$B{i}))',f(),C,nf='0%')
    put(CO,f'F{i}',f'=IF({b},"",IF($B{i}=0,"-",IF($B{i}<{CM},"件数が少ない",IF($C{i}=1,"1人だけ",IF($E{i}>=0.7,"偏り","分散")))))',f(bold=True),C)
    CO[f'AM{i}']=f'=IF($F{i}="1人だけ","、"&$A{i}&"（"&$D{i}&"）","")'
put(CO,'A11','合計',f(bold=True),PL,GREY,bd=1); put(CO,'B11','=SUM(B13:B32)',f(bold=True),C,GREY,nf='0',bd=1)
for x in 'CDEF': put(CO,f'{x}11','',fl=GREY,bd=1)
put(CO,'A12','担当した種別の数',f(bold=True),PL,GREY,bd=1)
for x in 'BCDEF': put(CO,f'{x}12','',fl=GREY,bd=1)
for k in range(NM):
    x=L(7+k); put(CO,f'{x}11',f'=IF({x}$10="","",SUM({x}13:{x}32))',f(bold=True),C,nf='0'); put(CO,f'{x}12',f'=IF({x}$10="","",COUNTIF({x}13:{x}32,">0"))',f(bold=True),C,nf='0')
CO.row_dimensions[11].height=22; CO.row_dimensions[12].height=22
put(CO,'A4','=IF($B$11=0,"この期間の業務はありません。",IF(COUNTIF($F$13:$F$32,"1人だけ")=0,"1人だけで担当している業務種別はありません。","1人だけの業務種別："&MID('+'&'.join(f'$AM${i}' for i in range(13,13+NTY))+',2,500)))',f(bold=True,size=12,color=RED[1]),PL); CO.row_dimensions[4].height=24
cf(CO,'A4','COUNTIF($F$13:$F$32,"1人だけ")=0',(None,GRN[1]))
for i,t in enumerate((f'1人だけ：{CM}件以上あり、担当者が1人しかいない。その人が休むと止まるので、次に教える人を決める。','偏り：1人が70%以上を担当している。少しずつ別の人にも振る。',f'{CM}件未満は、偶然の可能性があるので判定しない。','「担当した種別の数」は、任せられる範囲を広げる相談に使う。人の評価や順位づけには使わない。'),5): note(CO,f'A{i}',t)
cf(CO,'F13:F32','$F13="1人だけ"',RED); cf(CO,'F13:F32','$F13="偏り"',AMB); cf(CO,'F13:F32','$F13="分散"',GRN); cf(CO,'F13:F32','$F13="件数が少ない"',(None,'98A2B3'))
def cz(g,x,**k): CO.conditional_formatting.add(g,FormulaRule(formula=[x],**k))
G_=f'{c0}13:{c1}32'
cz(G_,f'AND(N({c0}13)>0,$F13="1人だけ")',fill=fill(RED[0]),font=Font(color=RED[1],bold=True),border=BD); cz(G_,f'AND(N({c0}13)>0,$F13="偏り",{c0}13=MAX(${c0}13:${c1}13))',fill=fill(AMB[0]),font=Font(color=AMB[1],bold=True),border=BD)
cz(G_,f'AND($A13<>"",{c0}$10<>"",N({c0}13)>0)',fill=fill('DCE9F7'),border=BD); cz(G_,f'AND($A13<>"",{c0}$10<>"")',border=BD)
cz('A13:F32','$A13<>""',border=BD); cz(f'{c0}10:{c1}10',f'{c0}10<>""',fill=fill(NAVY),font=Font(color='FFFFFF',bold=True),border=BD); cz(f'{c0}11:{c1}12',f'{c0}$10<>""',fill=fill(GREY),border=BD)
for x in ('AL','AM'): CO.column_dimensions[x].hidden=True
CO.freeze_panes='B11'; CO.sheet_properties.tabColor='5B34B5'; CO.page_setup.orientation='landscape'; CO.page_setup.paperSize=9; CO.page_setup.fitToWidth=1; CO.page_setup.fitToHeight=1; CO.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
wb.move_sheet(CO,offset=wb.index(Y)+1-wb.index(CO))
# ---- 工数の予実（工数予実＝見る、工数実績＝毎月入力、工数計画＝年度初めに入力）
X=wb.create_sheet('工数予実'); XA=wb.create_sheet('工数実績'); XP=wb.create_sheet('工数計画')
OFFN='台帳外（定常業務など）'; H0,H1=6,305; MC=[L(4+k) for k in range(12)]; PC=[L(3+k) for k in range(12)]   # 実績はD〜O列、計画はC〜N列が12か月
for w_,t_ in ((X,'工数の予実（単位：人時）'),(XA,'工数の実績（単位：人時）'),(XP,'工数の計画（単位：人時）')):
    w_.sheet_view.showGridLines=False; put(w_,'A1',t_,f(bold=True,size=16,color=NAVY),PL); w_.row_dimensions[1].height=30
U_=Protection(locked=False); num='#,##0.##;-#,##0.##;0'; num0='#,##0'; dif='+#,##0;-#,##0;0'
XN='工数予実!$X$3'   # 実績として集計する月数（年度の開始月から締め月まで）
dn=lambda w,rg: dv(w,rg,type='decimal',operator='between',formula1='0',formula2='99999',error='0以上の数字（人時）で入力してください。')
# 計画
put(XP,'A2','年度の開始月',f(bold=True),RT); put(XP,'B2',D(2026,10 if SAMPLE else 4,1),f(bold=True),C,INP,'yyyy/mm',1); XP.merge_cells('E2:F2'); put(XP,'E2','差の目安（±）',f(bold=True),RT); put(XP,'G2',.1,f(bold=True),C,INP,'0%',1)
note(XP,'H2','確保に対する実績の差がこの割合を超えたら、色で知らせます。'); note(XP,'A3','下の表に、プロジェクトごとの確保工数を月ごとに入れます。予実の集計に使うのは、合計の行だけです。')
XP.merge_cells('A4:B4'); head(XP,'A4','グループ全体（人時）'); XP['B4'].border=BD; head(XP,'O4','年間の合計')
for k,c in enumerate(PC): head(XP,f'{c}4',f'=EDATE(DATE(YEAR($B$2),MONTH($B$2),1),{k})'); XP[f'{c}4'].number_format='yyyy/mm'
J0,J1=10,39; PJ=[('プロジェクトA',[50]*12,'例：10月に確保'),('プロジェクトB',[35]*12,None),('プロジェクトC',[25]*3+[15]*9,'1月から縮小'),('プロジェクトD',[0]*3+[10]*9,'1月から開始'),('共通（定常業務など）',[20]*12,None)]
put(XP,'A5','確保工数の合計（自動）',f(bold=True),LW,GREY,bd=1); put(XP,'A6','見直した見込み（変わる月だけ）',f(bold=True),LW,GREY,bd=1)
for i in (5,6): XP.row_dimensions[i].height=28; XP.merge_cells(f'A{i}:B{i}'); XP[f'B{i}'].border=BD
for k,c in enumerate(PC):
    put(XP,f'{c}5',f'=SUM({c}{J0}:{c}{J1})',f(bold=True),C,GREY,num,1); put(XP,f'{c}6',{3:145,4:140}.get(k) if SAMPLE else None,f(),C,INP,num,1)
put(XP,'O5','=SUM(C5:N5)',f(bold=True),C,GREY,num,1); put(XP,'O6',None,fl=GREY,bd=1)
note(XP,'A7','見直した見込みは、グループ全体の人時を入れます。空欄の月は、確保と同じとみなします。締め月（オレンジの見出し）までの月は実績を使うので、無視されます。')
put(XP,'A8','プロジェクトごとの確保と実績（実績はコードで自動集計。「工数予実」のグラフには合計だけを使う）',f(bold=True,color=NAVY),PL); XP.row_dimensions[8].height=26; XP.row_dimensions[9].height=32
head(XP,'A9','プロジェクト',SL); head(XP,'B9','プロジェクト\nコード',SL); head(XP,'O9','年間の合計',SL); head(XP,'P9','メモ',SL); head(XP,'Q9','確認',SL)
for c_,t_ in (('R','確保\n（締め月まで）'),('S','実績\n（締め月まで）'),('T','差')): head(XP,f'{c_}9',t_,'0E7490')
for c in PC: head(XP,f'{c}9',f'={c}4',SL); XP[f'{c}9'].number_format='yyyy/mm'
for i in range(J0,J1+1):
    q=PJ[i-J0] if SAMPLE and i-J0<len(PJ) else (None,[None]*12,None)
    put(XP,f'A{i}',q[0],f(bold=True),LW,INP,bd=1); put(XP,f'B{i}',('PJ-001','PJ-002','PJ-003','PJ-004','PJ-900')[i-J0] if q[0] else None,f(),C,INP,'@',1); put(XP,f'P{i}',q[2],f(),LW,INP,bd=1)
    for k,c in enumerate(PC): put(XP,f'{c}{i}',q[1][k],f(),C,INP,num,1)
    put(XP,f'O{i}',f'=IF(COUNT(C{i}:N{i})=0,"",SUM(C{i}:N{i}))',f(bold=True),C,GREY,num,1)
    put(XP,f'Q{i}',f'=IF(COUNTA(A{i}:N{i})=0,"",IF(COUNTA(C{i}:N{i})<>COUNT(C{i}:N{i}),"数字以外の入力",IF(B{i}="","コードが空欄",IF(COUNTIF($B${J0}:$B${J1},B{i})>1,"コードの重複",""))))',f(),C,GREY,bd=1); XP.row_dimensions[i].height=22
    put(XP,f'R{i}',f'=IF(COUNTA(A{i}:N{i})=0,"",IF({XN}=0,0,SUM(C{i}:INDEX(C{i}:N{i},MAX(1,{XN})))))',f(),C,GREY,num,1)
    put(XP,f'S{i}',f'=IF(COUNTA(A{i}:N{i})=0,"",IF(B{i}="","-",SUMIFS(工数実績!$R${H0}:$R${H1},工数実績!$B${H0}:$B${H1},B{i})))',f(bold=True),C,GREY,num,1)
    put(XP,f'T{i}',f'=IF(ISNUMBER(S{i}),S{i}-R{i},"")',f(bold=True),C,GREY,dif,1)
put(XP,f'A{J1+1}','コードなし・計画にないコード',f(color=SL),LW,GREY,bd=1); put(XP,f'S{J1+1}',f'=SUM(工数実績!$R${H0}:$R${H1})-SUM(S{J0}:S{J1})',f(bold=True),C,GREY,num,1); XP.row_dimensions[J1+1].height=22
cf(XP,f'T{J0}:T{J1}',f'AND(ISNUMBER($T{J0}),ROUND($S{J0}-$R{J0}*(1+$G$2),6)>0)',RED); cf(XP,f'T{J0}:T{J1}',f'AND(ISNUMBER($T{J0}),ROUND($S{J0}-$R{J0}*(1-$G$2),6)<0)',AMB); cf(XP,f'S{J1+1}',f'ROUND($S${J1+1},6)>0',AMB)
dn(XP,f'C{J0}:N{J1}'); dn(XP,'C6:N6'); cf(XP,f'Q{J0}:Q{J1}',f'$Q{J0}<>""',PUR)
dv(XP,'B2',type='date',operator='greaterThan',formula1='36526',error='日付で入力してください（例: 2026/4/1）。'); dv(XP,'G2',type='decimal',operator='between',formula1='0.01',formula2='1',error='1%〜100%で入力してください。')
cf(XP,'C4:N4','C$4=工数予実!$X$2',(ORG,'7A3E00')); cf(XP,'C9:N9','C$9=工数予実!$X$2',(ORG,'7A3E00'))
for rg_ in ('B2','G2','C6:N6',f'A{J0}:N{J1}',f'P{J0}:P{J1}'):
    z_=XP[rg_]
    for row in (z_ if isinstance(z_,tuple) else ((z_,),)):
        for c in row: c.protection=U_
for c,w_ in [('A',32),('B',15),*[(c,10) for c in PC],('O',13),('P',28),('Q',16),('R',14),('S',14),('T',11)]: XP.column_dimensions[c].width=w_
XP.freeze_panes='C7'
# 実績
note(XA,'A2','担当者とプロジェクトコードごとに1行です。毎月、勤怠の時間（人時）をその月の列に写します。休みの時間は含めません。'); note(XA,'A3','オレンジの見出しが、今の締め月です。業務の内訳は、業務台帳のサイズから自動で計算します。')
head(XA,'A4','担当者'); head(XA,'B4','プロジェクト\nコード'); head(XA,'C4','プロジェクト（自動）',SL); head(XA,'P4','合計'); head(XA,'Q4','確認',SL); XA.row_dimensions[4].height=32
for a,c in zip(PC,MC): head(XA,f'{c}4',f'=工数計画!{a}4'); XA[f'{c}4'].number_format='yyyy/mm'
XA.merge_cells('A5:C5'); put(XA,'A5','グループの合計',f(bold=True),C,GREY,bd=1); XA['B5'].border=XA['C5'].border=BD; put(XA,'Q5',None,fl=GREY,bd=1)
for c in MC+['P']: put(XA,f'{c}5',f'=SUM({c}{H0}:{c}{H1})',f(bold=True),C,GREY,num,1)
XA.row_dimensions[5].height=24
RW=[]
if SAMPLE:
    RW=[['メンバーA','PJ-001',40,22,30],['メンバーA','PJ-900',6,6,7],['メンバーB','PJ-001',22,9,18],['メンバーB','PJ-002',18,14,24],['メンバーC','PJ-002',26,20,28],['メンバーC','PJ-003',14,9,13],['メンバーD','PJ-003',14,12,16],['メンバーD','PJ-900',8,8,14]]
for i in range(H0,H1+1):
    q=RW[i-H0] if i-H0<len(RW) else []
    for j,c_2 in enumerate(['A','B',*MC]):
        c=XA[f'{c_2}{i}']; c.value=q[j] if j<len(q) else None; c.font=f(); c.border=BD; c.fill=fill(INP); c.alignment=C; c.protection=U_; c.number_format=num if j>1 else '@' if j else 'General'
    ro=f'SUMPRODUCT(MAX(COUNTIF($B{i},工数計画!$B${J0}:$B${J1})*(工数計画!$B${J0}:$B${J1}<>"")*(ROW(工数計画!$B${J0}:$B${J1})-{J0-1})))'
    put(XA,f'C{i}',f'=IF(B{i}="","",IF({ro}=0,"",INDEX(工数計画!$A${J0}:$A${J1},{ro})&""))',f(color='475467'),LW,GREY,bd=1)
    put(XA,f'P{i}',f'=IF(COUNT(D{i}:O{i})=0,"",SUM(D{i}:O{i}))',f(bold=True),C,GREY,num,1)
    put(XA,f'Q{i}',f'=IF(COUNTA(A{i}:B{i},D{i}:O{i})=0,"",IF(A{i}="","担当者が空欄",IF(COUNTIF(設定!$C$6:$C$35,A{i})=0,"一覧にない担当者",IF(B{i}="","コードが空欄",IF(COUNTIF(工数計画!$B${J0}:$B${J1},B{i})=0,"計画にないコード",IF(COUNTIFS($A${H0}:$A${H1},A{i},$B${H0}:$B${H1},B{i})>1,"同じ組み合わせがある",IF(COUNTA(D{i}:O{i})<>COUNT(D{i}:O{i}),"数字以外の入力","")))))))',f(),C,GREY,bd=1)
    XA[f'R{i}']=f'=IF({XN}=0,0,SUM(D{i}:INDEX(D{i}:O{i},MAX(1,{XN}))))'
    XA.row_dimensions[i].height=20
dv(XA,f'B{H0}:B{H1}',('プロジェクトコード','「工数計画」に書いたコードを選ぶ'),type='list',formula1=f'工数計画!$B${J0}:$B${J1}',error='先に「工数計画」にプロジェクトコードを追加してください。')
dv(XA,f'A{H0}:A{H1}',type='list',formula1=lst('C',6,NM),error='「設定」の担当者に追加してください。'); dn(XA,f'D{H0}:O{H1}')
cf(XA,f'Q{H0}:Q{H1}',f'$Q{H0}<>""',PUR); cf(XA,'D4:O4','D$4=工数予実!$X$2',(ORG,'7A3E00'))
for c,w_ in [('A',16),('B',15),('C',24),*[(c,10) for c in MC],('P',11),('Q',22)]: XA.column_dimensions[c].width=w_
XA.freeze_panes='D6'; XA.auto_filter.ref=f'A4:Q{H1}'
# 予実
X['X2']=f'=IF(ISNUMBER($B$2),DATE(YEAR($B$2),MONTH($B$2),1),EDATE({BASE}-DAY({BASE})+1,-1))'; X['X2'].number_format=DF
X['X3']='=MAX(0,MIN(12,(YEAR($X$2)-YEAR(工数計画!$C$4))*12+MONTH($X$2)-MONTH(工数計画!$C$4)+1))'
put(X,'A2','締め月',f(bold=True),RT); put(X,'B2',D(2026,12,1) if SAMPLE else None,f(bold=True),C,INP,'yyyy/mm',1); X['B2'].protection=U_
dv(X,'B2',('締め月','実績がそろった最後の月。空欄なら先月'),type='list',formula1='工数計画!$C$4:$N$4',error='一覧から選んでください。')
put(X,'C2','=IF($X$3=0,"年度の開始前です。まだ実績は集計しません。",TEXT(INDEX(工数計画!$C$4:$N$4,$X$3),"yyyy/m")&"までを実績、その後を見込みとして集計しています。")',f(color=SL,size=9),PL)
T0,T1=10,21; TT=22
for a,b,t,v_,nf_ in (('A','B','締め月までの確保','=SUMIFS(B10:B21,$Y$10:$Y$21,1)',num0),('C','D','締め月までの実績','=C22',num0),('E','F','差（消化率）','=TEXT(C5-A5,"+#,##0;-#,##0;0")&IF(A5=0,"","（"&TEXT(C5/A5,"0%")&"）")',None),('G','I','年度末の見込み（年間の確保との差）','=TEXT(H21,"#,##0")&"（"&TEXT(H21-G21,"+#,##0;-#,##0;0")&"）"',None)):
    for q in (4,5):
        X.merge_cells(f'{a}{q}:{b}{q}')
        for z_ in range(ci(a),ci(b)+1): X.cell(q,z_).border=BD
    put(X,a+'4',t,f(size=9,color='475467'),C,GREY,bd=1); put(X,a+'5',v_,f(bold=True,size=16,color=NAVY),C,GREY,nf_,1)
X.row_dimensions[4].height=20; X.row_dimensions[5].height=34; X.row_dimensions[6].height=24; X.row_dimensions[7].height=20
put(X,'A6','=IF($G$21=0,"「工数計画」に確保工数を入れると、ここに結果が出ます。",IF($X$3=0,"",IF($A$5=0,"",TEXT($X$2,"m月")&"までの実績は、確保"&IF(ROUND($C$5-$A$5,0)=0,"と同じ","より"&TEXT(ABS($C$5-$A$5),"#,##0")&"人時"&IF($C$5>$A$5,"多い","少ない"))&"。"))&"年度末は、確保"&IF(ROUND($H$21-$G$21,0)=0,"どおりに","より"&TEXT(ABS($H$21-$G$21),"#,##0")&"人時"&IF($H$21>$G$21,"多く","少なく"))&"なる見込み。")',f(bold=True,size=12,color=NAVY),PL)
for i in range(NM): X[f'AC{5+i}']=f'=IF(OR($X$3=0,設定!$C${6+i}=""),"",IF(SUMIFS(INDEX(工数実績!$D${H0}:$O${H1},0,MAX(1,$X$3)),工数実績!$A${H0}:$A${H1},設定!$C${6+i})=0,"、"&設定!$C${6+i},""))'
X['AC4']='='+'&'.join(f'AC{5+i}' for i in range(NM)); ngx=f'(SUMPRODUCT(--(工数実績!$Q${H0}:$Q${H1}<>""))+SUMPRODUCT(--(工数計画!$Q${J0}:$Q${J1}<>"")))'
put(X,'A7',f'=IF(LEN($AC$4)=0,"","締め月の実績が未入力："&MID($AC$4,2,500)&"　")&IF({ngx}=0,"","入力に確認が要る行が"&{ngx}&"件あります（「工数実績」「工数計画」の「確認」の列）")',f(bold=True,color=AMB[1]),PL)
put(X,'A8','月ごとの予実',f(bold=True,color=NAVY),PL)
for c,h in zip('ABCDEFGHI',['月','確保','実績','見込み','差','消化率','確保の累積','実績＋見込み\nの累積','累積の差']): head(X,f'{c}9',h)
X.row_dimensions[9].height=32
for k in range(12):
    i=T0+k; p_,a_=PC[k],MC[k]; act=f'{k+1}<=$X$3'
    put(X,f'A{i}',f'=工数計画!{p_}4',f(bold=True),C,GREY,'yyyy/mm',1); put(X,f'B{i}',f'=工数計画!{p_}5',f(),C,nf=num0,bd=1)
    put(X,f'C{i}',f'=IF({act},工数実績!{a_}5,"")',f(bold=True),C,nf=num0,bd=1); put(X,f'D{i}',f'=IF({act},"",IF(工数計画!{p_}6="",B{i},工数計画!{p_}6))',f(color=SL),C,nf=num0,bd=1)
    put(X,f'E{i}',f'=N(C{i})+N(D{i})-B{i}',f(),C,nf=dif,bd=1); put(X,f'F{i}',f'=IF({act},IF(B{i}=0,"-",C{i}/B{i}),"")',f(),C,nf='0%',bd=1)
    put(X,f'G{i}',f'=SUM(B$10:B{i})',f(),C,nf=num0,bd=1); put(X,f'H{i}',f'=SUM(C$10:D{i})',f(),C,nf=num0,bd=1); put(X,f'I{i}',f'=H{i}-G{i}',f(bold=True),C,nf=dif,bd=1)
    X[f'W{i}']=f'=TEXT(A{i},"m月")'; X[f'Y{i}']=f'=IF({act},1,0)'; X[f'Z{i}']=f'=IF({act},H{i},0)'; X[f'AA{i}']=f'=IF({act},I{i},0)'; X[f'AB{i}']=f'=IF({act},0,I{i})'
    X.row_dimensions[i].height=20
put(X,f'A{TT}','合計',f(bold=True),C,GREY,bd=1)
for c,v_,nf_ in (('B','=SUM(B10:B21)',num0),('C','=SUM(C10:C21)',num0),('D','=SUM(D10:D21)',num0),('E','=SUM(E10:E21)',dif),('F',None,None),('G',None,None),('H',None,None),('I',None,None)): put(X,f'{c}{TT}',v_,f(bold=True),C,GREY,nf_,1)
TH_='工数計画!$G$2'
def lim(rg,c,a,b,ex=''): cf(X,rg,f'AND(ISNUMBER({c}),{ex}ROUND({a}-{b}*(1+{TH_}),6)>0)',RED); cf(X,rg,f'AND(ISNUMBER({c}),{ex}ROUND({a}-{b}*(1-{TH_}),6)<0)',AMB)
lim('E10:F21','$C10','$C10','$B10'); cf(X,'A10:A21','$A10=$X$2',(ORG,'7A3E00'))
# 業務種別ごとの実績
put(X,'A24','業務種別ごとの内訳（何に使ったか。業務台帳のサイズから計算した目安）',f(bold=True,color=NAVY),PL)
X.merge_cells('A25:B25'); head(X,'A25','業務種別'); X['B25'].border=BD
for c,h in zip('CDEFG',['締め月まで\nの累計','割合','前月までの\n月平均','締め月','平均との差']): head(X,f'{c}25',h)
X.row_dimensions[25].height=32; NQ='COUNTA(設定!$E$6:$E$25)'; Q0,Q1=27,49
KY=r('AI'); AC_,AM_=r('BD'),r('BE'); CT_=f'IF($X$3=0,0,SUM(INDEX(工数実績!$D${H0}:$O${H1},0,MAX(1,$X$3))))'
X.merge_cells('A26:B26'); X['B26'].border=BD
for i in range(26,Q1+1):
    k=i-Q0+1; tot_=i==26; un=f'$W{i}=2'; e='' if tot_ else f'IF($A{i}="","",'; z_='' if tot_ else ')'; fl_=GREY if tot_ else None
    if tot_: put(X,'A26','合計',f(bold=True),LW,GREY,bd=1)
    else:
        X.merge_cells(f'A{i}:B{i}')
        X[f'W{i}']=f'=IF({k}<={NQ},1,IF({k}={NQ}+1,3,IF(AND({k}={NQ}+2,SUMIFS({AC_},{KY},"§未")>0.001),2,0)))'
        put(X,f'A{i}',f'=IF($W{i}=0,"",IF({un},"未入力・一覧外",IF({k}<={NQ},INDEX(設定!$E$6:$E$25,{min(k,20)})&"","{OFFN}")))',f(bold=True),LW)
    put(X,f'C{i}','=$C$5' if tot_ else f'={e}IF($W{i}=3,$C$5-SUM({AC_}),SUMIFS({AC_},{KY},IF({un},"§未",$A{i}))))',f(bold=True),C,fl_,num0)
    put(X,f'D{i}',f'={e}IF($C$26=0,"-",C{i}/$C$26){z_}',f(),C,fl_,'0%')
    put(X,f'F{i}',f'={CT_}' if tot_ else f'={e}IF($W{i}=3,$F$26-SUM({AM_}),SUMIFS({AM_},{KY},IF({un},"§未",$A{i}))))',f(),C,fl_,num0)
    put(X,f'E{i}',f'={e}IF($X$3<2,"-",(C{i}-F{i})/($X$3-1)){z_}',f(),C,fl_,num0)
    put(X,f'G{i}',f'={e}IF($X$3<2,"-",F{i}-E{i}){z_}',f(bold=True),C,fl_,dif)
    if tot_:
        for c in 'CDEFG': X[f'{c}26'].border=BD
    X.row_dimensions[i].height=20
cf(X,f'A{Q0}:G{Q1}',f'AND($W{Q0}=3,N($C{Q0})<0)',RED); X.conditional_formatting.add(f'D{Q0}:D{Q1}',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color='8FB3D9'))
X.conditional_formatting.add(f'A{Q0}:G{Q1}',FormulaRule(formula=[f'$A{Q0}<>""'],border=BD))
note(X,'A50','台帳外＝合計時間から、台帳の業務の分を引いた残りです。赤（マイナス）になったら、サイズの付け方か「1日の工数」が大きすぎます。')
note(X,'K2','=" 赤：確保より"&TEXT(工数計画!$G$2,"0%")&"を超えて多い　黄："&TEXT(工数計画!$G$2,"0%")&"を超えて少ない（目安は「工数計画」で変えられます）"')
note(X,'K3',' 見込み：確保と同じとみなし、「工数計画」で見直した月だけ、その値を使います。')
cat=Reference(X,min_col=ci('W'),min_row=T0,max_row=T1)
def base_(ch,t):
    ch.title=t; ch.height=7.8; ch.width=18.6; ch.roundedCorners=False; ch.x_axis.delete=ch.y_axis.delete=False; ch.title.overlay=False; ch.legend.position='b'; ch.legend.overlay=False
    ch.y_axis.scaling.min=0; ch.y_axis.number_format='#,##0'; ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E4E7EC')); ch.visible_cells_only=False
def ser(ch,c,n,co,dash=None,mark=True,wd_=28000):
    ch.add_data(Reference(X,min_col=ci(c),min_row=T0,max_row=T1)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.smooth=False; z.graphicalProperties.line.solidFill=co; z.graphicalProperties.line.width=wd_
    if dash: z.graphicalProperties.line.dashStyle=dash
    z.marker.symbol='circle' if mark else 'none'
    if mark: z.marker.size=6; z.marker.graphicalProperties=GraphicalProperties(solidFill=co); z.marker.graphicalProperties.line.solidFill=co
ch=BarChart(); ch.type='col'; ch.grouping='stacked'; ch.overlap=100; ch.gapWidth=60
for c,n,co in (('C','実績','1F3A5F'),('D','見込み','B8C1CE')):
    ch.add_data(Reference(X,min_col=ci(c),min_row=T0,max_row=T1)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
    z.dLbls=DataLabelList(); z.dLbls.showVal=True; z.dLbls.numFmt='#,##0;;;'; z.dLbls.position='inBase'; z.dLbls.txPr=ctx(900,'FFFFFF' if c=='C' else '1F2937',True)
    for q in ('showSerName','showCatName','showLegendKey','showPercent'): setattr(z.dLbls,q,False)
ch.set_categories(cat); lc=LineChart(); ser(lc,'B','確保','E08E2B',mark=False); ch+=lc; base_(ch,'月ごとの工数（人時）'); X.add_chart(ch,'K4')
def bars(ch,cols):
    ch.type='col'; ch.grouping='stacked'; ch.overlap=100; ch.gapWidth=60
    for c,n,co in cols:
        ch.add_data(Reference(X,min_col=ci(c),min_row=T0,max_row=T1)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co; z.invertIfNegative=False
    ch.set_categories(cat)
ch=BarChart(); bars(ch,(('Z','実績','1F3A5F'),)); lc=LineChart(); ser(lc,'G','確保','E08E2B',mark=False); ser(lc,'H','実績＋見込み','667085','sysDash'); ch+=lc; base_(ch,'工数の累積（人時）'); X.add_chart(ch,'K15')
ch=BarChart(); bars(ch,(('AA','実績','1F3A5F'),('AB','見込み','B8C1CE'))); base_(ch,'確保との差の累積（人時、＋は使いすぎ）'); ch.y_axis.scaling.min=None; ch.y_axis.number_format='+#,##0;-#,##0;0'; ch.x_axis.tickLblPos='low'; X.add_chart(ch,'K27')
for c,w_ in zip('ABCDEFGHIJ',[13,13,12,12,12,12,13,15,13,3]): X.column_dimensions[c].width=w_
for c in ('W','X','Y','Z','AA','AB','AC'): X.column_dimensions[c].hidden=True
XA.column_dimensions['R'].hidden=True
for w_,h_ in ((X,1),(XA,0),(XP,1)):
    w_.sheet_properties.tabColor='0E7490'; w_.page_setup.orientation='landscape'; w_.page_setup.paperSize=9; w_.page_setup.fitToWidth=1; w_.page_setup.fitToHeight=h_; w_.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
XA.print_title_rows='4:4'; X.print_area='A1:V50'
for k_,w_ in enumerate((X,XA,XP)): wb.move_sheet(w_,offset=wb.index(S)-wb.index(w_))
# ---- 3つの比較（予測・受け入れた業務の見積り・実績）
W=W_=wb.create_sheet('工数比較'); W.sheet_view.showGridLines=False
put(XP,'H2','差がこの割合を超えたら、色で知らせます。',f(color=SL,size=9),PL)
XP.merge_cells('L2:N2'); put(XP,'L2','1日の工数（時間）',f(bold=True),RT); put(XP,'O2',8,f(bold=True),C,INP,'0.0#',1); XP['O2'].protection=U_
dv(XP,'O2',('1日の工数','サイズの日数を人時に直すときに使う'),type='decimal',operator='between',formula1='1',formula2='24',error='1〜24の数字で入力してください。')
# 台帳の計算列：AL=見積り（人時） AM=依頼日〜期限の平日数 AN〜AY=月ごと AZ=締め月までの累計
EM=[L(ci('AP')+k) for k in range(12)]; HOL_='設定!$N$5:$N$44'
SZH=lambda x:f'工数計画!$O$2*IF({x}="SSS",設定!$K$15,IF({x}="SS",設定!$K$16,IF({x}="S",設定!$K$17,IF({x}="L",設定!$K$19,IF({x}="LL",設定!$K$20,設定!$K$18)))))'
# AN=見積り（人時） AO=依頼日〜期限の平日数 AP〜BA=月ごとの見積り BB=締め月までの見積り BC=実際÷見積り BD=締め月までの実際 BE=締め月の実際
for i in range(R0,R1+1):
    T[f'AN{i}']=f'=IF(OR($AC{i}="",$AC{i}="Cancelled",NOT(ISNUMBER($H{i})),NOT(ISNUMBER($V{i}))),0,{SZH(f"$G{i}")})'
    T[f'AO{i}']=f'=IF($AN{i}=0,0,IF($V{i}<$H{i},0,NETWORKDAYS($H{i},$V{i},{HOL_})))'
    for a,p_ in zip(EM,PC):
        s_=f'工数計画!${p_}$4'; e_=f'(EDATE({s_},1)-1)'
        T[f'{a}{i}']=f'=IF($AN{i}=0,0,IF($AO{i}=0,IF(AND($V{i}>={s_},$V{i}<={e_}),$AN{i},0),IF(OR($H{i}>{e_},$V{i}<{s_}),0,$AN{i}*NETWORKDAYS(MAX($H{i},{s_}),MIN($V{i},{e_}),{HOL_})/$AO{i})))'
    T[f'BB{i}']=f'=IF({XN}=0,0,SUM(AP{i}:INDEX(AP{i}:BA{i},MAX(1,{XN}))))'
    T[f'BC{i}']=f'=IF($AN{i}=0,0,IF($T{i}="",1,{SZH(f"$T{i}")}/$AN{i}))'
    T[f'BD{i}']=f'=BB{i}*BC{i}'; T[f'BE{i}']=f'=IF({XN}=0,0,INDEX(AP{i}:BA{i},MAX(1,{XN}))*BC{i})'
for c in ['AN','AO',*EM,'BB','BC','BD','BE']: T.column_dimensions[c].hidden=True
put(W,'A1','工数の比較：予測・見積り・実績（単位：人時）',f(bold=True,size=16,color=NAVY),PL); W.row_dimensions[1].height=30
put(W,'A2',f'=IF({XN}=0,"年度の開始前です。",TEXT(工数予実!$X$2,"yyyy/m")&"までの実績で比べています。締め月は「工数予実」で選びます。")',f(color=SL,size=9),PL)
note(W,'A3','見積り＝業務台帳のサイズを人時に直し、依頼日から期限までの平日に均等に割った値。実績との違いは、「実際のサイズ」（台帳のT列）で見ます。')
for k in range(12):
    i=10+k; act=f'{k+1}<={XN}'
    put(W,f'A{i}',f'=工数計画!{PC[k]}4',f(bold=True),C,GREY,'yyyy/mm',1); put(W,f'B{i}',f'=IF({act},工数予実!B{i},工数予実!D{i})',f(),C,nf=num0,bd=1)
    put(W,f'C{i}',f'=SUM({r(EM[k])})',f(),C,nf=num0,bd=1); put(W,f'D{i}',f'=IF({act},工数予実!C{i}-SUMPRODUCT({r(EM[k])},{r("BC")}),$X$5)',f(color=SL),C,nf=num0,bd=1)
    put(W,f'E{i}',f'=C{i}+D{i}',f(bold=True),C,nf=num0,bd=1); put(W,f'F{i}',f'=IF({act},工数予実!C{i},"")',f(bold=True),C,nf=num0,bd=1)
    put(W,f'G{i}',f'=E{i}-B{i}',f(),C,nf=dif,bd=1); put(W,f'H{i}',f'=IF({act},F{i}-E{i},"")',f(),C,nf=dif,bd=1); W.row_dimensions[i].height=20
    W[f'W{i}']=f'=TEXT(A{i},"m月")'; W[f'Y{i}']=f'=IF({act},1,0)'; W[f'Z{i}']=f'=SUM(B$10:B{i})'; W[f'AA{i}']=f'=SUM(E$10:E{i})'; W[f'AB{i}']=f'=IF({act},SUM(F$10:F{i}),0)'
W['X5']=f'=IF({XN}=0,0,(工数予実!$C$5-SUM({r("BD")}))/{XN})'   # 先の月の台帳外＝締め月までの月平均
for i,t_,cr in ((22,'締め月まで',1),(23,'年間',None)):
    put(W,f'A{i}',t_,f(bold=True),C,GREY,bd=1); W.row_dimensions[i].height=22
    for c in 'BCDEFGH': put(W,f'{c}{i}',f'=SUMIFS({c}10:{c}21,$Y$10:$Y$21,1)' if cr else (f'=SUM({c}10:{c}21)' if c in 'BCDEG' else None),f(bold=True),C,GREY,dif if c in 'GH' else num0,1)
for a,b,t_,v_ in (('A','B','予測（締め月まで）','=B22'),('C','E','受け入れた業務の見積り＋台帳外','=E22'),('F','H','実績','=F22')):
    for q in (5,6):
        W.merge_cells(f'{a}{q}:{b}{q}')
        for z_ in range(ci(a),ci(b)+1): W.cell(q,z_).border=BD
    put(W,a+'5',t_,f(size=9,color='475467'),C,GREY,bd=1); put(W,a+'6',v_,f(bold=True,size=16,color=NAVY),C,GREY,num0,1)
W.row_dimensions[5].height=20; W.row_dimensions[6].height=34; W.row_dimensions[7].height=24
CNTX=f'COUNTIFS({r("T")},"?*",{r("BB")},">0")'
mo=lambda x:f'IF(ROUND({x},0)=0,"同じ",TEXT(ABS({x}),"#,##0")&"人時"&IF({x}>0,"多い","少ない"))'
put(W,'A7',f'=IF({XN}=0,"",IF($C$22=0,"業務台帳に、締め月までの業務がありません。","受け入れた業務の見積りは、予測より"&{mo("$G$22")}&"。"&IF({CNTX}=0,"実際のサイズがまだ入っていないので、見積りの正しさは分かりません。","台帳の業務には、見積りの"&TEXT(($F$22-$D$22)/$C$22,"0.00")&"倍かかった。")))',f(bold=True,size=12,color=NAVY),PL)
put(W,'A8','月ごとの比較',f(bold=True,color=NAVY),PL)
for c,h in zip('ABCDEFGH',['月','予測','見積り\\n（台帳の業務）','台帳外','見積り\\n＋台帳外','実績','受け入れの差\\n（見積り−予測）','見積りの差\\n（実績−見積り）']): head(W,f'{c}9',h.replace('\\n',chr(10)))
W.row_dimensions[9].height=34
def wl(rg,c,a,b): cf(W,rg,f'AND(ISNUMBER({c}),ROUND({a}-{b}*(1+{TH_}),6)>0)',RED); cf(W,rg,f'AND(ISNUMBER({c}),ROUND({a}-{b}*(1-{TH_}),6)<0)',AMB)
wl('G10:G22','$G10','$E10','$B10'); wl('H10:H22','$H10','$F10','$E10'); cf(W,'A10:A21','$A10=工数予実!$X$2',(ORG,'7A3E00'))
# 業務種別ごと
CNT=f'COUNTIFS({r("T")},"?*",{r("BB")},">0")'
put(W,'A25',f'="業務種別ごとの見積りの正しさ（締め月まで。実際のサイズを入れた業務："&{CNT}&"件）"',f(bold=True,color=NAVY),PL); W.merge_cells('A26:B26'); head(W,'A26','業務種別'); W['B26'].border=BD
for c,h in zip('CDEFGH',['業務の件数','見積り','実際\n（サイズから）','差','実際÷見積り','判定']): head(W,f'{c}26',h)
W.row_dimensions[26].height=32; AZ=r('BB')
for i in range(27,49):
    k=i-26; W.merge_cells(f'A{i}:B{i}'); tot_=i==27; k=i-27; e='' if tot_ else f'IF($A{i}="","",'; z_='' if tot_ else ')'; un=f'$W{i}=2'; fl_=GREY if tot_ else None
    if tot_: put(W,'A27','合計',f(bold=True),LW,GREY)
    else:
        W[f'W{i}']=f'=IF({k}<={NQ},1,IF(AND({k}={NQ}+1,COUNTIFS({r("AI")},"§未",{AZ},">0")> 0),2,0))'
        put(W,f'A{i}',f'=IF($W{i}=0,"",IF({un},"未入力・一覧外",INDEX(設定!$E$6:$E$25,{min(k,20)})&""))',f(bold=True),LW)
    key=f'IF({un},"§未",$A{i})'
    put(W,f'C{i}',f'=COUNTIFS({AZ},">0")' if tot_ else f'={e}COUNTIFS({r("AI")},{key},{AZ},">0"))',f(),C,fl_,num0)
    put(W,f'D{i}',f'=SUM({AZ})' if tot_ else f'={e}SUMIFS({AZ},{r("AI")},{key}))',f(),C,fl_,num0)
    put(W,f'E{i}',f'=SUM({r("BD")})' if tot_ else f'={e}SUMIFS({r("BD")},{r("AI")},{key}))',f(bold=True),C,fl_,num0)
    put(W,f'F{i}',f'={e}E{i}-D{i}{z_}',f(),C,fl_,dif); put(W,f'G{i}',f'={e}IF(D{i}=0,"-",E{i}/D{i}){z_}',f(bold=True),C,fl_,'0.00"倍"')
    put(W,f'H{i}',f'={e}IF(D{i}=0,"",IF({CNT}=0,"未確認",IF(C{i}<3,"件数が少ない",IF(ROUND(G{i}-1-{TH_},6)>0,"見積りが小さい",IF(ROUND(G{i}-1+{TH_},6)<0,"見積りが大きい","合っている"))))){z_}',f(bold=True),C,fl_); W.row_dimensions[i].height=20
cf(W,'F27:H48','$H27="見積りが小さい"',RED); cf(W,'F27:H48','$H27="見積りが大きい"',AMB); W.conditional_formatting.add('A27:H48',FormulaRule(formula=['$A27<>""'],border=BD))
for i,t_ in ((2,'受け入れの差　赤：予測より多く受けている　黄：まだ受けられる'),(3,'見積りの差　赤：見積りより多くかかった　黄：見積りより少なく済んだ（色の目安は「工数計画」の±）'),(4,'台帳外＝合計時間から台帳の業務の分を引いた残り。先の月は月平均を使います。先の月の見積りは、今までに登録した業務だけの値です。')): note(W,f'J{i}',t_)
cat=Reference(W,min_col=ci('W'),min_row=10,max_row=21); X_,X=X,W
ch=BarChart(); ch.type='col'; ch.grouping='clustered'; ch.gapWidth=50; ch.overlap=0
for c,n,co in (('E','見積り＋台帳外','6FB5AC'),('F','実績','1F3A5F')):
    ch.add_data(Reference(W,min_col=ci(c),min_row=10,max_row=21)); z=ch.series[-1]; z.tx=SeriesLabel(v=n); z.graphicalProperties.solidFill=co
ch.set_categories(cat); lc=LineChart(); ser(lc,'B','予測','E08E2B',mark=False); ch+=lc; base_(ch,'月ごとの比較（人時）'); ch.height=9.5; ch.width=20; W.add_chart(ch,'J5')
ch=BarChart(); bars(ch,(('AB','実績','1F3A5F'),)); lc=LineChart(); ser(lc,'Z','予測','E08E2B',mark=False); ser(lc,'AA','見積り＋台帳外','3A9D8F','sysDash'); ch+=lc; base_(ch,'累計の比較（人時）'); ch.height=9.5; ch.width=20; W.add_chart(ch,'J19')
X=X_
for c,w_ in zip('ABCDEFGHI',[13,12,14,12,13,12,17,17,3]): W.column_dimensions[c].width=w_
for c in ('W','X','Y','Z','AA','AB'): W.column_dimensions[c].hidden=True
W.sheet_properties.tabColor='0E7490'; W.page_setup.orientation='landscape'; W.page_setup.paperSize=9; W.page_setup.fitToWidth=1; W.page_setup.fitToHeight=1; W.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True); W.print_area='A1:V48'
wb.move_sheet(W,offset=wb.index(XA)-wb.index(W))
# ---- 使い方（引いて使うガイド）
# 列：A=項目 B=内容 C=補足 D=シートへ移動。sec=見出し（目次に載る） row=1行（fl=A列の塗り, fc=A列の文字色）
HT=[]; hr=[7]
def hrow(a,b='',c='',to=None,fl=None,fc=None,big=False):
    i=hr[0]; hr[0]+=1
    put(H,f'A{i}',a,f(bold=True,color=fc or '1F2937'),LW,fl,bd=1); put(H,f'B{i}',b,f(bold=big),LW,bd=1); put(H,f'C{i}',c or None,f(color='475467'),LW,bd=1); put(H,f'D{i}',None,al=C,bd=1)
    if to is not None: put(H,f'D{i}',f'=HYPERLINK("#\'{to.title}\'!A1","{to.title}")',f(color='1D5FBF',underline='single'),C,bd=1)
    wd=lambda t,w:sum(-(-sum(2.35 if ord(ch)>255 else 1.2 for ch in ln)//(w-1)) or 1 for ln in str(t or '').split('\n'))
    H.row_dimensions[i].height=max(24,15*max(wd(a,24),wd(b,56),wd(c,56))+8)
def hsec(t,b,c,d,toc):
    if HT: H.row_dimensions[hr[0]].height=12; hr[0]+=1
    i=hr[0]; hr[0]+=1; HT.append((toc,i))
    for x,v in zip('ABCD',(t,b,c,d)): put(H,f'{x}{i}',v or None,f(bold=True,color='FFFFFF',size=11 if x=='A' else 10),LW if x!='D' else C,NAVY,bd=1)
    H.row_dimensions[i].height=38 if sum(2.35 if ord(ch)>255 else 1.2 for ch in t)*1.15>27 else 28
hsec('1. まずこれだけ','入力する列（業務台帳）','ポイント','開く','1. まずこれだけ')
hrow('業務を受けたら','担当者・業務内容・業務種別・依頼日・完了期日','台帳の左上の「＋ 新規登録」で、次の空行へ移動できる。ステータスは空欄のままでよい（Not Startedになる）',T)
hrow('着手したら','ステータスを「In Progress」にし、次アクションとその期日を書く','次アクションは、次の一手だけを短く書く。この文がそのまま議事録に載る。経緯はメモに書く',T)
hrow('会議の前に','次アクションとその期日を、今の内容に直す','終わった行動が残っていると、会議が確認だけで終わる',T)
hrow('期限を変えるとき','調整後の期限と、遅れ・差戻しの原因','当初の完了期日は書き換えない（FCAが正しく出なくなる）',T)
hrow('見積りと違ったら','実際のサイズ（T列）を選ぶ','終わってみて、見積りのサイズより大きかったか、小さかったときだけ。空欄は見積りどおりとみなす',T)
hrow('資料を残したいとき','関連資料リンク（U列）に、ファイルかフォルダーのURLを入れる','F2を押してから貼り付け、Enterを押すと青いリンクになる。空欄でもよい',T)
hrow('終わったら','完了日と、初回確認（OK／差戻し）','完了日は、依頼者がOKした日。入れると自動でCompletedになる。遅れや差戻しがあれば原因も選ぶ（3つまで。いちばん大きいものを「主な原因」に）',T)
hrow('月末に','その月の時間（人時）を、担当者とプロジェクトコードごとに「工数実績」に入れる','勤怠から写す。まとめ役が全員分を入れてよい。工数を管理しないなら不要',XA)
hrow('中止になったら','ステータスを「Cancelled」にする','行は消さない。集計から自動で外れる',T)
hsec('2. 色の意味','意味','例','','2. 色の意味')
hrow('黄色','必ず入力する','業務台帳：担当者、業務内容、業務種別、依頼日、完了期日。ほかのシート：変更できるセル（議事録は空欄でもよい）',fl=REQ)
hrow('青','状況に応じて入力する','着手したら次アクション、完了したら完了日と初回確認',fl=SIT)
hrow('白','任意。空欄でもよい','優先度は「中」、サイズは「M」として扱う')
hrow('オレンジ','入力もれ。今すぐ入力する','In Progressなのに次アクションが空欄、など',fl=ORG)
hrow('灰色','入力しない（自動）','計算結果。ロックされているので、消える心配はない',fl=GREY)
hrow('タブの色','青＝毎日使う、緑＝月次の管理、オレンジ＝工数の管理、灰色＝準備と説明','メンバーは青のシートだけ使えばよい')
hsec('3. アラートが出たら','意味','やること','開く','3. アラート')
hrow('期限超過','期限を過ぎても終わっていない','終わっていれば完了日を入れる。終わっていなければ、依頼者と相談して調整後の期限を入れる',T,*RED)
hrow('本日期限／期限間近','今日が期限／期限まで残りわずか（日数は設定で変更）','間に合うかを会議で確認する。難しければ、期限を過ぎる前に相談する',V,*AMB)
hrow('次アクション遅れ','次アクションの期日を過ぎている','済んでいれば次の一手に書き換える。止まっていれば、理由と必要な支援を会議で話す',T,*AMB)
hrow('着手遅れ','期限が近いのに、まだNot Started（日数は設定で変更）','今日着手するか、担当者か期限を見直す',T,*AMB)
hrow('次アクション未設定','In Progressなのに、次アクションが空欄','次の一手と期日を書く',T,*AMB)
hrow('〇〇未入力','必要な項目が空欄','オレンジのセルに入力する',T,*PUR)
hrow('原因の重複','同じ原因を2回以上選んでいる','オレンジのセルを消すか、別の原因に変える',T,*PUR)
hrow('完了日が未来','完了日が今日より後になっている','日付を直す。予定日は次アクション期日に書く',T,*PUR)
hrow('一覧にない値','「設定」にない担当者・業務種別や、選択肢にない値が入っている','一覧から選び直すか、「設定」に追加する',S,*PUR)
hsec('4. 知りたいことから探す','見るところ','使い方のコツ','開く','4. シートを探す')
hrow('今日、何を確認すべきか','上の件数と、アラートの付いた業務','期限の早い順に並ぶ。右端の「開く」で台帳のその行へ移動する',V)
hrow('誰に仕事を頼めるか','今後4週間の負荷率（赤は100%超）','赤の人の業務を振り直すか、期限を調整する',M)
hrow('期限がどこで重なるか','棒の重なりと、赤い縦線（今日）から●（期限）までの長さ','担当者順に並べる。棒の始まりは依頼日で、着手日ではない',Z)
hrow('仕事はたまっているか','未完了件数の線と、新規・完了の棒','完了が新規より少ない月が続くと、たまっていく',G)
hrow('目標を達成しているか','OTD・FCA・FTRと目標の線','赤は目標未達。件数が少ない月は、1件で大きく動く',K)
hrow('なぜ遅れるのか','赤い棒（重点の原因）','累積80%までを占める原因。対策は1〜2件に絞る',PA)
hrow('工数は足りているか','確保と実績の差、年度末の見込み','締め月を選ぶ。先の見込みが変わるときは「工数計画」を直す',X)
hrow('誰かが休むと止まる仕事はどれか','「1人だけ」（赤）の業務種別','次に教える人を決める。人の評価や順位づけには使わない',CO)
hrow('どの種類の業務が弱いか','業務種別ごとの進捗とKPI','期間と担当者で切り替えられる',Y)
hrow('議事録がほしい','休んだ人の☑を☐に変え、業務以外の決定事項と相談を書く（なければ空欄でよい）','業務の決定事項は台帳から自動で入る。青いボタンで選び、メール（表）かチャット（文章）に貼り付ける',MI)
hrow('報告資料がほしい','対象月を選び、黄色の欄に記入する','「ファイル」→「印刷」でPDFにする（A4横3ページ）',Q)
hsec('5. Daily会議（30分）','確認すること','時間の目安','見るシート','5. Daily会議')
hrow('目的','業務を止めない。納期遅延を防ぐ','アラートのない業務は読み上げない。長い相談は、関係者だけで会議の後に行う',big=True)
hrow('1. 全体状況の確認','未完了件数・期限超過・期限間近・停滞業務','3分',V)
hrow('2. 要対応業務の確認','遅延リスク・課題・相談事項・支援要否','12分',V)
hrow('3. 新規業務の確認','担当者・優先順位・納期の確認','5分',T)
hrow('4. 本日の重点業務の確認','今日優先して取り組む業務の認識合わせ','5分',V)
hrow('5. 決定事項の確認','次アクション・担当者・期日の明確化','5分。その場で台帳に入力する。その内容が議事録になる',T)
hrow('会議の後に','議事録をメールかチャットで送る','翌日には内容が変わるので、その日のうちに行う',MI)
hsec('6. 月次会議','確認すること','見るところ','見るシート','6. 月次会議')
hrow('目的','チーム全体の生産性・品質・業務プロセスを改善する','',big=True)
hrow('1. 月間実績の確認','新規業務数・完了業務数・未完了業務数','月次報告の1、推移グラフ',Q)
hrow('2. KPIの確認','OTD・FCA・FTRの実績と推移','月次報告の2、月次KPI',Q)
hrow('3. 業務傾向・原因分析','納期遅延・手戻り・業務負荷・属人化','月次報告の3、原因分析、担当者別、担当の偏り、業務種別別',PA)
hrow('4. 振り返り（KPT）','良かったこと・問題点・改善案','月次報告の4に記入',Q)
hrow('5. 翌月の重点改善施策の決定','改善テーマを1〜2件に絞る','月次報告の5に記入',Q)
hrow('6. 翌月の方針共有','重点業務・目標・改善施策の担当と期日','月次報告の6に記入。施策は業務台帳にも登録する',T)
hsec('7. KPIと計算のルール','意味','例・補足','見るシート','7. KPI')
hrow('OTD','調整後の期限までに完了した割合','当初10/23、調整後10/30、完了10/29 → 守れた（○）。調整後が空欄なら当初で判定',K)
hrow('FCA','当初の完了期日までに完了した割合','同じ例では、当初の10/23に遅れた（×）',K)
hrow('FTR','初回確認が「OK」だった割合','差戻しの後にOKになっても「差戻し」のまま（×）',K)
hrow('負荷率','残り作業の日数 ÷ 使える日数','サイズの日数（In Progressは残り50%）を、期限までの平日に均等に割り振って計算する',M)
hrow('対象外の業務','Cancelledは、すべてのKPIから除く','OTDとFCAは、未完了でも期限を過ぎたら×。期限前の業務は数えない',K)
hsec('8. 管理者の作業','手順','注意','開く','8. 管理者')
hrow('最初の準備','「設定」の依頼者・担当者・業務種別・KPI目標を書き換え、使える日数と会社の休日を入れる','左上の「設定チェック」が「問題ありません」になれば完了。KPI目標の90%と、使える日数の3日は仮の値',S)
if SAMPLE: hrow('サンプルの消し方',f'業務台帳のB{R0}〜U{R0+len(SM)-1}を選び、Deleteキーで消す','業務No.は残す。行ごと削除しない',T)
hrow('メンバーの入れ替わり','「設定」の担当者に追加する','外れた人は、未完了の業務を別の人に移してから消す（移す前に消すと「一覧にない値」になる）',S)
hrow('工数の準備','「工数計画」にプロジェクト名・コード・確保工数を、「工数実績」に担当者とプロジェクトコードを入れる','年度の初めに1回だけ。予実には確保の合計だけを使う。工数を管理しないなら空欄でよい',XP)
hrow('年度が替わったら','ファイルの写しを残し、「工数計画」「工数実績」の数字と会社の休日を入れ替える','業務台帳は消さずに続けて使う。詳しい手順はGitHubの「運用手引き」',XP)
hrow('新しい版への移し替え','業務台帳のB〜U列と、「設定」・工数の2シートの黄色のセルを、同じ位置に値だけ貼り付ける','「設定」の基準日は貼り付けない（毎日変わる数式が消えるため）',S)
hrow('v1からの移し替え','v1は原因の列が1つ。B〜P列はそのまま、メモ（Q列）はS列に貼り付ける','Q列とR列（原因2・原因3）は空欄のままでよい',T)
hrow('移し替えた後のリンク','関連資料リンクは、値だけ貼り付けると文字に戻る。使うときにF2→Enterを押すと、リンクに戻る','表示名ではなくURLをそのまま入れておく（表示名にすると、移し替えでURLが消える）',T)
hsec('9. 困ったとき','原因','対処','開く','9. 困ったとき')
hrow('入力できない','自動計算のセルはロックされている','業務台帳のB〜U列と、ほかのシートの黄色のセルに入力する',T)
hrow('並べ替えできない','数式を守るため、並べ替えは使えない','見出しの▼で絞り込む。期限順に見たいときは会議ビューを使う',V)
hrow('会議ビューに業務が出ない','担当者で絞り込んでいるか、完了・中止になっている','左上の担当者を「全員」に戻し、台帳のステータスと完了日を確認する',V)
hrow('議事録に業務が載らない','「要対応だけ」になっているか、完了日が前回の会議日より前か、中止になっている','「未完了すべて」に戻す。会議が空いたときは「前回の会議日」に日付を入れる',MI)
hrow('議事録に前の日の内容が出る','出席、黄色の欄、「前回の会議日」は、自動では元に戻らない','会議のたびに直すか消す。業務の内容は台帳から自動で更新される',MI)
hrow('ほかの人の画面も変わった','同じファイルを同時に開くと、黄色のセルの切り替えは全員に反映される','会議中の切り替えは、画面を映す人だけが行う',V)
hrow('形を変えたい','シートは保護されている（パスワードなし）','「校閲」→「シート保護の解除」。数式を消すと戻せないので、先にコピーを残す')
hrow('行が足りない',f'業務台帳は{R1-R0+1}件まで','900件を超えたら、次の年度替わりに、未完了の業務だけを新しいファイルへ移す（手順はGitHubの「運用手引き」）',T)
put(H,'A1','使い方',f(bold=True,size=16,color=NAVY),PL)
note(H,'B1','毎日入力するのは「業務台帳」だけ。会議ビュー・グラフ・報告は自動で更新されます。')
H['B1'].font=f(bold=True,size=11,color='1F2937')
put(H,'A2','下の青い文字を押すと、その項目へ移動します。',f(color=SL,size=9),PL)
H.row_dimensions[2].height=18
for (t,i),a in zip(HT,[f'{c}{q}' for c in 'ABC' for q in (3,4,5)]):
    put(H,a,f'=HYPERLINK("#\'{H.title}\'!A{i}","{t}")',f(color='1D5FBF',underline='single'),PL)
for q in (3,4,5): H.row_dimensions[q].height=20
H.freeze_panes='A6'
H.column_dimensions['A'].width=28; H.column_dimensions['B'].width=57; H.column_dimensions['C'].width=57; H.column_dimensions['D'].width=18
for w,t,h in((V,'7:7',0),(T,'3:4',0),(M,None,1),(K,None,1),(S,None,1),(H,'1:1',0)):
    w.page_setup.orientation='landscape'; w.page_setup.paperSize=9; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=h; w.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
    if t: w.print_title_rows=t
for w,c in zip([V,T,M,K,S,H],[RED[1],NAVY,'E08E2B',TEAL,'98A2B3','98A2B3']): w.sheet_properties.tabColor=c
U=Protection(locked=False)
for row in T[f'B{R0}:U{R1}']:
    for c in row: c.protection=U
for w,cs in ((V,['C2']),(K,['C2','D2','H2','I2']),(Y,['B2','D2','G2','H2']),(G,['B2','D2','F2']),(PA,['B2','D2','F2','J2']),(CO,['B2']),(MI,['H2','K2','H5','H6','H9',*[f'{x}{i}' for x in 'AC' for i in range(5,5+NM)]])):
    for a in cs: w[a].protection=U
for row in S.iter_rows():
    for c in row:
        if c.fill.fgColor.rgb=='00'+INP: c.protection=U
for w in wb:
    w.protection.sheet=True; w.protection.formatCells=True; w.protection.formatColumns=False; w.protection.formatRows=False; w.protection.autoFilter=False
T.protection.insertHyperlinks=False   # Falseが「許可」。保護したままリンクを入れられるようにする
# Web版Excelは文字の幅が広いので、見出しが切れないよう行の高さを確保する
import math
for w in wb:
    mc={str(m).split(':')[0]:m for m in w.merged_cells.ranges}
    for row in w.iter_rows(min_row=1,max_row=60,max_col=80):
        for c in row:
            if not(isinstance(c.value,str) and not c.value.startswith('=') and c.font.bold and c.alignment.horizontal=='center' and c.alignment.wrap_text): continue
            m=mc.get(c.coordinate)
            if m and m.min_row!=m.max_row: continue
            W=sum(w.column_dimensions[L(x)].width or 8.4 for x in (range(m.min_col,m.max_col+1) if m else [c.column]))-.5
            n=sum(max(1,math.ceil(sum(2.35 if ord(ch)>255 else 1.2 for ch in ln)*c.font.sz/10/W)) for ln in c.value.split(chr(10)))
            h=n*c.font.sz*1.45+4
            if h>(w.row_dimensions[c.row].height or 15)+2.5: w.row_dimensions[c.row].height=h
# シートの並びとタブの色：毎日使う（青）、月次の管理（緑）、工数の管理（オレンジ）、準備・説明（灰色）
GRP=[('2F6FBF',[V,T,MI,Z,M]),('3A9D6B',[Q,K,G,PA,Y,CO]),('E08E2B',[X,W_,XA,XP]),('98A2B3',[S,H])]
wb._sheets=[w for _,g in GRP for w in g]; assert len(wb._sheets)==len(set(wb.sheetnames))==17
for co,g in GRP:
    for w in g: w.sheet_properties.tabColor=co
wb.active=0
wb.save(os.environ['TRACKER_OUT'])
