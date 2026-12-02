import sys, os, pickle, time, gc
sys.path.insert(0,'/tmp')
import pandas as pd, numpy as np, xlsxwriter, datetime as dt
LIGHT=os.environ.get('LIGHT')=='1'
OUT=sys.argv[1]
t0=time.time()
Z=['16-SAO GONCALO','12-MARICA','9-ITABORAI','19-TANGUA','18-SAQUAREMA']
def num(s): return s.str.replace('.','',regex=False).str.replace(',','.',regex=False).astype(float)
H=pd.Timestamp('2026-12-01'); TOL=0.5; GRANDE=5000.0
def serial(ts): return (ts-pd.Timestamp('1899-12-30')).days

# ---------- dados ----------
u=pd.read_pickle('/home/claude/u3.pkl')           # ordem original da planilha do usuário
u['p11']=u['p11'].round(2)
u['saldo']=np.where(u.S.isna(),0,np.maximum(0,u.S-u.p11))
def st(S,T,s):
    if pd.isna(S): return 'SEM FATURA 11/26'
    if S<=TOL: return 'FATURA ZERADA'
    if s<=TOL: return 'QUITADA'
    if T<H: return 'VENCIDA'
    if T==H: return 'VENCE HOJE'
    return 'A VENCER'
u['st']=[st(a,b,c) for a,b,c in zip(u.S,u['T'],u.saldo)]
u['dias']=np.where(u.st=='VENCIDA',(H-u['T']).dt.days.fillna(0),0).astype(int)
def faixa(d): return '-' if d==0 else ('1 a 7 dias' if d<=7 else ('8 a 15 dias' if d<=15 else ('16 a 30 dias' if d<=30 else 'Mais de 30 dias')))
u['faixa']=u.dias.map(faixa)
NP='Pagou em out e NÃO pagou em nov'
u['prio']=np.where(u.st!='VENCIDA','-',np.where(u.concl==NP,'1-ALTA','2-MÉDIA'))
N=len(u); LAST=N+1
FXL=['0. Sem saldo vencido','1. Até R$ 100','2. De R$ 100 a R$ 500','3. De R$ 500 a R$ 1.000','4. De R$ 1.000 a R$ 5.000','5. De R$ 5.000 a R$ 20.000','6. Acima de R$ 20.000']
CK0='Compatível'; CK1='SDC menor que o saldo 11/26 (conferir)'; CK2='Sem saldo no SDC (conferir pagamento em 01/12)'
u['sdv']=u.sd.fillna(0.0)
def fxf(v): return FXL[0] if v<=0 else FXL[1] if v<=100 else FXL[2] if v<=500 else FXL[3] if v<=1000 else FXL[4] if v<=5000 else FXL[5] if v<=20000 else FXL[6]
u['fxl']=u.sdv.map(fxf)
u['ck']=np.where(u.st!='VENCIDA','-',np.where(u.sdv<=0,CK2,np.where(u.sdv<u.saldo-TOL,CK1,CK0)))
u['xrow']=np.arange(N)+2
u['aux']=np.where(u.st=='VENCIDA',u.saldo+u.xrow/1e9,0.0)
rows=pickle.load(open('/home/claude/user_acomp.pkl','rb')); hdr=rows[0][:23]; rows=rows[1:]
assert len(rows)==N
print('dados ok',time.time()-t0,flush=True)

wb=xlsxwriter.Workbook(OUT,{'constant_memory':True,'nan_inf_to_errors':True})
F='Arial'
def fm(**k): d={'font_name':F,'font_size':10}; d.update(k); return wb.add_format(d)
f_txt=fm(); f_int=fm(num_format='0'); f_num=fm(num_format='#,##0.00'); f_dt=fm(num_format='dd/mm/yyyy'); f_dtt=fm(num_format='dd/mm/yyyy hh:mm'); f_cnt=fm(num_format='#,##0')
def hf(c): return fm(bold=True,font_color='#FFFFFF',bg_color=c,border=1,text_wrap=True,align='center',valign='vcenter')
f_hdr=hf('#1F4E78'); f_hdr2=hf('#7F6000'); f_hdrF=hf('#1D6F6F'); f_hdrS=hf('#7B2C2C'); f_hdrX=hf('#595959'); f_hdrC=hf('#0B6E6E')
f_aux=fm(num_format='0.000000000',font_color='#808080')
ws_d=wb.add_worksheet('Dashboard'); ws_c=wb.add_worksheet('Lista de Cobrança'); ws_a=wb.add_worksheet('Acompanhamento')
if not LIGHT:
    ws_o=wb.add_worksheet('Base Out (Fechado)'); ws_n=wb.add_worksheet('Base Nov (até 30.11)'); ws_s=wb.add_worksheet('Base SDC (vencido)')

# nomes (parâmetros na Dashboard)
wb.define_name('p_Hoje','=Dashboard!$C$98'); wb.define_name('p_CorteNov','=Dashboard!$C$99'); wb.define_name('p_CorteOut','=Dashboard!$C$100')
wb.define_name('p_Tol','=Dashboard!$C$101'); wb.define_name('p_Grande','=Dashboard!$C$102')

# ---------- Acompanhamento ----------
heads=list(hdr)+['AVALIAÇÃO','Val. pago ref. 11/26 até 30.11 (R$)','Saldo 11/26 em aberto (R$)','Dias de atraso (vs hoje)','Faixa de atraso','Prioridade de cobrança','Situação da ligação','Categoria','Saldo total vencido SDC (R$)','Contas vencidas SDC (qtd)','Multa SDC (R$)','Juros SDC (R$)','Faixa de saldo vencido (cluster)','Conferência SDC × fatura 11/26','Aux: ranking saldo vencido']
widths=[44,12,38,20,15,11,15,15,11,11,14,14,15,11,11,15,10,12,15,14,44,70,18,16,15,11,15,14,16,22,17,13,12,12,27,42,15]
for j,w in enumerate(widths): ws_a.set_column(j,j,w)
for j,h in enumerate(heads):
    ws_a.write(0,j,h, f_hdr if j<12 else f_hdr2 if j<16 else f_hdrF if j in (18,19,23) else f_hdrS if 22<=j<=27 else f_hdrX if j in (28,29,36) else f_hdrC if j>=30 else f_hdr)
ws_a.set_row(0,48); ws_a.freeze_panes(1,3)
M1='Adiantou referência: NF Mensal paga em out com venc. a partir de 01/11/26'
M2='Adiantou parcela/avulsa: paga em out com venc. a partir de 01/11/26'
M3='Pagou NF Mensal com venc. em out e não pagou em nov (próxima referência em aberto)'
M4='Pagou NF Mensal em atraso (venc. anterior a out/26) e não pagou em nov'
M5='Pagou somente parcela/avulsa em out e não pagou em nov'
C1='Pagou em out e nov'; C2='Pagou em out, sem pgto em nov - EM DIA (adiantou)'; C3=NP
wn=ws_a.write_number; ww=ws_a.write_string; wd=ws_a.write_datetime; wf=ws_a.write_formula
def pyd(x): return x.to_pydatetime() if hasattr(x,'to_pydatetime') else x
vals_u=u
for i in range(N):
    r=rows[i]; x=u.iloc[i]; rr=i+1; xl=rr+1
    wf(rr,0,f'=B{xl}&"|"&C{xl}',f_txt,f'{r[1]}|{r[2]}')
    wn(rr,1,r[1],f_int); ww(rr,2,r[2],f_txt); ww(rr,3,r[3],f_txt); wn(rr,4,r[4],f_num); wn(rr,5,r[5],f_int); wn(rr,6,r[6],f_num)
    wf(rr,7,f'=E{xl}-G{xl}',f_num,r[4]-r[6])
    ww(rr,8,r[8],f_txt); ww(rr,9,r[9],f_txt)
    if r[10] is not None: wd(rr,10,r[10],f_dt)
    if r[11] is not None: wd(rr,11,r[11],f_dt)
    wn(rr,12,r[12],f_num); wn(rr,13,r[13],f_int)
    if r[14] is not None: ww(rr,14,r[14],f_txt)
    wn(rr,15,r[15],f_int)
    wf(rr,16,f'=IF(M{xl}>0,"Sim","Não")',f_txt,x.pagou_nov)
    wf(rr,17,f'=IF(Q{xl}="Sim","-",IF(OR(AND(K{xl}<>"",K{xl}>=p_CorteNov),AND(K{xl}="",L{xl}<>"",L{xl}>=p_CorteNov)),"Sim","Não"))',f_txt,x.adiant)
    if r[18] is not None: wn(rr,18,r[18],f_num)
    if r[19] is not None and not pd.isna(r[19]): wd(rr,19,pyd(r[19]),f_dt)
    wf(rr,20,f'=IF(Q{xl}="Sim","{C1}",IF(R{xl}="Sim","{C2}","{C3}"))',f_txt,x.concl)
    wf(rr,21,f'=IF(Q{xl}="Sim","-",IF(R{xl}="Sim",IF(K{xl}<>"","{M1}","{M2}"),IF(K{xl}<>"",IF(K{xl}>=p_CorteOut,"{M3}","{M4}"),"{M5}")))',f_txt,x.mot)
    wf(rr,22,f'=IF(S{xl}="","SEM FATURA 11/26",IF(S{xl}<=p_Tol,"FATURA ZERADA",IF(Y{xl}<=p_Tol,"QUITADA",IF(T{xl}<p_Hoje,"VENCIDA",IF(T{xl}=p_Hoje,"VENCE HOJE","A VENCER")))))',f_txt,x.st)
    wn(rr,23,x.p11,f_num)
    wf(rr,24,f'=IF(S{xl}="",0,MAX(0,S{xl}-X{xl}))',f_num,float(x.saldo))
    wf(rr,25,f'=IF(W{xl}="VENCIDA",p_Hoje-T{xl},0)',f_int,int(x.dias))
    wf(rr,26,f'=IF(Z{xl}=0,"-",IF(Z{xl}<=7,"1 a 7 dias",IF(Z{xl}<=15,"8 a 15 dias",IF(Z{xl}<=30,"16 a 30 dias","Mais de 30 dias"))))',f_txt,x.faixa)
    wf(rr,27,f'=IF(W{xl}<>"VENCIDA","-",IF(U{xl}="{NP}","1-ALTA","2-MÉDIA"))',f_txt,x.prio)
    if isinstance(x['Situacao Ligacao'],str): ww(rr,28,x['Situacao Ligacao'],f_txt)
    if isinstance(x['Categoria'],str): ww(rr,29,x['Categoria'],f_txt)
    if x.sdv>0: wn(rr,30,round(float(x.sd),2),f_num); wn(rr,31,int(x.nc),f_int)
    if pd.notna(x.mu): wn(rr,32,round(float(x.mu),4),f_num); wn(rr,33,round(float(x.ju),4),f_num)
    wf(rr,34,f'=IF(N(AE{xl})<=0,"{FXL[0]}",IF(AE{xl}<=100,"{FXL[1]}",IF(AE{xl}<=500,"{FXL[2]}",IF(AE{xl}<=1000,"{FXL[3]}",IF(AE{xl}<=5000,"{FXL[4]}",IF(AE{xl}<=20000,"{FXL[5]}","{FXL[6]}"))))))',f_txt,x.fxl)
    wf(rr,35,f'=IF(W{xl}="VENCIDA",IF(N(AE{xl})<=0,"{CK2}",IF(AE{xl}<Y{xl}-p_Tol,"{CK1}","{CK0}")),"-")',f_txt,x.ck)
    wf(rr,36,f'=IF(W{xl}="VENCIDA",Y{xl}+ROW()/1000000000,0)',f_aux,float(x.aux))
ws_a.autofilter(0,0,N,36)
ws_a.conditional_format(1,35,N,35,{'type':'text','criteria':'begins with','value':'Sem saldo','format':wb.add_format({'bg_color':'#FFE699','font_color':'#7F6000'})})
ws_a.conditional_format(1,22,N,22,{'type':'cell','criteria':'==','value':'"VENCIDA"','format':wb.add_format({'bg_color':'#F8CBAD','font_color':'#9C0006','bold':True})})
ws_a.conditional_format(1,22,N,22,{'type':'cell','criteria':'==','value':'"VENCE HOJE"','format':wb.add_format({'bg_color':'#FFE699','font_color':'#7F6000'})})
ws_a.conditional_format(1,22,N,22,{'type':'cell','criteria':'==','value':'"QUITADA"','format':wb.add_format({'bg_color':'#C6E0B4','font_color':'#375623'})})
ws_a.conditional_format(1,27,N,27,{'type':'cell','criteria':'==','value':'"1-ALTA"','format':wb.add_format({'font_color':'#9C0006','bold':True})})
print('acomp ok',time.time()-t0,flush=True)
A=lambda c: f"Acompanhamento!${c}$2:${c}${LAST}"

# ---------- Lista de Cobrança ----------
v=u[u.st=='VENCIDA'].copy().sort_values(['prio','saldo'],ascending=[True,False])
def acao(s,sl,ent,ck=''):
    if ck==CK2: return 'Conferir pagamento (sem saldo no SDC)'
    if s>=GRANDE: return 'Contato direto (grande cliente)'
    if sl!='A-Ativa': return 'Negociar débito (ligação cortada / corte pedido)'
    if str(ent)[:2]=='50' or str(ent)[:4]=='00-7': return 'Conferir entrega da fatura antes de cobrar'
    return 'Aviso de cobrança (SMS / carta)'
ws_c.set_column(0,0,10); ws_c.set_column(1,1,12); ws_c.set_column(2,2,40); ws_c.set_column(3,3,18); ws_c.set_column(4,4,18); ws_c.set_column(5,5,22); ws_c.set_column(6,6,52)
ws_c.set_column(7,8,22); ws_c.set_column(9,9,32); ws_c.set_column(10,12,14); ws_c.set_column(13,15,13); ws_c.set_column(16,16,42); ws_c.set_column(17,17,18); ws_c.set_column(18,18,22); ws_c.set_column(19,19,40)
f_t=fm(bold=True,font_size=13)
ws_c.write(0,0,'Lista de cobrança – clientes com fatura 11/26 VENCIDA (posição em 01/12/2026)',f_t)
ws_c.write(1,0,'Foto da lista em 01/12/2026 (pagamentos até 30/11). Dias de atraso e faixa recalculam com a data de hoje. Para a lista sempre atualizada, filtre Acompanhamento > AVALIAÇÃO = VENCIDA. Colunas V:X são de preenchimento da equipe.',fm(italic=True,font_color='#595959'))
ch=['Prioridade','Nº Ligação','Cliente','Zona','Categoria','Bairro','Endereço','Situação da ligação','Situação da entrega','Perfil Out → Nov','VL_FAT 11/26 (R$)','Pago ref. 11/26 (R$)','Saldo em aberto (R$)','Vencimento','Dias de atraso (vs hoje)','Faixa de atraso','Saldo total vencido SDC (R$)','Contas vencidas SDC (qtd)','Faixa de saldo vencido (cluster)','Conferência SDC × fatura 11/26','Ação sugerida (regra editável)','Responsável','Status da cobrança','Observações']
for j,h in enumerate(ch): ws_c.write(3,j,h,f_hdrC if 16<=j<=19 else (f_hdr if (j<16 or j==20) else f_hdr2))
ws_c.set_row(3,48); ws_c.freeze_panes(4,3)
for _c,_w in ((16,16),(17,13),(18,27),(19,42),(20,44),(21,18),(22,22),(23,40)): ws_c.set_column(_c,_c,_w)
f_in=fm(bg_color='#FFFFE0')
for k,(_,x) in enumerate(v.iterrows()):
    rr=4+k; xl=rr+1
    wsc=ws_c.write_string; wn_=ws_c.write_number
    wsc(rr,0,x.prio,f_txt); wn_(rr,1,int(x.lig),f_int); wsc(rr,2,x['c2'],f_txt)
    wsc(rr,3,x['c3'],f_txt)
    for j,col in ((4,'Categoria'),(5,'Nome do Bairro'),(6,'Endereco Ligacao'),(7,'Situacao Ligacao'),(8,'Situacao Lancamento')):
        if isinstance(x[col],str): wsc(rr,j,x[col],f_txt)
    wsc(rr,9,x.concl,f_txt)
    wn_(rr,10,float(x.S),f_num); wn_(rr,11,float(x.p11),f_num); wn_(rr,12,float(x.saldo),f_num); ws_c.write_datetime(rr,13,pyd(x['T']),f_dt)
    ws_c.write_formula(rr,14,f'=MAX(0,p_Hoje-N{xl})',f_int,int(x.dias))
    ws_c.write_formula(rr,15,f'=IF(O{xl}=0,"-",IF(O{xl}<=7,"1 a 7 dias",IF(O{xl}<=15,"8 a 15 dias",IF(O{xl}<=30,"16 a 30 dias","Mais de 30 dias"))))',f_txt,x.faixa)
    if x.sdv>0: wn_(rr,16,round(float(x.sd),2),f_num); wn_(rr,17,int(x.nc),f_int)
    wsc(rr,18,x.fxl,f_txt); wsc(rr,19,x.ck,f_txt)
    ws_c.write_formula(rr,20,f'=IF(T{xl}="{CK2}","Conferir pagamento (sem saldo no SDC)",IF(M{xl}>=p_Grande,"Contato direto (grande cliente)",IF(H{xl}<>"A-Ativa","Negociar débito (ligação cortada / corte pedido)",IF(OR(LEFT(I{xl},2)="50",LEFT(I{xl},4)="00-7"),"Conferir entrega da fatura antes de cobrar","Aviso de cobrança (SMS / carta)"))))',f_txt,acao(x.saldo,x['Situacao Ligacao'],x['Situacao Lancamento'],x.ck))
    for j in (21,22,23): ws_c.write_blank(rr,j,None,f_in)
NV=len(v); LC=4+NV
ws_c.autofilter(3,0,LC-1,23)
ws_c.data_validation(4,22,LC-1,22,{'validate':'list','source':['A contatar','Contatado','Promessa de pagamento','Em negociação','Pago','Sem contato']})
ws_c.conditional_format(4,0,LC-1,0,{'type':'cell','criteria':'==','value':'"1-ALTA"','format':wb.add_format({'font_color':'#9C0006','bold':True})})
print('cobr ok',NV,time.time()-t0,flush=True)

# ---------- Dashboard ----------
d=ws_d
d.hide_gridlines(2)
d.set_column(0,0,4); d.set_column(1,1,46); d.set_column(2,6,16); d.set_column(7,7,3); d.set_column(8,13,15); d.set_column(14,14,3); d.set_column(15,15,10)
NAVY='#1F4E78'
f_title=fm(bold=True,font_size=16,font_color=NAVY); f_sub=fm(font_color='#595959'); f_subd=fm(num_format='dd/mm/yyyy',bold=True,align='left')
f_sec=fm(bold=True,font_size=11,font_color='#FFFFFF',bg_color=NAVY)
f_th=fm(bold=True,bg_color='#D9E1F2',border=1,text_wrap=True,align='center',valign='vcenter')
f_tl=fm(border=1); f_tn=fm(border=1,num_format='#,##0'); f_tp=fm(border=1,num_format='0.0%'); f_tm=fm(border=1,num_format='#,##0.00')
f_tot_l=fm(bold=True,border=1,bg_color='#F2F2F2'); f_tot_n=fm(bold=True,border=1,bg_color='#F2F2F2',num_format='#,##0'); f_tot_p=fm(bold=True,border=1,bg_color='#F2F2F2',num_format='0.0%'); f_tot_m=fm(bold=True,border=1,bg_color='#F2F2F2',num_format='#,##0.00')
f_lbl=fm(bold=True,border=1,bg_color='#F2F2F2')
def tile(c1,c2,label,val,vfmt,sub,valc,subc,color):
    d.merge_range(3,c1,3,c2,label,fm(bold=True,font_size=9,font_color='#595959',bg_color='#F2F2F2',align='center',top=2,top_color=color))
    d.merge_range(4,c1,4,c2,'',fm(bold=True,font_size=18,font_color=color,bg_color='#F2F2F2',align='center',num_format=vfmt))
    d.write_formula(4,c1,val,fm(bold=True,font_size=18,font_color=color,bg_color='#F2F2F2',align='center',num_format=vfmt),valc)
    d.merge_range(5,c1,5,c2,'',fm(font_size=9,font_color='#595959',bg_color='#F2F2F2',align='center',num_format='#,##0.0%'))
    d.write_formula(5,c1,sub,fm(font_size=9,font_color='#595959',bg_color='#F2F2F2',align='center',num_format=subc[0]),subc[1])
d.set_row(0,26); d.set_row(4,30)
d.write(0,1,'Acompanhamento de arrecadação – clientes que pagaram em outubro × fatura 11/26',f_title)
d.write(1,1,'Data de referência (hoje – atualiza sozinha):',f_sub); d.write_formula(1,2,'=p_Hoje',f_subd,serial(H))
d.write(1,3,'Pagamentos considerados até 30/11/2026 · Zonas: São Gonçalo, Maricá, Itaboraí, Tanguá, Saquarema',f_sub)

# agregados python
S=u
tot=N; fat=S.S.sum(); saldoV=S.loc[S.st=='VENCIDA','saldo'].sum(); nV=(S.st=='VENCIDA').sum()
nA=(S.prio=='1-ALTA').sum(); sA=S.loc[S.prio=='1-ALTA','saldo'].sum(); nH=(S.st=='VENCE HOJE').sum(); sH=S.loc[S.st=='VENCE HOJE','saldo'].sum()
# tiles (agora que C16 etc. existem)
tile(1,2,'CLIENTES NA BASE (PAGARAM EM OUTUBRO)','=C16','#,##0','=E16',tot,('"Faturado 11/26: R$ "#,##0',float(fat)),NAVY)
tile(3,4,'CONTAS VENCIDAS (CLIENTES)','=C10','#,##0','=D10',int(nV),('0.0%" da base"',nV/tot),'#C0392B')
tile(5,6,'SALDO VENCIDO (R$)','=G10','#,##0','=IF(E16=0,0,G10/E16)',float(saldoV),('0.0%" do faturado 11/26"',saldoV/fat),'#C0392B')
tile(8,9,'PRIORIDADE ALTA (PARARAM DE PAGAR)','=COUNTIF('+A("AB")+',"1-ALTA")','#,##0','=SUMIF('+A("AB")+',"1-ALTA",'+A("Y")+')',int(nA),('"Saldo: R$ "#,##0',float(sA)),'#C0392B')
tile(10,11,'VENCEM HOJE (CLIENTES)','=C11','#,##0','=G11',int(nH),('"Saldo: R$ "#,##0',float(sH)),'#B7791F')
tile(12,13,'QUITADOS 11/26 (CLIENTES)','=C13','#,##0','=D13',int((S.st=='QUITADA').sum()),('0.0%" da base"',(S.st=='QUITADA').sum()/tot),'#2E7D32')

# tabela A (linhas 10-16) ; total na linha 16
STS=['VENCIDA','VENCE HOJE','A VENCER','QUITADA','FATURA ZERADA','SEM FATURA 11/26']
d.merge_range(7,1,7,6,'1. Situação da fatura 11/26 em relação a hoje',f_sec)
for j,h in enumerate(['Situação','Clientes','% clientes','Fatura 11/26 (R$)','Pago ref. 11/26 até 30.11 (R$)','Saldo em aberto (R$)']): d.write(8,1+j,h,f_th)
d.set_row(8,30)
for k,s in enumerate(STS):
    r=9+k; xl=r+1; g=S[S.st==s]
    d.write(r,1,s,f_tl)
    d.write_formula(r,2,f'=COUNTIF({A("W")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=IF($C$16=0,0,C{xl}/$C$16)',f_tp,len(g)/tot)
    d.write_formula(r,4,f'=SUMIF({A("W")},B{xl},{A("S")})',f_tm,float(g.S.sum()))
    d.write_formula(r,5,f'=SUMIF({A("W")},B{xl},{A("X")})',f_tm,float(g.p11.sum()))
    d.write_formula(r,6,f'=SUMIF({A("W")},B{xl},{A("Y")})',f_tm,float(g.saldo.sum()))
d.write(15,1,'Total',f_tot_l); d.write_formula(15,2,'=SUM(C10:C15)',f_tot_n,tot); d.write_formula(15,3,'=SUM(D10:D15)',f_tot_p,1.0)
d.write_formula(15,4,'=SUM(E10:E15)',f_tot_m,float(fat)); d.write_formula(15,5,'=SUM(F10:F15)',f_tot_m,float(S.p11.sum())); d.write_formula(15,6,'=SUM(G10:G15)',f_tot_m,float(S.saldo.sum()))

# tabela B faixas (linhas 20-24)
FX=['1 a 7 dias','8 a 15 dias','16 a 30 dias','Mais de 30 dias']
d.merge_range(17,1,17,6,'2. Contas vencidas por faixa de atraso',f_sec)
for j,h in enumerate(['Faixa de atraso','Clientes','% clientes','Saldo vencido (R$)','% do saldo']): d.write(18,1+j,h,f_th)
for k,s in enumerate(FX):
    r=19+k; xl=r+1; g=S[S.faixa==s]
    d.write(r,1,s,f_tl); d.write_formula(r,2,f'=COUNTIF({A("AA")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=IF($C$24=0,0,C{xl}/$C$24)',f_tp,len(g)/nV)
    d.write_formula(r,4,f'=SUMIF({A("AA")},B{xl},{A("Y")})',f_tm,float(g.saldo.sum()))
    d.write_formula(r,5,f'=IF($E$24=0,0,E{xl}/$E$24)',f_tp,float(g.saldo.sum()/saldoV))
d.write(23,1,'Total vencido',f_tot_l); d.write_formula(23,2,'=SUM(C20:C23)',f_tot_n,int(nV)); d.write_formula(23,3,'=SUM(D20:D23)',f_tot_p,1.0); d.write_formula(23,4,'=SUM(E20:E23)',f_tot_m,float(saldoV)); d.write_formula(23,5,'=SUM(F20:F23)',f_tot_p,1.0)

# tabela C perfil (linhas 28-31)
d.merge_range(25,1,25,6,'3. Contas vencidas por perfil de pagamento (outubro → novembro)',f_sec)
for j,h in enumerate(['Perfil','Clientes','% clientes','Saldo vencido (R$)','% do saldo']): d.write(26,1+j,h,f_th)
for k,s in enumerate([C3,C1,C2]):
    r=27+k; xl=r+1; g=S[(S.st=='VENCIDA')&(S.concl==s)]
    d.write(r,1,s,f_tl); d.write_formula(r,2,f'=COUNTIFS({A("W")},"VENCIDA",{A("U")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=IF($C$31=0,0,C{xl}/$C$31)',f_tp,len(g)/nV)
    d.write_formula(r,4,f'=SUMIFS({A("Y")},{A("W")},"VENCIDA",{A("U")},B{xl})',f_tm,float(g.saldo.sum()))
    d.write_formula(r,5,f'=IF($E$31=0,0,E{xl}/$E$31)',f_tp,float(g.saldo.sum()/saldoV))
d.write(30,1,'Total vencido',f_tot_l); d.write_formula(30,2,'=SUM(C28:C30)',f_tot_n,int(nV)); d.write_formula(30,3,'=SUM(D28:D30)',f_tot_p,1.0); d.write_formula(30,4,'=SUM(E28:E30)',f_tot_m,float(saldoV)); d.write_formula(30,5,'=SUM(F28:F30)',f_tot_p,1.0)

# tabela D zona (linhas 35-40)
d.merge_range(32,1,32,6,'4. Contas vencidas por zona',f_sec)
for j,h in enumerate(['Zona','Clientes vencidos','% clientes','Saldo vencido (R$)','% do saldo']): d.write(33,1+j,h,f_th)
for k,s in enumerate(Z):
    r=34+k; xl=r+1; g=S[(S.st=='VENCIDA')&(S.c3==s)]
    d.write(r,1,s,f_tl); d.write_formula(r,2,f'=COUNTIFS({A("W")},"VENCIDA",{A("D")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=IF($C$40=0,0,C{xl}/$C$40)',f_tp,len(g)/nV)
    d.write_formula(r,4,f'=SUMIFS({A("Y")},{A("W")},"VENCIDA",{A("D")},B{xl})',f_tm,float(g.saldo.sum()))
    d.write_formula(r,5,f'=IF($E$40=0,0,E{xl}/$E$40)',f_tp,float(g.saldo.sum()/saldoV))
d.write(39,1,'Total vencido',f_tot_l); d.write_formula(39,2,'=SUM(C35:C39)',f_tot_n,int(nV)); d.write_formula(39,3,'=SUM(D35:D39)',f_tot_p,1.0); d.write_formula(39,4,'=SUM(E35:E39)',f_tot_m,float(saldoV)); d.write_formula(39,5,'=SUM(F35:F39)',f_tot_p,1.0)

# gráficos (direita)
def style(ch,title):
    ch.set_title({'name':title,'name_font':{'name':F,'size':11,'bold':True},'overlay':False}); ch.set_legend({'none':True}); ch.set_chartarea({'border':{'none':True}}); ch.set_style(2)
    ch.set_x_axis({'num_font':{'name':F,'size':9},'line':{'color':'#BFBFBF'},'delete':False}); ch.set_y_axis({'num_font':{'name':F,'size':9},'major_gridlines':{'visible':True,'line':{'color':'#E5E5E5'}},'line':{'none':True},'delete':False})
    ch.set_size({'width':620,'height':300}); 
c1=wb.add_chart({'type':'column'}); c1.set_chartarea({'border':{'none':True}})
cols=['#C0392B','#E0A030','#7A9CC6','#4C9A5B','#BFBFBF','#BFBFBF']
c1.add_series({'name':'Clientes','categories':'=Dashboard!$B$10:$B$15','values':'=Dashboard!$C$10:$C$15','points':[{'fill':{'color':c}} for c in cols],'gap':60,'data_labels':{'value':True,'num_format':'#,##0','font':{'name':F,'size':9}}})
style(c1,'Clientes por situação da fatura 11/26'); c1.set_y_axis({'num_format':'#,##0','num_font':{'name':F,'size':9},'major_gridlines':{'visible':True,'line':{'color':'#E5E5E5'}},'line':{'none':True},'delete':False}); c1.roundedCorners=False if hasattr(c1,'roundedCorners') else None
d.insert_chart(8,8,c1,{'x_offset':5,'y_offset':0})
c2=wb.add_chart({'type':'column'})
c2.add_series({'name':'Saldo vencido (R$)','categories':'=Dashboard!$B$20:$B$23','values':'=Dashboard!$E$20:$E$23','fill':{'color':'#C0392B'},'gap':60,'data_labels':{'value':True,'num_format':'#,##0','font':{'name':F,'size':9}}})
style(c2,'Saldo vencido por faixa de atraso (R$)'); c2.set_y_axis({'num_format':'#,##0','num_font':{'name':F,'size':9},'major_gridlines':{'visible':True,'line':{'color':'#E5E5E5'}},'line':{'none':True},'delete':False})
d.insert_chart(24,8,c2,{'x_offset':5,'y_offset':10})

# Top 15
d.merge_range(41,1,41,13,'5. Top 15 clientes a cobrar (maior saldo vencido)',f_sec)
th=['Cliente','Nº Ligação','Zona','Venc. fat. 11/26','Dias de atraso','Saldo vencido (R$)',None,'Prioridade','Perfil (Out → Nov)',None,None,'Situação da ligação','Categoria']
d.write(42,0,'#',f_th)
for j,h in enumerate(th):
    if h: d.write(42,1+j,h,f_th)
d.merge_range(42,9,42,11,'Perfil (Out → Nov)',f_th)
d.write(42,15,'aux: linha',fm(font_color='#808080',font_size=8))
top=u[u.st=='VENCIDA'].sort_values('aux',ascending=False).head(15)
f_pt=fm(border=1,font_size=9)
for k in range(15):
    r=43+k; xl=r+1; x=top.iloc[k]; pos=int(x.xrow-1)  # posição relativa no intervalo (1-based)
    d.write_number(r,0,k+1,fm(align='center'))
    d.write_formula(r,15,f'=IF(LARGE({A("AK")},$A{xl})<=0,"",MATCH(LARGE({A("AK")},$A{xl}),{A("AK")},0))',fm(font_color='#808080',font_size=8),pos)
    def ix(col): return f'=IF($P{xl}="","",INDEX({A(col)},$P{xl}))'
    d.write_formula(r,1,ix('C'),f_tl,x['c2']); d.write_formula(r,2,ix('B'),fm(border=1,num_format='0'),int(x.lig)); d.write_formula(r,3,ix('D'),f_tl,x['c3'])
    d.write_formula(r,4,ix('T'),fm(border=1,num_format='dd/mm/yyyy'),serial(x['T'])); d.write_formula(r,5,ix('Z'),f_tn,int(x.dias)); d.write_formula(r,6,ix('Y'),f_tm,float(x.saldo))
    d.write_formula(r,8,ix('AB'),f_tl,x.prio)
    d.merge_range(r,9,r,11,'',f_pt); d.write_formula(r,9,ix('U'),f_pt,x.concl)
    d.write_formula(r,12,ix('AC'),f_tl,x['Situacao Ligacao']); d.write_formula(r,13,ix('AD'),f_tl,x['Categoria'])
d.write(58,1,'Lista completa e acionável: aba "Lista de Cobrança".',fm(italic=True,font_color='#595959'))

# tabela resumo Out x Nov (linhas 62-70)
d.merge_range(59,1,59,6,'6. Resumo Out × Nov – todos os clientes que pagaram em outubro (por motivo)',f_sec)
for j,h in enumerate(['Conclusão / Motivo','Clientes','% clientes','Val. Out (R$)']): d.write(60,1+j,h,f_th)
def rowsum(r,label,col,key,g):
    xl=r+1
    d.write(r,1,label,f_tl); d.write_formula(r,2,f'=COUNTIF({A(col)},B{xl})',f_tn,len(g)); d.write_formula(r,3,f'=IF($C$70=0,0,C{xl}/$C$70)',f_tp,len(g)/tot)
    d.write_formula(r,4,f'=SUMIF({A(col)},B{xl},{A("E")})',f_tm,float(g['c4'].astype(float).sum()))
rowsum(61,C1,'U',C1,S[S.concl==C1])
d.write(62,1,'Pagou em out e NÃO pagou em nov – EM DIA (adiantou):',f_lbl); d.write_blank(62,2,None,f_lbl); d.write_blank(62,3,None,f_lbl); d.write_blank(62,4,None,f_lbl)
rowsum(63,M1,'V',M1,S[S.mot==M1]); rowsum(64,M2,'V',M2,S[S.mot==M2])
d.write(65,1,'Pagou em out e NÃO pagou em nov – A ACOMPANHAR:',f_lbl); d.write_blank(65,2,None,f_lbl); d.write_blank(65,3,None,f_lbl); d.write_blank(65,4,None,f_lbl)
rowsum(66,M3,'V',M3,S[S.mot==M3]); rowsum(67,M4,'V',M4,S[S.mot==M4]); rowsum(68,M5,'V',M5,S[S.mot==M5])
d.write(69,1,'Total clientes que pagaram em outubro',f_tot_l); d.write_formula(69,2,'=C62+C64+C65+C67+C68+C69',f_tot_n,tot); d.write_formula(69,3,'=D62+D64+D65+D67+D68+D69',f_tot_p,1.0)
d.write_formula(69,4,'=E62+E64+E65+E67+E68+E69',f_tot_m,float(S['c4'].astype(float).sum()))


# ---------- seção 7: SDC ----------
S['sdv']=S.sdv
d.merge_range(71,1,71,6,'7. Saldo total vencido (SDC) – todas as contas vencidas dos clientes que pagaram em outubro',f_sec)
d.write(72,1,'Indicador',f_th); d.write(72,2,'Valor',f_th)
nS=int((S.sdv>0).sum())
d.write(73,1,'Clientes com saldo vencido (SDC)',f_tl); d.write_formula(73,2,f'=COUNTIF({A("AE")},">0")',f_tn,nS)
d.write(74,1,'% da base',f_tl); d.write_formula(74,2,'=IF($C$16=0,0,C74/$C$16)',f_tp,nS/tot)
d.write(75,1,'Saldo total vencido (R$)',f_tl); d.write_formula(75,2,f'=SUM({A("AE")})',f_tm,float(S.sdv.sum()))
d.write(76,1,'Contas vencidas em aberto (qtd)',f_tl); d.write_formula(76,2,f'=SUM({A("AF")})',f_tn,float(S.nc.fillna(0).sum()))
d.write(77,1,'Com saldo vencido e fatura 11/26 não vencida (dívida anterior)',f_tl); d.write_formula(77,2,f'=COUNTIFS({A("AE")},">0",{A("W")},"<>VENCIDA")',f_tn,int(((S.sdv>0)&(S.st!='VENCIDA')).sum()))
for j,h in enumerate(['Faixa de saldo vencido (cluster)','Clientes','% clientes','Saldo total vencido (R$)','Contas vencidas (qtd)','Com fatura 11/26 vencida (clientes)']): d.write(79,1+j,h,f_th)
d.set_row(79,42)
for k,fl in enumerate(FXL):
    r=80+k; xl=r+1; g=S[S.fxl==fl]
    d.write(r,1,fl,f_tl); d.write_formula(r,2,f'=COUNTIF({A("AI")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=IF($C$88=0,0,C{xl}/$C$88)',f_tp,len(g)/tot)
    d.write_formula(r,4,f'=SUMIF({A("AI")},B{xl},{A("AE")})',f_tm,float(g.sdv.sum()))
    d.write_formula(r,5,f'=SUMIF({A("AI")},B{xl},{A("AF")})',f_tn,float(g.nc.fillna(0).sum()))
    d.write_formula(r,6,f'=COUNTIFS({A("AI")},B{xl},{A("W")},"VENCIDA")',f_tn,int((g.st=='VENCIDA').sum()))
d.write(87,1,'Total',f_tot_l); d.write_formula(87,2,'=SUM(C81:C87)',f_tot_n,tot); d.write_formula(87,3,'=SUM(D81:D87)',f_tot_p,1.0)
d.write_formula(87,4,'=SUM(E81:E87)',f_tot_m,float(S.sdv.sum())); d.write_formula(87,5,'=SUM(F81:F87)',f_tot_n,float(S.nc.fillna(0).sum())); d.write_formula(87,6,'=SUM(G81:G87)',f_tot_n,int((S.st=='VENCIDA').sum()))
for j,h in enumerate(['Conferência SDC × fatura 11/26 (clientes com fatura 11/26 vencida)','Clientes','Saldo 11/26 (R$)','Saldo SDC (R$)']): d.write(89,1+j,h,f_th)
d.set_row(89,42)
for k,ckx in enumerate([CK0,CK1,CK2]):
    r=90+k; xl=r+1; g=S[S.ck==ckx]
    d.write(r,1,ckx,f_tl); d.write_formula(r,2,f'=COUNTIF({A("AJ")},B{xl})',f_tn,len(g))
    d.write_formula(r,3,f'=SUMIF({A("AJ")},B{xl},{A("Y")})',f_tm,float(g.saldo.sum())); d.write_formula(r,4,f'=SUMIF({A("AJ")},B{xl},{A("AE")})',f_tm,float(g.sdv.sum()))
d.write(93,1,'Total',f_tot_l); d.write_formula(93,2,'=SUM(C91:C93)',f_tot_n,int((S.st=='VENCIDA').sum())); d.write_formula(93,3,'=SUM(D91:D93)',f_tot_m,float(S.loc[S.st=='VENCIDA','saldo'].sum())); d.write_formula(93,4,'=SUM(E91:E93)',f_tot_m,float(S.loc[S.st=='VENCIDA','sdv'].sum()))
c3=wb.add_chart({'type':'column'})
c3.add_series({'name':'Saldo total vencido (R$)','categories':'=Dashboard!$B$82:$B$87','values':'=Dashboard!$E$82:$E$87','fill':{'color':'#1D4E89'},'gap':60,'data_labels':{'value':True,'num_format':'#,##0','font':{'name':F,'size':9}}})
style(c3,'Saldo total vencido por faixa (R$)'); c3.set_y_axis({'num_format':'#,##0','num_font':{'name':F,'size':9},'major_gridlines':{'visible':True,'line':{'color':'#E5E5E5'}},'line':{'none':True},'delete':False})
c3.set_x_axis({'num_font':{'name':F,'size':8},'line':{'color':'#BFBFBF'},'delete':False})
d.insert_chart(71,8,c3,{'x_offset':5,'y_offset':0})

# parâmetros
d.merge_range(96,1,96,6,'Parâmetros (editáveis – células azuis)',f_sec)
f_pin=fm(font_color='#0000FF',bg_color='#FFFF99',num_format='dd/mm/yyyy',border=1); f_pinn=fm(font_color='#0000FF',bg_color='#FFFF99',num_format='#,##0.00',border=1)
d.write(97,1,'Data de hoje (=HOJE(); pode digitar uma data para simular)',f_tl); d.write_formula(97,2,'=TODAY()',f_pin,serial(H))
d.write(98,1,'Início de novembro/26 (corte p/ considerar adiantamento)',f_tl); d.write_formula(98,2,'=DATE(2026,11,1)',f_pin,serial(pd.Timestamp('2026-11-01')))
d.write(99,1,'Início de outubro/26',f_tl); d.write_formula(99,2,'=DATE(2026,10,1)',f_pin,serial(pd.Timestamp('2026-10-01')))
d.write(100,1,'Tolerância de saldo (R$) – abaixo disso a fatura é considerada quitada',f_tl); d.write_number(100,2,TOL,f_pinn)
d.write(101,1,'Saldo a partir do qual o cliente é "grande cliente" (R$)',f_tl); d.write_number(101,2,GRANDE,f_pinn)

notes=['Premissas e metodologia',
'1) Zonas analisadas: 16-SAO GONCALO, 12-MARICA, 9-ITABORAI, 19-TANGUA, 18-SAQUAREMA. Mês de pagamento = Data Crédito (out/26 = base fechada; nov/26 = base até 30.11.26).',
'2) Pagamento válido: Quitada / Quitada a Maior / Quitada a Menor com Val. Autenticado > 0. Duplicado, em Duplicidade, Conta Cancelada e Estornado não contam.',
'3) VL_FAT 11/26 = soma de "Valor Parcela" de todas as rubricas da ligação na Fatura de ciclo 11/2026; vencimento = Data de Vencimento da fatura (conferido contra a sua coluna: 0 divergências).',
'4) Pago ref. 11/26 = soma do Val. Autenticado válido, de qualquer tipo de fatura, com referência (Mês/Ano) 11/2026 na base de novembro. Saldo = VL_FAT − pago (mínimo 0).',
'5) AVALIAÇÃO: VENCIDA = saldo acima da tolerância e vencimento anterior a hoje; VENCE HOJE; A VENCER; QUITADA; FATURA ZERADA (VL_FAT ≤ tolerância); SEM FATURA 11/26 (ligação ausente na fatura).',
'6) Prioridade: 1-ALTA = vencida e sem pagamento em novembro (e sem adiantamento); 2-MÉDIA = demais vencidas. "Grande cliente" e demais ações são sugestões e podem ser editadas.',
'7) Limites: pagamentos a partir de 01/12 não estão na base (podem existir clientes que já pagaram); só há fatura do ciclo 11/26, então débitos de referências anteriores não são medidos; a Lista de Cobrança é uma foto de 01/12/2026.',
'8) Faturas com situação "50-EMITIDO - RETIDA" ou "00-7 NÃO ENTREGUE" podem não ter chegado ao cliente: a ação sugerida é conferir a entrega antes de cobrar.',
'9) SDC (planilha SDC_26.12.01_vencido): saldo vencido de todas as contas por ligação em 01/12/2026. "Saldo total" é usado como veio (multa e juros aparecem à parte, sem somar). Contas vencidas = Contas_por_cliente. Ligações não encontradas no SDC (3) contam como sem saldo.',
'10) Cluster de saldo vencido: 0 sem saldo; 1 até R$ 100; 2 de R$ 100 a 500; 3 de R$ 500 a 1.000; 4 de R$ 1.000 a 5.000; 5 de R$ 5.000 a 20.000; 6 acima de R$ 20.000 (limite superior incluído na faixa).',
'11) Conferência SDC × fatura 11/26 (só clientes com fatura 11/26 vencida): "Sem saldo no SDC" indica possível pagamento em 01/12, depois do corte da base de pagamentos; "SDC menor" indica pagamento parcial depois do corte. Conferir antes de cobrar.',
'12) O SDC considera vencidas as faturas com vencimento até 01/12/2026 (9.097 clientes com fatura 11/26 "vence hoje" aparecem com saldo). A aba Base SDC traz só as ligações desta análise.']
PB_N=104
for k,t in enumerate(notes): d.write(PB_N+k,1,t,fm(bold=True) if k==0 else f_sub)
d.set_landscape(); d.fit_to_pages(1,0)
d.activate()
if not LIGHT:
    cols_b=['Nº Ligação','Nº Nota','Mês','Ano','Valor Pago','Vencimento','Data Pagto.','Data Atualiz.','Data Crédito','Val. Autenticado','Utilização (Sub. Categ.)','Zona (Localidade)','Classificação','Nº Contrato','Cliente','Tipo Fatura','Situação Pagto','Banco','Tipo Pagamento']
    def raw_sheet(ws,df):
        for j,w in enumerate([12,9,6,6,12,12,12,16,12,14,26,24,14,12,40,22,22,26,28,45]): ws.set_column(j,j,w)
        for j,c in enumerate(cols_b): ws.write(0,j,c,f_hdr)
        ws.write(0,19,'Chave (Nº Ligação | Cliente)',f_hdr2); ws.set_row(0,30); ws.freeze_panes(1,0)
        lig=df['Nº Ligação'].astype(np.int64).tolist(); nota=df['Nº Nota'].astype(np.int64).tolist(); mes=df['Mês'].astype(int).tolist(); ano=df['Ano'].astype(int).tolist()
        vp=num(df['Valor Pago']).tolist(); va=num(df['Val. Autenticado']).tolist()
        def dts(s,fmt):
            x=pd.to_datetime(s,format=fmt,errors='coerce'); return [None if pd.isna(q) else q.to_pydatetime() for q in x]
        venc=dts(df['Vencimento'],'%d/%m/%Y'); pag=dts(df['Data Pagto.'],'%d/%m/%Y'); atu=dts(df['Data Atualiz.'],'%d/%m/%Y %H:%M'); cred=dts(df['Data Crédito'],'%d/%m/%Y')
        util=df['Utilização (Sub. Categ.)'].tolist(); zona=df['Zona (Localidade)'].tolist(); clas=df['Classificação'].fillna('').tolist(); ctr=df['Nº Contrato'].tolist(); cli=df['Cliente'].tolist()
        tf=df['Tipo Fatura'].tolist(); sit=df['Situação Pagto'].tolist(); bco=df['Banco'].tolist(); tp=df['Tipo Pagamento'].tolist()
        wn=ws.write_number; ww=ws.write_string; wd=ws.write_datetime
        for i in range(len(df)):
            r=i+1
            wn(r,0,lig[i],f_int); wn(r,1,nota[i],f_int); wn(r,2,mes[i],f_int); wn(r,3,ano[i],f_int); wn(r,4,vp[i],f_num)
            if venc[i]: wd(r,5,venc[i],f_dt)
            if pag[i]: wd(r,6,pag[i],f_dt)
            if atu[i]: wd(r,7,atu[i],f_dtt)
            if cred[i]: wd(r,8,cred[i],f_dt)
            wn(r,9,va[i],f_num); ww(r,10,util[i],f_txt); ww(r,11,zona[i],f_txt)
            if clas[i]: ww(r,12,clas[i],f_txt)
            try: wn(r,13,int(ctr[i]),f_int)
            except: ww(r,13,ctr[i],f_txt)
            ww(r,14,cli[i],f_txt); ww(r,15,tf[i],f_txt); ww(r,16,sit[i],f_txt); ww(r,17,bco[i],f_txt); ww(r,18,tp[i],f_txt)
            ws.write_formula(r,19,f'=A{r+1}&"|"&O{r+1}',f_txt,f'{lig[i]}|{cli[i]}')
        ws.autofilter(0,0,len(df),19)
    for ws,fn in ((ws_o,'Acomp__de_Arrecadação_R1_-_Fechado_outubro.csv'),(ws_n,'Acomp__de_Arrecadação_R1_30_11.csv')):
        df=pd.read_csv('/mnt/user-data/uploads/'+fn,sep=';',encoding='latin-1',dtype=str); df=df[df['Zona (Localidade)'].isin(Z)]
        raw_sheet(ws,df); del df; gc.collect(); print(fn,'ok',time.time()-t0,flush=True)
if not LIGHT:
    sb=pd.read_pickle('/home/claude/sdc_base.pkl')
    for j,(h,w) in enumerate([('NUM_LIGACAO',14),('DistinctCountNUM_LIGACAO',14),('Contas_por_cliente',14),('SumVALOR_MULTA',16),('SumVALOR_JUROS',16),('Saldo_total',16)]): ws_s.write(0,j,h,f_hdr); ws_s.set_column(j,j,w)
    ws_s.set_row(0,32); ws_s.freeze_panes(1,0)
    for i,r in enumerate(sb.itertuples(index=False),start=1):
        ws_s.write_number(i,0,int(r[0]),f_int); ws_s.write_number(i,1,int(r[1]),f_int)
        if pd.notna(r[2]): ws_s.write_number(i,2,float(r[2]),f_int)
        if pd.notna(r[3]): ws_s.write_number(i,3,float(r[3]),f_num)
        if pd.notna(r[4]): ws_s.write_number(i,4,float(r[4]),f_num)
        if pd.notna(r[5]): ws_s.write_number(i,5,float(r[5]),f_num)
    ws_s.autofilter(0,0,len(sb),5)
wb.close(); print('DONE',time.time()-t0,flush=True)
