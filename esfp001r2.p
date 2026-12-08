{include/i-prgvrs.i esfp001r2 1.00.00.001}
{utp\ut-glob.i}
{prghur\esp\esfp001tt.i}

def input param p-dat-ini as date no-undo.
def input param p-dat-fim as date no-undo.
def input param table for tt-absent-resum.

def var h-acomp     as widget-handle    no-undo.
def var i-linha     as integer          no-undo.
def var d-hrs-tot   as dec              no-undo.

def var chexcelapplication  as office.iface.excel.ExcelWrapper  no-undo.
def var chworkbook          as office.iface.excel.Workbook      no-undo.
def var chworksheet         as office.iface.excel.WorkSheet     no-undo.
def var cell                as office.iface.excel.WorkSheet     no-undo.

&IF defined(OFFICE_WRAPPERS) &THEN &UNDEFINE OFFICE_WRAPPERS &ENDIF  
{office/office.i Excel chExcelApplication}

run utp/ut-acomp.p persistent set h-acomp.
run pi-inicializar in h-acomp (input 'Relatorio Absenteismo Resumido...').    
assign 	//chexcelapplication:visible = false 
		chworkbook                 = chexcelapplication:workbooks:ADD()
		chworksheet                = chexcelapplication:sheets:Item(1).    
		chWorkSheet:range('A1'):VALUE = 'Relatorio ABSENTEISMO RESUMIDO do periodo ' + string(p-dat-ini,'99/99/9999') + ' ate ' + string(p-dat-fim,'99/99/9999').
		chWorkSheet:range('A1:AC1'):MergeCells = TRUE.
		chWorkSheet:Range('A2'):value = 'Estabelecimento'.
		chWorkSheet:Range('B2'):value = 'Matricula'.
		chWorkSheet:Range('C2'):value = 'Tipo Mao de Obra'.
		chWorkSheet:Range('D2'):value = 'Nome'.
		chWorkSheet:Range('E2'):value = 'Regime de Trabalho'.
		chWorkSheet:Range('F2'):value = 'Centro Custo'.
		chWorkSheet:Range('G2'):value = 'Centro Custo-Descricao'.
		chWorkSheet:Range('H2'):value = 'Plano de Lotacao'.
		chWorkSheet:Range('I2'):value = 'Cargo Basico'.
		chWorkSheet:Range('J2'):value = 'Endereco'.
		chWorkSheet:Range('K2'):value = 'Bairro'.
		chWorkSheet:Range('L2'):value = 'Cidade'.
		chWorkSheet:Range('M2'):value = 'Data Admissao'.
		chWorkSheet:Range('N2'):value = 'Data Desligamento'.
		chWorkSheet:Range('O2'):value = 'Qti Ausencia Planejada'.
		chWorkSheet:Range('P2'):value = 'Total Hrs Ausencia Plan. Dec.'.
		chWorkSheet:Range('Q2'):value = 'Total Hrs Ausencia Plan. Hora'.
		chWorkSheet:Range('R2'):value = 'Qti Absenteismo'.
		chWorkSheet:Range('S2'):value = 'Total Hrs Absenteismo Dec.'.
		chWorkSheet:Range('T2'):value = 'Total Hrs Absenteismo Hora'.   
		chWorkSheet:Range('U2'):value = 'Carga Horaria Prev. Dec.'.
		chWorkSheet:Range('V2'):value = 'Carga Horaria Prev. Hora'.     
		chWorkSheet:Range('W2'):value = 'Total Hrs Absenteismo+Ausencia Dec.'.
		chWorkSheet:Range('X2'):value = 'Total Hrs Absenteismo+Ausencia Hora'.        
		chWorkSheet:Range('Y2'):value = 'Horas Extras Dec.'.
		chWorkSheet:Range('Z2'):value = 'Horas Extras Hora'.              
		chWorkSheet:Range('AA2'):value = 'Total Horas Trab. Dec.'.
		chWorkSheet:Range('AB2'):value = 'Total Horas Trab. Hora'.
		chWorkSheet:Range('AC2'):value = 'Custo Absenteismo'.
		chWorkSheet:range('A2:AC2'):FONT:Bold = TRUE.
		chWorkSheet:range('O:O'):NumberFormat = '#00'.  
		chWorkSheet:range('P:P'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('Q:Q'):NumberFormat = '@'.  
		chWorkSheet:range('R:R'):NumberFormat = '#00'.  
		chWorkSheet:range('S:S'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('T:T'):NumberFormat = '@'.  
		chWorkSheet:range('U:U'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('V:V'):NumberFormat = '@'.  
		chWorkSheet:range('W:W'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('X:X'):NumberFormat = '@'.  
		chWorkSheet:range('Y:Y'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('Z:Z'):NumberFormat = '@'.  
		chWorkSheet:range('AA:AA'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('AB:AB'):NumberFormat = '@'.  
		chWorkSheet:range('AC:AC'):NumberFormat = '##.##0,00'.  

assign i-linha = 3.
for each tt-absent-resum,
   first funcionario of tt-absent-resum no-lock,
   first rh_ccusto of funcionario no-lock,
   first cargo_basic of funcionario no-lock,
   first rh_pessoa_fisic of funcionario no-lock:

    run pi-acompanhar in h-acomp (input v_cdn_empres_usuar + '\' + tt-absent-resum.cdn_estab + '\' +  string(tt-absent-resum.cdn_funcionario)).

    chWorkSheet:Range('A' + string(i-linha)):value = tt-absent-resum.cdn_estab.
    chWorkSheet:Range('B' + string(i-linha)):value = string(tt-absent-resum.cdn_funcionario).     
    chWorkSheet:Range('C' + string(i-linha)):value = tt-absent-resum.cod_tip_mdo.         
    chWorkSheet:Range('D' + string(i-linha)):value = tt-absent-resum.nom_pessoa_fisic.    
    chWorkSheet:Range('E' + string(i-linha)):value = tt-absent-resum.tip_reg_trabalho.    
    chWorkSheet:Range('F' + string(i-linha)):value = tt-absent-resum.cod_rh_ccusto. 
    chWorkSheet:Range('G' + string(i-linha)):value = rh_ccusto.des_rh_ccusto.
    chWorkSheet:Range('H' + string(i-linha)):value = tt-absent-resum.cod_unid_lotac.      
    chWorkSheet:Range('I' + string(i-linha)):value = string(string(tt-absent-resum.cdn_cargo_basic) + '-' + cargo_basic.des_cargo_basic).
    chWorkSheet:Range('J' + string(i-linha)):value = string(rh_pessoa_fisic.nom_ender_rh + ', ' + substr(rh_pessoa_fisic.cod_livre_1,66,08)).
    chWorkSheet:Range('K' + string(i-linha)):value = rh_pessoa_fisic.nom_bairro_rh.
    chWorkSheet:Range('L' + string(i-linha)):value = rh_pessoa_fisic.nom_cidad_rh.
    chWorkSheet:Range('M' + string(i-linha)):value = string(tt-absent-resum.dat_admis_func,'99/99/9999').      
    chWorkSheet:Range('N' + string(i-linha)):value = if tt-absent-resum.dat_desligto_func <> ? then string(tt-absent-resum.dat_desligto_func,'99/99/9999') else ''.
    chWorkSheet:Range('O' + string(i-linha)):value = string(tt-absent-resum.qti_ausen_planej).    
    chWorkSheet:Range('P' + string(i-linha)):value = string(tt-absent-resum.qtd_hrs_ausen_planej).
    chWorkSheet:Range('Q' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_ausen_planej,0))) + ':' + string((tt-absent-resum.qtd_hrs_ausen_planej - int(trunc(tt-absent-resum.qtd_hrs_ausen_planej,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('R' + string(i-linha)):value = string(tt-absent-resum.qti_ausen_absent).    
    chWorkSheet:Range('S' + string(i-linha)):value = string(tt-absent-resum.qtd_hrs_ausen_absent).
    chWorkSheet:Range('T' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_ausen_absent,0))) + ':' + string((tt-absent-resum.qtd_hrs_ausen_absent - int(trunc(tt-absent-resum.qtd_hrs_ausen_absent,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('U' + string(i-linha)):value = string(tt-absent-resum.qtd_hrs_trab_prev).
    chWorkSheet:Range('V' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_trab_prev,0))) + ':' + string((tt-absent-resum.qtd_hrs_trab_prev - int(trunc(tt-absent-resum.qtd_hrs_trab_prev,0))) * 60,'99'). //formato hh:mm
    assign d-hrs-tot = tt-absent-resum.qtd_hrs_ausen_planej + tt-absent-resum.qtd_hrs_ausen_absent.
    chWorkSheet:Range('W' + string(i-linha)):value = string(d-hrs-tot).      
    chWorkSheet:Range('X' + string(i-linha)):value = string(int(trunc(d-hrs-tot,0))) + ':' + string((d-hrs-tot - int(trunc(d-hrs-tot,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('Y' + string(i-linha)):value = string(tt-absent-resum.qtd_hrs_extras).   
    //chWorkSheet:Range('Z' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_extras,0)),'z99') + ':' + string((tt-absent-resum.qtd_hrs_extras - int(trunc(tt-absent-resum.qtd_hrs_extras,0))) * 60,'99'). //formato hh:mm	
    chWorkSheet:Range('Z' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_extras,0))) + ':' + string((tt-absent-resum.qtd_hrs_extras - int(trunc(tt-absent-resum.qtd_hrs_extras,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('AA' + string(i-linha)):value = string(tt-absent-resum.qtd_hrs_realiz).      
    //chWorkSheet:Range('AB' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_realiz,0)),'z99') + ':' + string((tt-absent-resum.qtd_hrs_realiz - int(trunc(tt-absent-resum.qtd_hrs_realiz,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('AB' + string(i-linha)):value = string(int(trunc(tt-absent-resum.qtd_hrs_realiz,0))) + ':' + string((tt-absent-resum.qtd_hrs_realiz - int(trunc(tt-absent-resum.qtd_hrs_realiz,0))) * 60,'99'). //formato hh:mm
	chWorkSheet:Range('AC' + string(i-linha)):value = string(tt-absent-resum.val_custo_absent).
    assign i-linha = i-linha + 1.
end.

chWorkSheet:COLUMNS('A:AC'):EntireColumn:AutoFit().           
chWorkSheet:Columns('A:AC'):HorizontalAlignment = 1.         

//assign chWorkBook:Saved = True.
ASSIGN chexcelapplication:VISIBLE  = TRUE.  

delete object chworksheet. 
delete object chworkbook. 
delete object chexcelapplication. 

run pi-finalizar in h-acomp.

return 'ok'.



