{include/i-prgvrs.i esfp001r3 1.00.00.001}
{utp\ut-glob.i}
{prghur\esp\esfp001tt.i}

def input param p-dat-ini as date no-undo.
def input param p-dat-fim as date no-undo.
def input param table for tt-absent-det.

def var h-acomp as widget-handle    no-undo.
def var i-linha as integer          no-undo.

def var chexcelapplication  as office.iface.excel.ExcelWrapper  no-undo.
def var chworkbook          as office.iface.excel.Workbook      no-undo.
def var chworksheet         as office.iface.excel.WorkSheet     no-undo.
def var cell                as office.iface.excel.WorkSheet     no-undo.

&IF defined(OFFICE_WRAPPERS) &THEN &UNDEFINE OFFICE_WRAPPERS &ENDIF  
{office/office.i Excel chExcelApplication}

run utp\ut-acomp.p persistent set h-acomp.
run pi-inicializar in h-acomp (input 'Relatorio Absenteismo Detalhado...').        
assign 	chexcelapplication:visible = false 
		chworkbook                 		= chexcelapplication:workbooks:ADD()
		chworksheet                		= chexcelapplication:sheets:Item(1).    
		chWorkSheet:range('A1'):VALUE 	= 'Relatorio ABSENTEISMO DETALHADO do periodo ' + string(p-dat-ini,'99/99/9999') + ' ate ' + string(p-dat-fim,'99/99/9999').
		chWorkSheet:range('A1:Z1'):MergeCells = TRUE.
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
		chWorkSheet:Range('O2'):value = 'Tipo Ausencia'.
		chWorkSheet:Range('P2'):value = 'Sit Afast'.
		chWorkSheet:Range('Q2'):value = 'Descricao'.
		chWorkSheet:Range('R2'):value = 'Motivo da Ausencia - CID'.
		chWorkSheet:Range('S2'):value = 'Descricao CID'.
		chWorkSheet:Range('T2'):value = 'Data Inicio'.
		chWorkSheet:Range('U2'):value = 'Data Termino'.
		chWorkSheet:Range('V2'):value = 'Horas Absenteismo Decimal'. 	//Horas Absenteismo'.      
		chWorkSheet:Range('W2'):value = 'Horas Absenteismo Hora'. 		//Horas Absenteismo'.               
		chWorkSheet:Range('X2'):value = 'Carga Hora Realizada Decimal'. //Carga Horaria Realizada'.
		chWorkSheet:Range('Y2'):value = 'Carga Hora Realizada Hora'. 	//Carga Horaria Realizada'.               
		chWorkSheet:Range('Z2'):value = 'Custo Absenteismo'.      
		chWorkSheet:range('A2:Z2'):FONT:Bold = TRUE.
		chWorkSheet:range('M:N'):NumberFormat = '99/99/9999'.
		chWorkSheet:range('T:U'):NumberFormat = '99/99/9999'.
		chWorkSheet:range('V:V'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('W:W'):NumberFormat = '@'.  
		chWorkSheet:range('X:X'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('Y:Y'):NumberFormat = '@'.  
		chWorkSheet:range('Z:Z'):NumberFormat = '##.##0,00'.  

assign i-linha = 3.
for each tt-absent-det,
   first funcionario of tt-absent-det no-lock,
   first rh_ccusto of funcionario no-lock,
   first cargo_basic of funcionario no-lock,
   first rh_pessoa_fisic of funcionario no-lock:

    run pi-acompanhar in h-acomp (input v_cdn_empres_usuar + '\' + tt-absent-det.cdn_estab + '\' +  string(tt-absent-det.cdn_funcionario)).

    chWorkSheet:Range('A' + string(i-linha)):value = tt-absent-det.cdn_estab.        
    chWorkSheet:Range('B' + string(i-linha)):value = STRING(tt-absent-det.cdn_funcionario).  
    chWorkSheet:Range('C' + string(i-linha)):value = tt-absent-det.cod_tip_mdo.      
    chWorkSheet:Range('D' + string(i-linha)):value = tt-absent-det.nom_pessoa_fisic. 
    chWorkSheet:Range('E' + string(i-linha)):value = tt-absent-det.tip_reg_trabalho. 
    chWorkSheet:Range('F' + string(i-linha)):value = tt-absent-det.cod_rh_ccusto.    
    chWorkSheet:Range('G' + string(i-linha)):value = rh_ccusto.des_rh_ccusto.
    chWorkSheet:Range('H' + string(i-linha)):value = tt-absent-det.cod_unid_lotac.   
    chWorkSheet:Range('I' + string(i-linha)):value = string(string(tt-absent-det.cdn_cargo_basic) + '-' + cargo_basic.des_cargo_basic).
    chWorkSheet:Range('J' + string(i-linha)):value = string(rh_pessoa_fisic.nom_ender_rh + ', ' + substr(rh_pessoa_fisic.cod_livre_1,66,08)).
    chWorkSheet:Range('K' + string(i-linha)):value = rh_pessoa_fisic.nom_bairro_rh.
    chWorkSheet:Range('L' + string(i-linha)):value = rh_pessoa_fisic.nom_cidad_rh.
    chWorkSheet:Range('M' + string(i-linha)):value = STRING(tt-absent-det.dat_admis_func,'99/99/9999').   
    chWorkSheet:Range('N' + string(i-linha)):value = if tt-absent-det.dat_desligto_func <> ? then string(tt-absent-det.dat_desligto_func,'99/99/9999') else ''.
    chWorkSheet:Range('O' + string(i-linha)):value = tt-absent-det.desc_tip_ausenc.  
    chWorkSheet:Range('P' + string(i-linha)):value = string(tt-absent-det.cdn_sit_afast).
    chWorkSheet:Range('Q' + string(i-linha)):value = tt-absent-det.des_sit_afast.
    chWorkSheet:Range('R' + string(i-linha)):value = tt-absent-det.cod_cid.          
    chWorkSheet:Range('S' + string(i-linha)):value = tt-absent-det.desc_cid.   
    chWorkSheet:Range('T' + string(i-linha)):value = string(tt-absent-det.dat_inic_sit_afast,'99/99/9999'). 
    chWorkSheet:Range('U' + string(i-linha)):value = string(tt-absent-det.dat_term_sit_afast,'99/99/9999'). 
    chWorkSheet:Range('V' + string(i-linha)):value = string(tt-absent-det.qtd_hrs_absent).                                                       
    //chWorkSheet:Range('W' + string(i-linha)):value = string(int(trunc(tt-absent-det.qtd_hrs_absent,0)),'z99') + ':' + string((tt-absent-det.qtd_hrs_absent - int(trunc(tt-absent-det.qtd_hrs_absent,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('W' + string(i-linha)):value = string(int(trunc(tt-absent-det.qtd_hrs_absent,0))) + ':' + string((tt-absent-det.qtd_hrs_absent - trunc(tt-absent-det.qtd_hrs_absent,0)) * 60,'99'). //formato hh:mm
	chWorkSheet:Range('X' + string(i-linha)):value = string(tt-absent-det.qtd_hrs_realiz).  
    //chWorkSheet:Range('Y' + string(i-linha)):value = string(int(trunc(tt-absent-det.qtd_hrs_realiz,0)),'z9999') + ':' + string((tt-absent-det.qtd_hrs_realiz - int(trunc(tt-absent-det.qtd_hrs_realiz,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('Y' + string(i-linha)):value = string(integer(trunc(tt-absent-det.qtd_hrs_realiz,0))) + ':' + string((tt-absent-det.qtd_hrs_realiz - trunc(tt-absent-det.qtd_hrs_realiz,0)) * 60,'99').
	chWorkSheet:Range('Z' + string(i-linha)):value = string(tt-absent-det.val_custo_absent).
    assign i-linha = i-linha + 1.
end.

chWorkSheet:COLUMNS('A:Z'):EntireColumn:AutoFit().        
chWorkSheet:Columns('A:Z'):HorizontalAlignment = 1.         

//assign chWorkBook:Saved = True.
ASSIGN chexcelapplication:VISIBLE  = TRUE.  

delete object chworksheet. 
delete object chworkbook. 
delete object chexcelapplication. 

run pi-finalizar in h-acomp.

return 'ok'.



