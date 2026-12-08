{include/i-prgvrs.i esfp001r1 1.00.00.001}
{utp\ut-glob.i}

def temp-table tt-he no-undo
    field cdn_empresa           like funcionario.cdn_empresa
    field cdn_estab             like funcionario.cdn_estab
    field cdn_funcionario       like funcionario.cdn_funcionario
    field cod_tip_mdo           like funcionario.cod_tip_mdo
    field nom_pessoa_fisic      like funcionario.nom_pessoa_fisic
    field tip_reg_trabalho      as character
    field cod_rh_ccusto         like funcionario.cod_rh_ccusto
    field cod_unid_lotac        like funcionario.cod_unid_lotac
    field cdn_cargo_basic       like funcionario.cdn_cargo_basic
    field dat_admis_func        like funcionario.dat_admis_func
    field dat_desligto_func     like funcionario.dat_desligto_func
    field qtd_hrs_prev_periodo  as decimal
    field qtd_he                as decimal
    field qtd_hrs_reliz         as decimal
    field qtd_hrs_ausencia      as decimal
    field val_custo_he          as decimal
    index id-tt-he as primary unique cdn_empresa cdn_estab cdn_funcionario.

def input param p-dat-ini as date no-undo.
def input param p-dat-fim as date no-undo.
def input param table for tt-he.

def var h-acomp     as widget-handle    no-undo.
def var i-linha     as integer          no-undo.
def var d-tot-hrs   as decimal          no-undo.

def var chexcelapplication  as office.iface.excel.ExcelWrapper  no-undo.
def var chworkbook          as office.iface.excel.Workbook      no-undo.
def var chworksheet         as office.iface.excel.WorkSheet     no-undo.
def var cell                as office.iface.excel.WorkSheet     no-undo.

&IF defined(OFFICE_WRAPPERS) &THEN &UNDEFINE OFFICE_WRAPPERS &ENDIF  
{office/office.i Excel chExcelApplication}

run utp/ut-acomp.p persistent set h-acomp.
run pi-inicializar in h-acomp (input 'Relatorio Horas Extras...').

assign 	chexcelapplication:visible = false 
		chworkbook                 = chexcelapplication:workbooks:ADD()
		chworksheet                = chexcelapplication:sheets:Item(1).    
		chWorkSheet:range('A1'):VALUE = 'Relatorio HORAS EXTRAS do periodo ' + string(p-dat-ini,'99/99/9999') + ' ate ' + string(p-dat-fim,'99/99/9999').
		chWorkSheet:range('A1:R1'):MergeCells = TRUE.
		chWorkSheet:range('A2'):value = 'Estabelecimento'.
		chWorkSheet:range('B2'):value = 'Matricula'.
		chWorkSheet:range('C2'):value = 'Tipo de Mao de Obra'.
		chWorkSheet:range('D2'):value = 'Nome'.
		chWorkSheet:range('E2'):value = 'Regime de Trabalho'.
		chWorkSheet:range('F2'):value = 'Centro Custo'.
		chWorkSheet:range('G2'):value = 'Descricao'.
		chWorkSheet:range('H2'):value = 'Plano de Lotacao'.
		chWorkSheet:range('I2'):value = 'Cargo Basico'.
		chWorkSheet:range('J2'):value = 'Data Admissao'.
		chWorkSheet:range('K2'):value = 'Data Desligamento'.
		chWorkSheet:range('L2'):value = 'Carga H. PREVISTA Dec.'.
		chWorkSheet:range('M2'):value = 'Carga H. PREVISTA Hora'.
		chWorkSheet:range('N2'):value = 'H.E. Realizadas Dec.'.
		chWorkSheet:range('O2'):value = 'H.E. Realizadas Hora'.
		chWorkSheet:range('P2'):value = 'Carga H. Real. Periodo Dec.'.
		chWorkSheet:range('Q2'):value = 'Carga H. Real. Periodo Hora'.               
		chWorkSheet:range('R2'):value = 'Custo com as Horas Extras'.
		chWorkSheet:range('A2:R2'):FONT:Bold = TRUE.
		chWorkSheet:range('L:L'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('M:M'):NumberFormat = '@'.  
		chWorkSheet:range('N:N'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('O:O'):NumberFormat = '@'.  
		chWorkSheet:range('P:P'):NumberFormat = '##.##0,00'.  
		chWorkSheet:range('Q:Q'):NumberFormat = '@'.  
		chWorkSheet:range('R:R'):NumberFormat = '##.##0,00'.  

assign i-linha = 3.
for each tt-he:    

    run pi-acompanhar in h-acomp (input v_cdn_empres_usuar + '\' + tt-he.cdn_estab + '\' +  string(tt-he.cdn_funcionario)).

    find first rh_ccusto no-lock where rh_ccusto.cod_rh_ccusto = tt-he.cod_rh_ccusto no-error.
    find first cargo_basic no-lock where cargo_basic.cdn_cargo_basic = tt-he.cdn_cargo_basic no-error.
   
    chWorkSheet:Range('A' + string(i-linha)):value = tt-he.cdn_estab.         
    chWorkSheet:Range('B' + string(i-linha)):value = string(tt-he.cdn_funcionario).   
    chWorkSheet:Range('C' + string(i-linha)):value = tt-he.cod_tip_mdo.       
    chWorkSheet:Range('D' + string(i-linha)):value = tt-he.nom_pessoa_fisic.  
    chWorkSheet:Range('E' + string(i-linha)):value = tt-he.tip_reg_trabalho.  
    chWorkSheet:Range('F' + string(i-linha)):value = tt-he.cod_rh_ccusto.     
    chWorkSheet:Range('G' + string(i-linha)):value = rh_ccusto.des_rh_ccusto.
    chWorkSheet:Range('H' + string(i-linha)):value = tt-he.cod_unid_lotac.    
    chWorkSheet:Range('I' + string(i-linha)):value = string(string(tt-he.cdn_cargo_basic) + '-' + cargo_basic.des_cargo_basic).
    chWorkSheet:Range('J' + string(i-linha)):value = string(tt-he.dat_admis_func,'99/99/9999').    
    chWorkSheet:Range('K' + string(i-linha)):value = if tt-he.dat_desligto_func <> ? then string(tt-he.dat_desligto_func,'99/99/9999') else ''.
    chWorkSheet:Range('L' + string(i-linha)):value = string(tt-he.qtd_hrs_prev_periodo).
    chWorkSheet:Range('M' + string(i-linha)):value = string(int(trunc(tt-he.qtd_hrs_prev_periodo,0))) + ':' + string((tt-he.qtd_hrs_prev_periodo - trunc(tt-he.qtd_hrs_prev_periodo,0)) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('N' + string(i-linha)):value = string(tt-he.qtd_he).
    //chWorkSheet:Range('O' + string(i-linha)):value = string(int(trunc(tt-he.qtd_he,0)),'z99') + ':' + string((tt-he.qtd_he - int(trunc(tt-he.qtd_he,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('O' + string(i-linha)):value = string(int(trunc(tt-he.qtd_he,0))) + ':' + string((tt-he.qtd_he - int(trunc(tt-he.qtd_he,0))) * 60,'99'). //formato hh:mm
	assign d-tot-hrs = tt-he.qtd_hrs_reliz + tt-he.qtd_he.
    chWorkSheet:Range('P' + string(i-linha)):value = string(d-tot-hrs).
    //chWorkSheet:Range('Q' + string(i-linha)):value = string(int(trunc(d-tot-hrs,0)),'z99') + ':' + string((d-tot-hrs - int(trunc(d-tot-hrs,0))) * 60,'99'). //formato hh:mm
    chWorkSheet:Range('Q' + string(i-linha)):value = string(int(trunc(d-tot-hrs,0))) + ':' + string((d-tot-hrs - int(trunc(d-tot-hrs,0))) * 60,'99'). //formato hh:mm
	chWorkSheet:Range('R' + string(i-linha)):value = string(tt-he.val_custo_he).
    assign i-linha = i-linha + 1.
end.
//output stream s-relat close.        

chWorkSheet:COLUMNS('A:R'):EntireColumn:AutoFit().  
chWorkSheet:Columns('A:R'):HorizontalAlignment = 1.          

ASSIGN chexcelapplication:VISIBLE  = TRUE. 

delete object chworksheet. 
delete object chworkbook. 
delete object chexcelapplication. 

run pi-finalizar in h-acomp.

return 'ok'.

