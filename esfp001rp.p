/*******************************************************************************

******************************************************************************/

{include/i-prgvrs.i esfp001rp 1.00.00.001}  /*** 010000 ***/
{include/i_fnctrad.i}

{include/i-rpvar.i}
{utp/ut-glob.i}

{prghur\esp\esfp001tt.i}

//parƒmetros do rp.p
def temp-table tt-raw-digita
   field raw-digita         as raw.
def input param raw-param as raw no-undo.
def input param table for tt-raw-digita.
create tt-param.
raw-transfer raw-param to tt-param.
for each tt-raw-digita:
    create tt-digita.
    raw-transfer tt-raw-digita.raw-digita to tt-digita.
end.    

def var chexcelapplication  as office.iface.excel.ExcelWrapper  no-undo.
def var chworkbook          as office.iface.excel.Workbook      no-undo.
def var chworksheet         as office.iface.excel.WorkSheet     no-undo.
def var cell                as office.iface.excel.WorkSheet     no-undo.


//vari veis e temp-tables
def var c-arquivo-saida         as character        no-undo.
def var h-acomp                 as widget-handle    no-undo.
def var dt-refer                as date             no-undo.
def var dt-ini                  as date             no-undo.
def var dt-fim                  as date             no-undo.
def var d-qtd_hrs_reais         as decimal          no-undo.
def var d-qtd_hrs_trab          as decimal          no-undo.
def var d-qtd_hrs_ausencia      as decimal          no-undo.
def var d-qtd_hrs_reais_periodo as decimal          no-undo.   
def var d-qtd_hrs_trab_periodo  as decimal          no-undo.
def var d-qtd_hrs_sit           as decimal          no-undo.
def var d-val_custo_sit         as decimal          no-undo.
def var d-qtd_hrs_extras        as decimal          no-undo.

//variaveis da PE9995.i
def var v_cod_pais      like  localidade.cod_pais                       no-undo.
def var v_cdn_localid   like  localidade.cdn_localidade                 no-undo.
def var v_cdn_turno     like  turno_trab.cdn_turno_trab                 no-undo.
def var v_cdn_turma     like  turma_trab.cdn_turma_trab                 no-undo.
def var v_cdn_jorn      like jorn_trab.cdn_jorn_trab                    no-undo.
def var v_cdn_interv    like interv_refei_jorn_trab.cdn_interv_refei    no-undo.
def var v_dat_aux_proc  as date    format "99/99/9999"                  no-undo.
def var v_log_achou     as logical                                      no-undo.
def var v_log_emprest_1 as logical                                      no-undo.
def buffer bfunc-ponto for func_ptoelet.


//REGRA
run utp/ut-acomp.p persistent set h-acomp.
run pi-inicializar in h-acomp (input 'Apurando Dados...').

if tt-param.idi_opcao = 2 then //Digita‡Æo
    for each tt-digita,
       first funcionario of tt-digita no-lock
       where (funcionario.dat_desligto_func = ? or
              (funcionario.dat_desligto_func >= tt-param.dat_ini and
               funcionario.dat_desligto_func <= tt-param.dat_fim and
               can-find(first habilit_rescis of funcionario))),
       first bfunc-ponto of funcionario no-lock:
        run pi-busca-dados.
    end.
else //Sele‡Æo
    for each funcionario no-lock
       where funcionario.cdn_empresa      = tt-param.cdn_empresa 
         and funcionario.cdn_estab       >= tt-param.cdn_estab_ini      
         and funcionario.cdn_estab       <= tt-param.cdn_estab_fim      
         and funcionario.cdn_funcionario >= tt-param.cdn_funcionario_ini
         and funcionario.cdn_funcionario <= tt-param.cdn_funcionario_fim
         and funcionario.cod_unid_lotac  >= tt-param.cod_unid_lotac_ini 
         and funcionario.cod_unid_lotac  <= tt-param.cod_unid_lotac_fim 
         and funcionario.cdn_turno_trab  >= tt-param.cdn_turno_trab_ini 
         and funcionario.cdn_turno_trab  <= tt-param.cdn_turno_trab_fim 
         and funcionario.cod_rh_ccusto   >= tt-param.cod_rh_ccusto_ini  
         and funcionario.cod_rh_ccusto   <= tt-param.cod_rh_ccusto_fim  
         and funcionario.cdn_cargo_basic >= tt-param.cdn_cargo_basic_ini
         and funcionario.cdn_cargo_basic <= tt-param.cdn_cargo_basic_fim
         and (funcionario.dat_desligto_func = ? or
              (funcionario.dat_desligto_func >= tt-param.dat_ini and
               funcionario.dat_desligto_func <= tt-param.dat_fim and
               can-find(first habilit_rescis of funcionario))),
       first bfunc-ponto of funcionario no-lock:
        run pi-busca-dados.
    end.

if tt-param.log_horas_extras then run prghur\esp\esfp001r1.p (input tt-param.dat_ini, input tt-param.dat_fim, input table tt-he).    
if tt-param.log_absenteismo_resumido then run prghur\esp\esfp001r2.p (input tt-param.dat_ini, input tt-param.dat_fim, input table tt-absent-resum).
if tt-param.log_absenteismo_detalhado then run prghur\esp\esfp001r3.p (input tt-param.dat_ini, input tt-param.dat_fim, input table tt-absent-det).
//if tt-param.log_desligados then run prghur\esp\esfp001r4.p (input tt-param.dat_ini, input tt-param.dat_fim, input table tt-absent-des).

run pi-finalizar in h-acomp.

return "ok":u.

procedure pi-busca-dados:

    //regra do relat¢rio de Horas Extras
    if tt-param.log_horas_extras then do:

        run pi-acompanhar in h-acomp (input funcionario.cdn_empresa + '\' 
                                            + funcionario.cdn_estab + '\' 
                                            + string(funcionario.cdn_funcionario)).
        create tt-he.
        assign tt-he.cdn_estab         = funcionario.cdn_estab
               tt-he.cdn_funcionario   = funcionario.cdn_funcionario
               tt-he.cod_tip_mdo       = funcionario.cod_tip_mdo
               tt-he.nom_pessoa_fisic  = funcionario.nom_pessoa_fisic
               tt-he.tip_reg_trabalho  = if funcionario.cdn_clas_func = 8 then 'Banco de Horas' else 'Fixo' 
               tt-he.cod_rh_ccusto     = funcionario.cod_rh_ccusto
               tt-he.cod_unid_lotac    = funcionario.cod_unid_lotac
               tt-he.cdn_cargo_basic   = funcionario.cdn_cargo_basic
               tt-he.dat_admis_func    = funcionario.dat_admis_func
               tt-he.dat_desligto_func = funcionario.dat_desligto_func.

        //per¡odo do relat¢rio
        run pi-busca-hrs (input tt-param.dat_ini, input tt-param.dat_fim, input yes, output d-qtd_hrs_reais, input yes, output d-qtd_hrs_trab, input yes, output d-qtd_hrs_ausencia).
        assign tt-he.qtd_hrs_prev_periodo = d-qtd_hrs_reais
               tt-he.qtd_hrs_reliz        = d-qtd_hrs_trab
               tt-he.qtd_hrs_ausencia     = d-qtd_hrs_ausencia.

        //Horas Extras Realizadas
        for each efp_par_marcac_ptoelet of bfunc-ponto no-lock
           where efp_par_marcac_ptoelet.dat_proces_mpe >= tt-param.dat_ini
             and efp_par_marcac_ptoelet.dat_proces_mpe <= tt-param.dat_fim
             and (efp_par_marcac_ptoelet.idi_tip_ocor_ptoelet = 1 or //Hora Extra
                  efp_par_marcac_ptoelet.idi_tip_ocor_ptoelet = 6):   //Hora Extra Intervalo

            run pi-acompanhar in h-acomp (input funcionario.cdn_empresa + '\' 
                                                + funcionario.cdn_estab + '\' 
                                                + string(funcionario.cdn_funcionario) + ' - ' 
                                                + string(efp_par_marcac_ptoelet.dat_proces_mpe,'99/99/9999')).
                                            
           assign tt-he.qtd_he = tt-he.qtd_he + (efp_par_marcac_ptoelet.qti_hrs_marcac_ptoelet / 3600).

           //Custo com as Horas Extras
           if efp_par_marcac_ptoelet.cdn_efp <> '' then do:
               for first event_fp no-lock
                   where (event_fp.cdn_empresa = bfunc-ponto.cdn_empresa or
                          event_fp.cdn_empresa = '*')
                     and event_fp.cdn_event_fp = efp_par_marcac_ptoelet.cdn_efp:
                     
                   assign tt-he.val_custo_he = tt-he.val_custo_he + (((efp_par_marcac_ptoelet.qti_hrs_marcac_ptoelet / 3600) * (funcionario.val_salario_atual / 220)) * event_fp.val_tax_multcao_val_unit).                               
               end.
           end.
        end. /*for each efp_par_marcac_ptoelet*/
    end.

    //regra dos relat¢rios de Absente¡smo
    if tt-param.log_absenteismo_resumido  or
       tt-param.log_absenteismo_detalhado then do:  

        //horas previstas e trabalhadas no per¡odo do relat¢rio
        assign d-qtd_hrs_reais_periodo = 0
               d-qtd_hrs_trab_periodo  = 0.
        run pi-busca-hrs (input tt-param.dat_ini, input tt-param.dat_fim, input yes, output d-qtd_hrs_reais, input yes, output d-qtd_hrs_trab, input no, output d-qtd_hrs_ausencia).
        assign d-qtd_hrs_reais_periodo = d-qtd_hrs_reais
               d-qtd_hrs_trab_periodo  = d-qtd_hrs_trab.

        //message 'hrs trab ' d-qtd_hrs_trab_periodo view-as alert-box.
        
        //Horas Extras Realizadas
        if tt-param.log_absenteismo_resumido then do:
            assign d-qtd_hrs_extras = 0.
            for each efp_par_marcac_ptoelet of bfunc-ponto no-lock
               where efp_par_marcac_ptoelet.dat_proces_mpe >= tt-param.dat_ini
                 and efp_par_marcac_ptoelet.dat_proces_mpe <= tt-param.dat_fim
                 and (efp_par_marcac_ptoelet.idi_tip_ocor_ptoelet = 1 or //Hora Extra
                      efp_par_marcac_ptoelet.idi_tip_ocor_ptoelet = 6):   //Hora Extra Intervalo
               assign d-qtd_hrs_extras = d-qtd_hrs_extras + (efp_par_marcac_ptoelet.qti_hrs_marcac_ptoelet / 3600).
            end. /*for each efp_par_marcac_ptoelet*/
        end.

        //ausˆncias no per¡odo do relat¢rio
        for each sit_afast_func of funcionario no-lock
           where sit_afast_func.dat_inic_sit_afast <= tt-param.dat_fim
             and sit_afast_func.dat_term_sit_afast >= tt-param.dat_ini
             and can-find(first es_sit_afast of sit_afast_func //retƒngulo espec¡fico Relat¢rio Absente¡smo no FP0060
                          where es_sit_afast.idi_relat_absenteismo > 1),
           first sit_afast of sit_afast_func no-lock,
           first es_sit_afast of sit_afast no-lock //retƒngulo espec¡fico Relat¢rio Absente¡smo no FP0060
           where es_sit_afast.idi_relat_absenteismo > 1: //1 = NÆo Considera (FP0060, pasta Ponto)

            run pi-acompanhar in h-acomp (input funcionario.cdn_empresa + '\' 
                                                + funcionario.cdn_estab + '\' 
                                                + string(funcionario.cdn_funcionario) + ' - ' 
                                                + string(sit_afast_func.dat_inic_sit_afast,'99/99/9999')).

            //Absente¡smo - RESUMIDO
            if tt-param.log_absenteismo_resumido then do:

                find first tt-absent-resum of funcionario no-error.
                if not avail tt-absent-resum then do:
                    create tt-absent-resum.
                    assign tt-absent-resum.cdn_empresa     = funcionario.cdn_empresa    
                           tt-absent-resum.cdn_estab       = funcionario.cdn_estab      
                           tt-absent-resum.cdn_funcionario = funcionario.cdn_funcionario
                           tt-absent-resum.cod_tip_mdo       = funcionario.cod_tip_mdo
                           tt-absent-resum.nom_pessoa_fisic  = funcionario.nom_pessoa_fisic
                           tt-absent-resum.tip_reg_trabalho  = if funcionario.cdn_clas_func = 8 then 'Banco de Horas' else 'Fixo' 
                           tt-absent-resum.cod_rh_ccusto     = funcionario.cod_rh_ccusto    
                           tt-absent-resum.cod_unid_lotac    = funcionario.cod_unid_lotac   
                           tt-absent-resum.cdn_cargo_basic   = funcionario.cdn_cargo_basic  
                           tt-absent-resum.dat_admis_func    = funcionario.dat_admis_func   
                           tt-absent-resum.dat_desligto_func = funcionario.dat_desligto_func
                           tt-absent-resum.qtd_hrs_trab_prev = d-qtd_hrs_reais_periodo
                           tt-absent-resum.qtd_hrs_extras    = d-qtd_hrs_extras
                           tt-absent-resum.qtd_hrs_realiz    = d-qtd_hrs_trab_periodo.
                end.

                assign d-qtd_hrs_sit   = 0
                       d-val_custo_sit = 0.
                if sit_afast.idi_sit_espcif_ptoelet = 1 then do: //Tipo Situa‡Æo = Hor rio
                    assign d-qtd_hrs_sit   = sit_afast_func.qtd_hrs_sit.
                end.
                else do: //Tipo Situa‡Æo = Dia
                    // per¡odo da Sit Afast dentro do per¡odo do relat¢rio
                    assign dt-ini = if tt-param.dat_ini <= sit_afast_func.dat_inic_sit_afast then sit_afast_func.dat_inic_sit_afast else tt-param.dat_ini
                           dt-fim = if tt-param.dat_fim >= sit_afast_func.dat_term_sit_afast then sit_afast_func.dat_term_sit_afast else tt-param.dat_fim.
                    run pi-busca-hrs (input dt-ini, input dt-fim, input yes, output d-qtd_hrs_reais, input no, output d-qtd_hrs_trab, input no, output d-qtd_hrs_ausencia).
                    assign d-qtd_hrs_sit = d-qtd_hrs_reais.
                end. //else

                //Ausˆncia Planejada
                if es_sit_afast.idi_relat_absenteismo = 2 then
                    assign tt-absent-resum.qti_ausen_planej     = tt-absent-resum.qti_ausen_planej + 1
                           tt-absent-resum.qtd_hrs_ausen_planej = tt-absent-resum.qtd_hrs_ausen_planej + d-qtd_hrs_sit.
                else //Ausˆncia Absente¡smo e Custo Absente¡smo
                    assign tt-absent-resum.qti_ausen_absent     = tt-absent-resum.qti_ausen_absent + 1
                           tt-absent-resum.qtd_hrs_ausen_absent = tt-absent-resum.qtd_hrs_ausen_absent + d-qtd_hrs_sit
                           tt-absent-resum.val_custo_absent     = tt-absent-resum.val_custo_absent + (tt-absent-resum.qtd_hrs_ausen_absent * (funcionario.val_salario_atual / 220)).
            end. //if tt-param.log_absenteismo_resumido
 
            //Absente¡smo - DETALHADO
            if tt-param.log_absenteismo_detalhado then do:

                create tt-absent-det.
                assign tt-absent-det.cdn_empresa        = funcionario.cdn_empresa    
                       tt-absent-det.cdn_estab          = funcionario.cdn_estab      
                       tt-absent-det.cdn_funcionario    = funcionario.cdn_funcionario
                       tt-absent-det.cdn_sit_afast      = sit_afast_func.cdn_sit_afast_func
                       tt-absent-det.des_sit_afast      = sit_afast.des_sit_afast
                       tt-absent-det.dat_inic_sit_afast = sit_afast_func.dat_inic_sit_afast 
                       tt-absent-det.dat_term_sit_afast = sit_afast_func.dat_term_sit_afast
                       tt-absent-det.cod_tip_mdo        = funcionario.cod_tip_mdo
                       tt-absent-det.nom_pessoa_fisic   = funcionario.nom_pessoa_fisic
                       tt-absent-det.tip_reg_trabalho   = if funcionario.cdn_clas_func = 8 then 'Banco de Horas' else 'Fixo' 
                       tt-absent-det.cod_rh_ccusto      = funcionario.cod_rh_ccusto    
                       tt-absent-det.cod_unid_lotac     = funcionario.cod_unid_lotac   
                       tt-absent-det.cdn_cargo_basic    = funcionario.cdn_cargo_basic  
                       tt-absent-det.dat_admis_func     = funcionario.dat_admis_func   
                       tt-absent-det.dat_desligto_func  = funcionario.dat_desligto_func
                       tt-absent-det.desc_tip_ausenc    = if es_sit_afast.idi_relat_absenteismo = 2 then 'Planejada' else 'Absente¡smo'
                       tt-absent-det.cod_cid            = substr(sit_afast_func.cod_livre_1,009,006)
                       tt-absent-det.qtd_hrs_realiz     = d-qtd_hrs_trab_periodo.

                //busca Descri‡Æo do CID
                if substr(sit_afast_func.cod_livre_1,009,006) <> '' then do:
                    for first grp_cid no-lock //MT0017
                        where grp_cid.cod_grp_cid = substr(trim(substr(sit_afast_func.cod_livre_1,009,006)),1,3):

                        assign tt-absent-det.desc_cid = grp_cid.des_grp_cid.
                        
                        for first cid of grp_cid no-lock //MT0018
                            where cid.cod_cid = substr(trim(substr(sit_afast_func.cod_livre_1,009,006)),4,1):
                            assign tt-absent-det.desc_cid = cid.des_cid.
                        end.
                    end.
                end. //busca Descri‡Æo do CID

                //acumulas as hrs da sit_afast_func corrente
                if sit_afast.idi_sit_espcif_ptoelet = 1 then do: //Tipo Situa‡Æo = Hor rio
                    assign tt-absent-det.qtd_hrs_absent   = sit_afast_func.qtd_hrs_sit                                                                                                
                           tt-absent-det.val_custo_absent = if es_sit_afast.idi_relat_absenteismo = 2 /*Planejado*/ then 0 else (sit_afast_func.qtd_hrs_sit * (funcionario.val_salario_atual / 220)).
                end.
                else do: //Tipo Situa‡Æo = Dia
                    // per¡odo da Sit Afast dentro do per¡odo do relat¢rio
                    assign dt-ini = if tt-param.dat_ini <= sit_afast_func.dat_inic_sit_afast then sit_afast_func.dat_inic_sit_afast else tt-param.dat_ini
                           dt-fim = if tt-param.dat_fim >= sit_afast_func.dat_term_sit_afast then sit_afast_func.dat_term_sit_afast else tt-param.dat_fim.
                    //busca Hrs Reais do Turno durante os dias éTEIS do Afastamento para calcular as Horas e Custo Absente¡smo
                    run pi-busca-hrs (input dt-ini, input dt-fim, input yes, output d-qtd_hrs_reais, input no, output d-qtd_hrs_trab, input no, output d-qtd_hrs_ausencia).
                    assign tt-absent-det.qtd_hrs_absent   = d-qtd_hrs_reais
                           tt-absent-det.val_custo_absent = if es_sit_afast.idi_relat_absenteismo = 2 /*Planejado*/ then 0 else (d-qtd_hrs_reais * (funcionario.val_salario_atual / 220)).
                end. //else
            end. //if tt-param.log_absenteismo_detalhado

        end. //for each sit_afast_func of funcionario
    end.
end procedure. 

procedure pi-busca-hrs:
    def input  param p-dt-refer-ini     as date     no-undo.
    def input  param p-dt-refer-fim     as date     no-undo.
    def input  param l-hrs_reais        as log      no-undo.
    def output param p-qtd_hrs_reais    as decimal  no-undo.
    def input  param l-hrs_trab         as log      no-undo.
    def output param p-qtd_hrs_trab     as decimal  no-undo.
    def input  param l-hrs_ausencia     as log      no-undo.
    def output param p-qtd_hrs_ausencia as decimal  no-undo.
    
    def var dt-refer as date    no-undo.

    //horas trabalhadas e ausˆncia da p-dt-refer conforme c lculo do ponto
    if l-hrs_ausencia or
       l-hrs_trab     then do:
        for each par_marcac_ptoelet of bfunc-ponto no-lock
           where par_marcac_ptoelet.dat_proces_mpe >= p-dt-refer-ini
             and par_marcac_ptoelet.dat_proces_mpe <= p-dt-refer-fim
             break by par_marcac_ptoelet.dat_proces_mpe:
    
            //Horas Trabalhadas
            if l-hrs_trab then
                if par_marcac_ptoelet.idi_sit_mpe = 1  or //Trab Normal
                   par_marcac_ptoelet.idi_sit_mpe = 2  or //Trab Antes Expediente
                   par_marcac_ptoelet.idi_sit_mpe = 3  or //Trab Durante Intervalo
                   par_marcac_ptoelet.idi_sit_mpe = 4  or //Trab Ap¢s Expediente
                   par_marcac_ptoelet.idi_sit_mpe = 16 or //Hora PlantÆo
                   par_marcac_ptoelet.idi_sit_mpe = 19 then  //Interjornada
                    assign p-qtd_hrs_trab = p-qtd_hrs_trab + (par_marcac_ptoelet.qti_hrs_calcul / 3600).
    
            //Horas ausˆncia
            if l-hrs_ausencia then
                if par_marcac_ptoelet.idi_tip_ocor_mpe = 7  or   //Atraso 1o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 8  or   //Sa¡da Durante 1o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 9  or   //Sa¡da Antec 1o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 10 or   //Falta 1o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 11 or   //Atraso 2o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 12 or   //Sa¡da Durante 2o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 13 or   //Sa¡da Antec 2o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 14 or   //Falta 2o Per¡odo
                   par_marcac_ptoelet.idi_tip_ocor_mpe = 15 then //Falta Dia Integral
                    assign p-qtd_hrs_ausencia = p-qtd_hrs_ausencia + (par_marcac_ptoelet.qti_hrs_calcul / 3600).                
        end.
    end.            

    if l-hrs_reais then do:
        do dt-refer = p-dt-refer-ini to p-dt-refer-fim:       
        
        
            //Carga Hor ria PREVISTA (conforme Calend rio, considerando Empr‚stimo de Turno - PE3902)
            assign v_cod_pais      = ''
                   v_cdn_localid   = 0
                   v_cdn_turno     = 0
                   v_cdn_turma     = 0
                   v_cdn_jorn      = 0
                   v_cdn_interv    = 0
                   v_log_achou     = no
                   v_log_emprest_1 = no.
            {prghur\pep\pe9995.i dt-refer}
            //substr(bfunc-ponto.cod_livre_1,029,01) = PE1700, Pasta C lculo, log Gera Calend rio
            if substr(bfunc-ponto.cod_livre_1,029,01) = 'S' then //calend rio do funcion rio
                for first det_calend_func of bfunc-ponto
                    where det_calend_func.cdn_turno_trab   = v_cdn_turno
                      and det_calend_func.cdn_turma_trab   = v_cdn_turma
                      and det_calend_func.cod_pais         = v_cod_pais
                      and det_calend_func.cdn_localidade   = v_cdn_localid
                      and det_calend_func.dat_refer_calend = dt-refer
                      and can-find(first tip_dia_horar_turno_trab //FP0300
                                   where tip_dia_horar_turno_trab.cod_tip_dia      = det_calend_func.cod_tip_dia
                                     and tip_dia_horar_turno_trab.idi_sit_dia_trab = 1), //Trabalhando
                    first turno_trab no-lock
                    where turno_trab.cdn_turno_trab = v_cdn_turno:
        
                    
                    assign p-qtd_hrs_reais = p-qtd_hrs_reais + turno_trab.qtd_hrs_reais_dia.
                    
                    //message dt-refer skip 'turno ' v_cdn_turno skip 'hrs reais ' turno_trab.qtd_hrs_reais_dia skip 'acumulado ' p-qtd_hrs_reais view-as alert-box.
                end. //for first det_calend_func
            else
            if (substr(bfunc-ponto.cod_livre_1,029,01) = 'N' or substr(bfunc-ponto.cod_livre_1,029,01) = ' ') then do: //calend rio Localidade
                for first det_calend_turma_localid no-lock
                    where det_calend_turma_localid.cdn_turno_trab   = v_cdn_turno
                      and det_calend_turma_localid.cdn_turma_trab   = v_cdn_turma
                      and det_calend_turma_localid.cod_pais         = v_cod_pais
                      and det_calend_turma_localid.cdn_localidade   = v_cdn_localid
                      and det_calend_turma_localid.dat_refer_calend = dt-refer
                      and can-find(first tip_dia_horar_turno_trab //FP0300
                                   where tip_dia_horar_turno_trab.cod_tip_dia = det_calend_turma_localid.cod_tip_dia
                                     and tip_dia_horar_turno_trab.idi_sit_dia_trab = 1), //Trabalhando 
                first turno_trab no-lock
                where turno_trab.cdn_turno_trab = v_cdn_turno:
        
                    assign p-qtd_hrs_reais = p-qtd_hrs_reais + turno_trab.qtd_hrs_reais_dia.

                    //message dt-refer skip 'turno ' v_cdn_turno skip 'hrs reais ' turno_trab.qtd_hrs_reais_dia skip 'acumulado ' p-qtd_hrs_reais view-as alert-box.

                end. //for first det_calend_turma_localid
            end. //calend rio Localidade
        end.
    end.    
end procedure. //pi-busca-hrs









