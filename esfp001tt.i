define temp-table tt-param no-undo
    field destino          as integer
    field arquivo          as char format "x(35)"
    field usuario          as char format "x(12)"
    field data-exec        as date
    field hora-exec        as integer
    field classifica       as integer
    field desc-classifica  as char format "x(40)"
    field modelo-rtf       as char format "x(35)"
    field l-habilitaRtf    as log
    field idi_opcao                 as int
    field cdn_empresa               as character
    field cdn_estab_ini             like funcionario.cdn_estab
    field cdn_estab_fim             like funcionario.cdn_estab
    field cdn_funcionario_ini       like funcionario.cdn_funcionario
    field cdn_funcionario_fim       like funcionario.cdn_funcionario
    field cod_unid_lotac_ini        like funcionario.cod_unid_lotac
    field cod_unid_lotac_fim        like funcionario.cod_unid_lotac
    field cdn_turno_trab_ini        like funcionario.cdn_turno_trab
    field cdn_turno_trab_fim        like funcionario.cdn_turno_trab
    field cod_rh_ccusto_ini         like funcionario.cod_rh_ccusto
    field cod_rh_ccusto_fim         like funcionario.cod_rh_ccusto
    field cdn_cargo_basic_ini       like funcionario.cdn_cargo_basic
    field cdn_cargo_basic_fim       like funcionario.cdn_cargo_basic
    field dat_fim                   as date
    field dat_ini                   as date
    field log_horas_extras          as log
    field log_desligados            as log
    field log_absenteismo_resumido  as log
    field log_absenteismo_detalhado as log.

define temp-table tt-digita no-undo
    field cdn_empresa       like funcionario.cdn_empresa 
    field cdn_estab         like funcionario.cdn_estab
    field cdn_funcionario   like funcionario.cdn_funcionario
    field nom_pessoa_fisic  like funcionario.nom_pessoa_fisic
    index id cdn_empresa cdn_estab cdn_funcionario.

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

def temp-table tt-absent-resum no-undo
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
    field qti_ausen_planej      as integer
    field qtd_hrs_ausen_planej  as decimal
    field qti_ausen_absent      as integer
    field qtd_hrs_ausen_absent  as decimal
    field qtd_hrs_trab_prev     as decimal
    field qtd_hrs_absent        as decimal
    field qtd_hrs_realiz        as decimal
    field qtd_hrs_extras        as decimal
    field val_custo_absent      as decimal
    index id-tt-resum as primary unique cdn_empresa cdn_estab cdn_funcionario.

def temp-table tt-absent-det no-undo
    field cdn_empresa           like funcionario.cdn_empresa
    field cdn_estab             like funcionario.cdn_estab
    field cdn_funcionario       like funcionario.cdn_funcionario
    field cdn_sit_afast         like sit_afast.cdn_sit_afast_func
    field des_sit_afast         like sit_afast.des_sit_afast_func
    field dat_inic_sit_afast    like sit_afast_func.dat_inic_sit_afast 
    field dat_term_sit_afast    like sit_afast_func.dat_term_sit_afast
    field cod_tip_mdo           like funcionario.cod_tip_mdo
    field nom_pessoa_fisic      like funcionario.nom_pessoa_fisic
    field tip_reg_trabalho      as character
    field cod_rh_ccusto         like funcionario.cod_rh_ccusto
    field cod_unid_lotac        like funcionario.cod_unid_lotac
    field cdn_cargo_basic       like funcionario.cdn_cargo_basic
    field dat_admis_func        like funcionario.dat_admis_func
    field dat_desligto_func     like funcionario.dat_desligto_func
    field desc_tip_ausenc       as character
    field cod_cid               as character
    field desc_cid              as character
    field qtd_hrs_absent        as decimal
    field qtd_hrs_realiz        as decimal
    field val_custo_absent      as decimal
    index id-tt-det as primary cdn_empresa cdn_estab cdn_funcionario cdn_sit_afast dat_inic_sit_afast.


