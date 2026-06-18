# ADHIL-s---EXCEL-UPLOAD---SLG-LOGS
ADHIL's - EXCEL UPLOAD - SLG LOGS
********************************************************BEHAVIOR INTERFACE*********************************************************
<img width="887" height="571" alt="image" src="https://github.com/user-attachments/assets/58f26a26-8474-4d3d-9f0c-66d1d31371b8" />
************************************************************BEHAVIOR CONSUMPTION******************************************************
<img width="803" height="463" alt="image" src="https://github.com/user-attachments/assets/922870bd-aac7-4d63-ab31-6c28f56e6c58" />
**********************************************************BEHAVIOR POOL CLASS***********************************************************
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program Behavior Pool class    *
*                                                                    *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
CLASS lhc_attp_upload DEFINITION INHERITING FROM cl_abap_behavior_handler FINAL.
  PRIVATE SECTION.

    CONSTANTS:
      BEGIN OF gc_tab_name,
        error_table  TYPE rstable-tabname VALUE 'ZATTP_UPLOAD_ERR',
        upload_table TYPE rstable-tabname VALUE 'ZATTP_UPLOAD_REP',
        msg_type_err TYPE bal_s_msg-msgty VALUE 'E',
        msg_type_suc TYPE bal_s_msg-msgty VALUE 'S',
        msg_id       TYPE bal_s_msg-msgid VALUE 'ZFSE_00086621',
        msg_no_011   TYPE bal_s_msg-msgno VALUE '011',
        msg_no_001   TYPE bal_s_msg-msgno VALUE '001',
      END OF gc_tab_name.

    METHODS get_global_authorizations FOR GLOBAL AUTHORIZATION
      IMPORTING REQUEST requested_authorizations FOR attp_upload RESULT result.

    METHODS upload FOR MODIFY
      IMPORTING keys FOR ACTION attp_upload~upload RESULT result.

    METHODS convert_input_data
      IMPORTING
        iv_content_raw TYPE rsrawstring
        iv_file        TYPE sysuuid_x16
      EXPORTING
        ev_msg         TYPE string
        et_temp        TYPE zattp_upload_rep_tt.

    METHODS perform_validations
      IMPORTING
        it_data     TYPE zattp_upload_rep_tt
      EXPORTING
        ev_flag_std TYPE abap_bool
        ev_flag_err TYPE abap_bool.

    METHODS enqeue_table
      IMPORTING iv_table_name  TYPE rstable-tabname
      RETURNING VALUE(rv_lock) TYPE abap_bool.

    METHODS dequeue_table
      IMPORTING iv_table_name TYPE rstable-tabname.

    METHODS update_/sttpec/mat_prp
      IMPORTING
                it_table       TYPE zattp_upload_rep_tt
      RETURNING VALUE(rv_flag) TYPE abap_bool.
    METHODS is_update_granted
      RETURNING
        VALUE(r_result) TYPE abap_bool.

ENDCLASS.
CLASS lhc_attp_upload IMPLEMENTATION.

  METHOD get_global_authorizations.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: Global authorization for ATTP attribute upload program*
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    IF requested_authorizations-%update EQ if_abap_behv=>mk-on.
      IF is_update_granted( ) = abap_true.
        result-%update = if_abap_behv=>auth-allowed.
      ELSE.
        result-%update = if_abap_behv=>auth-unauthorized.
        APPEND VALUE #( %msg    = new_message( id      = gc_tab_name-msg_id
                                               number  = gc_tab_name-msg_no_001
                                               severity = if_abap_behv_message=>severity-error )
                        %global = if_abap_behv=>mk-on
                      ) TO reported-attp_upload.

      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD upload.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method for mass upload the ATTP attributes                         *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    DATA: lt_input_file TYPE STANDARD TABLE OF zattp_upload_rep_st,
          lv_msg        TYPE string,
          ls_error      TYPE zops_ae_attp_upload.

    DATA(ls_fileinfo) = VALUE #( keys[ 1 ]-%param OPTIONAL ).
    me->convert_input_data( EXPORTING iv_content_raw = ls_fileinfo-file_content
                                            iv_file               = CONV #( TEXT-001 )
                                  IMPORTING et_temp               = lt_input_file
                                            ev_msg                = lv_msg ).

    CLEAR ls_error.
    IF lv_msg IS INITIAL.
      me->perform_validations( EXPORTING it_data = lt_input_file
                               IMPORTING ev_flag_std = DATA(lv_flag_std)
                                         ev_flag_err = DATA(lv_flag_err) ).
** Flag has been marked to differentiate the success and error message for UI5
      IF lv_flag_err = abap_true.
        ls_error-flag = abap_true.
      ELSEIF lv_flag_std = abap_true.
        ls_error-flag_std_upd = abap_true.
      ELSE.
        ls_error-flag = abap_false.
      ENDIF.
    ENDIF.

** If the Excel File is empty. Flag has been marked to throw error
    IF lt_input_file IS INITIAL.
      ls_error-flag = abap_true.
      ls_error-flag_upd = abap_true.
    ENDIF.

    APPEND VALUE #(
      %tky   = keys[ 1 ]-%tky
      %param = ls_error
    ) TO result.

  ENDMETHOD.

  METHOD convert_input_data.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to get the uploaded excel data                              *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    DATA: lo_root      TYPE REF TO cx_root,
          lo_data      TYPE REF TO data,
          lv_file      TYPE string,
          lt_table_row TYPE STANDARD TABLE OF zops_attp_upload_mapping,
          ls_table_row TYPE zops_attp_upload_mapping.

    FIELD-SYMBOLS: <lfs_table>     TYPE ANY TABLE.
    CLEAR et_temp.
    CLEAR ev_msg.
    TRY.
        lv_file = iv_file.
        DATA(lo_xlsx) = NEW cl_fdt_xl_spreadsheet(
          document_name = lv_file
          xdocument     =  iv_content_raw
        ).
      CATCH cx_fdt_excel_core INTO lo_root.
        ev_msg =  lo_root->get_text( ).
        RETURN.
    ENDTRY.
    lo_xlsx->if_fdt_doc_spreadsheet~get_worksheet_names( IMPORTING worksheet_names = DATA(lt_worksheet_names) ).

** Sheet1
    READ TABLE lt_worksheet_names[] ASSIGNING FIELD-SYMBOL(<lfs_worksheet_name>) INDEX 1.
    IF sy-subrc = 0.

      lo_data = lo_xlsx->if_fdt_doc_spreadsheet~get_itab_from_worksheet( <lfs_worksheet_name> ).
      ASSIGN lo_data->* TO <lfs_table>.
      IF <lfs_table> IS ASSIGNED.
        LOOP AT <lfs_table> ASSIGNING FIELD-SYMBOL(<lfs_wa>).
          IF sy-tabix GT 1.
            MOVE-CORRESPONDING <lfs_wa> TO ls_table_row.
            APPEND ls_table_row TO lt_table_row.
            CLEAR ls_table_row.
          ENDIF.
        ENDLOOP.
      ENDIF.
      LOOP AT lt_table_row ASSIGNING FIELD-SYMBOL(<lfs_table_row>).
        IF <lfs_table_row>-b IS NOT INITIAL.
          <lfs_table_row>-b = |{ <lfs_table_row>-b ALPHA = OUT }|.
          CALL FUNCTION 'CONVERSION_EXIT_EAN11_OUTPUT'
            EXPORTING
              input  = <lfs_table_row>-b
            IMPORTING
              output = <lfs_table_row>-b.
          DATA(ls_temp) = VALUE zattp_upload_rep_st( /sttpec/e_pr_rel_country = <lfs_table_row>-a
                                                     /sttpec/gtin             = <lfs_table_row>-b
                                                     z_attribute              = <lfs_table_row>-c
                                                     z_attribute_value        = <lfs_table_row>-d ).
          APPEND ls_temp TO et_temp.
          CLEAR : ls_temp.
        ENDIF.
      ENDLOOP.
    ENDIF.
  ENDMETHOD.

  METHOD perform_validations.
**********************************************************************                                                             *
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to do a Validation and update the error log table and       *
* standard table                                                     *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *                                                    *
**********************************************************************
    DATA: lt_error  TYPE STANDARD TABLE OF zattp_upload_err,
          lt_upload TYPE STANDARD TABLE OF zattp_upload_rep.
    ev_flag_err = abap_false.
    ev_flag_std = abap_false.
** This Error Log Table which will be refreshed every time to get the current error in Pop-up
    IF  me->enqeue_table( iv_table_name = gc_tab_name-error_table ) = abap_true.
      DELETE FROM zattp_upload_err WHERE status = gc_tab_name-msg_type_err.
    ENDIF.
    me->dequeue_table( iv_table_name = gc_tab_name-error_table ).

    DATA(lo_obj) = NEW zcl_attp_upload_validations( ).
    lo_obj->validate(
    EXPORTING
        it_tab   = it_data
    IMPORTING
        et_error = lt_error
        ev_log_flag = DATA(lv_flag)
    ).

** To Upload the Error log table
    IF lt_error IS NOT INITIAL.
      IF me->enqeue_table( iv_table_name =  gc_tab_name-error_table ) = abap_true.
        MODIFY zattp_upload_err FROM TABLE lt_error.
        ev_flag_err = abap_true.
      ENDIF.
      me->dequeue_table( iv_table_name = gc_tab_name-error_table ).
    ENDIF.
** To Upload the ATTP Upload Relevant table
    IF NOT line_exists( lt_error[ status = gc_tab_name-msg_type_err ] ) AND lv_flag IS INITIAL .
      lt_upload[] = it_data[].
** To Update this Standard table /sttpec/mat_prp
      IF me->update_/sttpec/mat_prp( it_table = lt_upload ) = abap_true.
        IF me->enqeue_table( iv_table_name =  gc_tab_name-upload_table ) = abap_true.
          MODIFY zattp_upload_rep FROM TABLE lt_upload.
        ENDIF.
        me->dequeue_table( iv_table_name = gc_tab_name-upload_table ).
        LOOP AT lt_upload ASSIGNING FIELD-SYMBOL(<lfs_upload>).
** To Update the Application Log
          lo_obj->appl_log_add_msg_error(
            i_type       = gc_tab_name-msg_type_suc
            i_id         = gc_tab_name-msg_id
            i_number     = gc_tab_name-msg_no_011
            i_message_v1 = CONV #( <lfs_upload>-/sttpec/gtin )
            i_message_v2 = CONV #( <lfs_upload>-/sttpec/e_pr_rel_country )
            i_message_v3 = CONV #( <lfs_upload>-z_attribute )
            i_message_v4 = CONV #( <lfs_upload>-z_attribute_value )
          ).
        ENDLOOP.
        lo_obj->appl_log_save_msg( ).
      ELSE.
        ev_flag_std = abap_true.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD enqeue_table.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to lock the table                                           *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    CLEAR rv_lock.
    CONSTANTS: lc_max TYPE char1 VALUE '5'.
    DO lc_max TIMES.
      CALL FUNCTION 'ENQUEUE_E_TABLE'
        EXPORTING
          tabname        = iv_table_name
        EXCEPTIONS
          foreign_lock   = 1
          system_failure = 2
          OTHERS         = 3.
      IF sy-subrc = 0.
        rv_lock = abap_true.
        EXIT.
      ENDIF.
    ENDDO.

  ENDMETHOD.

  METHOD dequeue_table.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to unlock the table                                         *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    CALL FUNCTION 'DEQUEUE_E_TABLE'
      EXPORTING
        tabname = iv_table_name.

  ENDMETHOD.

  METHOD update_/sttpec/mat_prp.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to Update the standard                                      *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    CLEAR rv_flag.

    CALL FUNCTION 'ZOPS_UPDATE_ADD_MAT_PRP' DESTINATION 'NONE'
      EXPORTING
        it_upload     = it_table
      EXCEPTIONS
        update_failed = 1
        OTHERS        = 2.

    IF sy-subrc IS INITIAL.
      rv_flag = abap_true.
    ENDIF.

  ENDMETHOD.


  METHOD is_update_granted.
**********************************************************************
* DD-Reference: ZDDE-00086622                                        *
* FS-Reference: ZFSE-00086621                                        *
* Description: ATTP attributes upload program                        *
* Method to Check the Authorization Access                            *
**********************************************************************
*Change Log:                                                         *
*                                                                    *
* Who          Date          CR          Text                        *
* KATHASH2     25-May-2026   1100291703  Initial version             *
**********************************************************************
    CONSTANTS: BEGIN OF lc_authobject,
                 id       TYPE xuobject VALUE 'S_TABU_NAM',
                 activity TYPE activ_auth VALUE '02',
                 table    TYPE tabname_auth VALUE 'ZATTP_UPLOAD_REP',
               END OF lc_authobject.

    AUTHORITY-CHECK OBJECT lc_authobject-id
                ID 'ACTVT' FIELD  lc_authobject-activity
                ID 'TABLE' FIELD lc_authobject-table.
    r_result = COND #( WHEN sy-subrc = 0 THEN abap_true ELSE abap_false ).

  ENDMETHOD.

ENDCLASS.
*****************************************************************************************************************************************
**************************************************VALIDATION CLASS***********************************************************************
<img width="979" height="363" alt="image" src="https://github.com/user-attachments/assets/e9dbb539-c40a-45b5-a78c-b11b9d5eb49b" />
*****************************************************************************************************************************************
CLASS zcl_attp_upload_validations DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC .

  PUBLIC SECTION.

    DATA gv_log_handle TYPE balloghndl .
    CONSTANTS gc_msg_id TYPE bal_s_msg-msgid VALUE 'ZFSE_00086621' ##NO_TEXT.
    CONSTANTS gc_msg_typ_err TYPE bal_s_msg-msgty VALUE 'E' ##NO_TEXT.
    CONSTANTS:
      BEGIN OF gc_msg_no,
        gc_msg_004 TYPE bal_s_msg-msgno VALUE '004',
        gc_msg_005 TYPE bal_s_msg-msgno VALUE '005',
        gc_msg_006 TYPE bal_s_msg-msgno VALUE '006',
        gc_msg_007 TYPE bal_s_msg-msgno VALUE '007',
        gc_msg_008 TYPE bal_s_msg-msgno VALUE '008',
        gc_msg_009 TYPE bal_s_msg-msgno VALUE '009',
        gc_msg_010 TYPE bal_s_msg-msgno VALUE '010',
        gc_msg_012 TYPE bal_s_msg-msgno VALUE '012',
        gc_msg_013 TYPE bal_s_msg-msgno VALUE '013',
      END OF gc_msg_no .
    CONSTANTS gc_object TYPE bal_s_log-object VALUE 'ZOPS_ATTP_UPLOAD' ##NO_TEXT.
    CONSTANTS gc_sub_object TYPE bal_s_log-subobject VALUE 'ZOPS_ATTP_UPLOAD_SUB' ##NO_TEXT.

    METHODS validate
      IMPORTING
        !it_tab      TYPE zattp_upload_rep_tt
      EXPORTING
        !et_error    TYPE zattp_upload_err_tt
        !ev_log_flag TYPE boolean .
    METHODS appl_log_create .
    METHODS appl_log_add_msg_error
      IMPORTING
        !i_type       TYPE bal_s_msg-msgty
        !i_id         TYPE bal_s_msg-msgid
        !i_number     TYPE bal_s_msg-msgno
        !i_message_v1 TYPE bal_s_msg-msgv1
        !i_message_v2 TYPE bal_s_msg-msgv2
        !i_message_v3 TYPE bal_s_msg-msgv3
        !i_message_v4 TYPE bal_s_msg-msgv4 .
    METHODS appl_log_save_msg .
protected section.
private section.

  data GC_PROG_NAME type BAL_S_LOG-ALPROG value 'ZCL_ATTP_UPLOAD_VALIDATIONS' ##NO_TEXT.
ENDCLASS.



CLASS ZCL_ATTP_UPLOAD_VALIDATIONS IMPLEMENTATION.


  METHOD appl_log_add_msg_error.
*-----------------------------------------------------------------------
*Development ID:  ZDDE-00086622                                        *
*Functional Spec: ZFSE-00086621                                        *
*Description:  To Message in Application Log                           *
*-----------------------------------------------------------------------
*Change Log:                                                           *
*----------------------------------------------------------------------*
* Who       Date           CR            Text                          *
* KATHASH2  29-May-2026    1100291703    Initial Development           *
*----------------------------------------------------------------------*
    DATA: ls_msg  TYPE bal_s_msg.

    CLEAR ls_msg.
    ls_msg-msgty = i_type.
    ls_msg-msgid = i_id.
    ls_msg-msgno = i_number.
    ls_msg-msgv1 = i_message_v1.
    ls_msg-msgv2 = i_message_v2.
    ls_msg-msgv3 = i_message_v3.
    ls_msg-msgv4 = i_message_v4.

    CALL FUNCTION 'BAL_LOG_MSG_ADD'
      EXPORTING
        i_log_handle     = gv_log_handle
        i_s_msg          = ls_msg
      EXCEPTIONS
        log_not_found    = 1
        msg_inconsistent = 2
        log_is_full      = 3
        OTHERS           = 4.

    IF sy-subrc <> 0.
      CLEAR ls_msg.
    ENDIF.

  ENDMETHOD.


  METHOD appl_log_create.
*-----------------------------------------------------------------------
*Development ID:  ZDDE-00086622                                        *
*Functional Spec: ZFSE-00086621                                        *
*Description:  To Create Application LOG handle                        *
*-----------------------------------------------------------------------
*Change Log:                                                           *
*----------------------------------------------------------------------*
* Who       Date           CR            Text                          *
* KATHASH2  29-May-2026    1100291703    Initial Development           *
*----------------------------------------------------------------------*
    DATA: ls_log TYPE bal_s_log.

    ls_log = VALUE #( object    = gc_object
                      subobject = gc_sub_object
                      aluser    = cl_fdt_obj_system_variables=>get_current_user( )
                      alprog    = gc_prog_name
                      aldate    = cl_fdt_obj_system_variables=>get_current_date( )
                      altime    = cl_fdt_obj_system_variables=>get_current_time( ) ).

    CALL FUNCTION 'BAL_LOG_CREATE'
      EXPORTING
        i_s_log                 = ls_log
      IMPORTING
        e_log_handle            = gv_log_handle
      EXCEPTIONS
        log_header_inconsistent = 1
        OTHERS                  = 2.
    IF sy-subrc <> 0.
      CLEAR: gv_log_handle.
    ENDIF.
  ENDMETHOD.


  METHOD appl_log_save_msg.
*-----------------------------------------------------------------------
*Development ID:  ZDDE-00086622                                        *
*Functional Spec: ZFSE-00086621                                        *
*Description:  To Dave Application Log                                 *
*-----------------------------------------------------------------------
*Change Log:                                                           *
*----------------------------------------------------------------------*
* Who       Date           CR            Text                          *
* KATHASH2  29-May-2026    1100291703    Initial Development           *
*----------------------------------------------------------------------*
    DATA: lt_log_handle TYPE bal_t_logh.

    INSERT gv_log_handle INTO TABLE lt_log_handle.

    CALL FUNCTION 'BAL_DB_SAVE'
      EXPORTING
        i_client         = sy-mandt
        i_save_all       = abap_true
        i_t_log_handle   = lt_log_handle
      EXCEPTIONS
        log_not_found    = 1
        save_not_allowed = 2
        numbering_error  = 3
        OTHERS           = 4.
    IF sy-subrc <> 0.
      CLEAR lt_log_handle[].
    ENDIF.

  ENDMETHOD.


  METHOD validate.
*-----------------------------------------------------------------------
*Development ID:  ZDDE-00086622                                        *
*Functional Spec: ZFSE-00086621                                        *
*Description:  Validate the Excel Entries                              *
*-----------------------------------------------------------------------
*Change Log:                                                           *
*----------------------------------------------------------------------*
* Who       Date           CR            Text                          *
* KATHASH2  29-May-2026    1100291703    Initial Development           *
*----------------------------------------------------------------------*
    DATA: lt_data_temp TYPE STANDARD TABLE OF zattp_upload_rep_st WITH EMPTY KEY,
          ls_error     TYPE zattp_upload_err,
          lr_ean       TYPE RANGE OF ean11,
          lv_gtin_in   TYPE /sttpec/e_gs1_gtin,
          lv_msg       TYPE char256.
    CLEAR : et_error.

* To Create the Log Handle
    me->appl_log_create( ).

    IF it_tab[] IS INITIAL.
** To Update the Application Log
      me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                  i_id         = gc_msg_id
                                  i_number     = gc_msg_no-gc_msg_007
                                  i_message_v1 = ''
                                  i_message_v2 = ''
                                  i_message_v3 = ''
                                  i_message_v4 = '' ).
      DATA(lv_log_flag) = abap_true.
    ELSE.
      lt_data_temp[] = it_tab[].
** To Check Duplicate in Excel Entries. If found pass throw error and restrict to upload the entries
      SORT lt_data_temp BY /sttpec/gtin /sttpec/e_pr_rel_country z_attribute.
      LOOP AT lt_data_temp ASSIGNING FIELD-SYMBOL(<lfs_dupl_data>) FROM 2.
        DATA(ls_prev) = lt_data_temp[ sy-tabix - 1 ].
        MOVE-CORRESPONDING <lfs_dupl_data> TO ls_error.
        IF <lfs_dupl_data>-/sttpec/gtin = ls_prev-/sttpec/gtin AND
           <lfs_dupl_data>-/sttpec/e_pr_rel_country = ls_prev-/sttpec/e_pr_rel_country AND
           <lfs_dupl_data>-z_attribute = ls_prev-z_attribute.
          MESSAGE ID gc_msg_id TYPE gc_msg_typ_err NUMBER gc_msg_no-gc_msg_005 INTO lv_msg.
          ls_error-status = gc_msg_typ_err.
          ls_error-error = lv_msg.
          APPEND ls_error TO et_error.
          CLEAR: lv_msg.
** To Update the Application Log
          me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                      i_id         = gc_msg_id
                                      i_number     = gc_msg_no-gc_msg_009
                                      i_message_v1 = CONV #( <lfs_dupl_data>-/sttpec/gtin )
                                      i_message_v2 = ''
                                      i_message_v3 = ''
                                      i_message_v4 = '' ).
          CONTINUE.
        ENDIF.
      ENDLOOP.
      IF et_error[] IS INITIAL.
        SELECT /sttpec/e_pr_rel_country,
               zz_attributes
              FROM zcntry_attp_prp
              INTO TABLE @DATA(lt_country)
              WHERE zz_attp_upload = @abap_true
              ORDER BY PRIMARY KEY.

        SELECT a~/sttpec/gtin,
               a~/sttpec/e_pr_rel_country,
               a~z_attribute,
               a~z_attribute_value
          FROM zattp_upload_rep AS a
          INNER JOIN @lt_data_temp AS b ON a~/sttpec/gtin = b~/sttpec/gtin
          INTO TABLE @DATA(lt_gtin).

        LOOP AT lt_data_temp ASSIGNING FIELD-SYMBOL(<lfs_data_gtin>).
          CALL FUNCTION 'CONVERSION_EXIT_EAN11_INPUT'
            EXPORTING
              input  = <lfs_data_gtin>-/sttpec/gtin
            IMPORTING
              output = <lfs_data_gtin>-/sttpec/gtin.

          IF <lfs_data_gtin>-/sttpec/gtin IS NOT INITIAL.
            APPEND VALUE #( sign = if_fsbp_const_range=>sign_include
                            option = if_fsbp_const_range=>option_equal
                            low = <lfs_data_gtin>-/sttpec/gtin ) TO lr_ean.
          ENDIF.
        ENDLOOP.

** Fetching EAN11 from MEAN table for GTIN Validation
        SELECT ean11
        FROM mean AS a
        WHERE a~ean11 IN @lr_ean
        INTO TABLE @DATA(lt_ean).

        DATA(lv_user) = cl_fdt_obj_system_variables=>get_current_user( ).
        DATA(lv_time) = cl_fdt_obj_system_variables=>get_current_time( ).

        LOOP AT it_tab ASSIGNING FIELD-SYMBOL(<lfs_tab_conv>).
          CLEAR: ls_error.
          MOVE-CORRESPONDING <lfs_tab_conv> TO ls_error.
          ls_error-createdby = lv_user.
          ls_error-createdon = lv_time.

** Validation For country has upload relevant
          DATA(lv_country) = VALUE #( lt_country[ /sttpec/e_pr_rel_country = <lfs_tab_conv>-/sttpec/e_pr_rel_country ]-/sttpec/e_pr_rel_country OPTIONAL ).
          IF lv_country IS INITIAL.
            MESSAGE ID gc_msg_id TYPE gc_msg_typ_err NUMBER gc_msg_no-gc_msg_004
            WITH lv_country INTO lv_msg.
            ls_error-status = gc_msg_typ_err.
            ls_error-error = lv_msg.
            APPEND ls_error TO et_error.
            CLEAR: lv_msg.
** To Update the Application Log
            me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                        i_id         = gc_msg_id
                                        i_number     = gc_msg_no-gc_msg_008
                                        i_message_v1 = CONV #( <lfs_tab_conv>-/sttpec/gtin )
                                        i_message_v2 = CONV #( <lfs_tab_conv>-/sttpec/e_pr_rel_country )
                                        i_message_v3 = ''
                                        i_message_v4 = '' ).
            CONTINUE.
          ENDIF.

** Validation on valid GTIN values from upload file
          lv_gtin_in = <lfs_tab_conv>-/sttpec/gtin.
          CALL FUNCTION 'CONVERSION_EXIT_EAN11_INPUT'
            EXPORTING
              input  = lv_gtin_in
            IMPORTING
              output = lv_gtin_in.

          DATA(lv_inv_ean) = VALUE #( lt_ean[ ean11 = lv_gtin_in ]-ean11 OPTIONAL ).
          IF lv_inv_ean IS INITIAL.
            MESSAGE ID gc_msg_id TYPE gc_msg_typ_err NUMBER gc_msg_no-gc_msg_012 INTO lv_msg.
            ls_error-status = gc_msg_typ_err.
            ls_error-error = lv_msg.
            APPEND ls_error TO et_error.
            CLEAR: lv_msg,ls_error.
** To Update the Application Log
            me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                        i_id         = gc_msg_id
                                        i_number     = gc_msg_no-gc_msg_013
                                        i_message_v1 = CONV #( lv_gtin_in )
                                        i_message_v2 = CONV #( <lfs_tab_conv>-/sttpec/e_pr_rel_country )
                                        i_message_v3 = ''
                                        i_message_v4 = '' ).
            CONTINUE.
          ENDIF.

** Validation to check GTIN is not duplicate
          IF line_exists( lt_gtin[ /sttpec/e_pr_rel_country = <lfs_tab_conv>-/sttpec/e_pr_rel_country
                                   /sttpec/gtin = <lfs_tab_conv>-/sttpec/gtin
                                   z_attribute = <lfs_tab_conv>-z_attribute
                                   z_attribute_value = <lfs_tab_conv>-z_attribute_value ] ).
            MESSAGE ID gc_msg_id TYPE gc_msg_typ_err NUMBER gc_msg_no-gc_msg_005 INTO lv_msg.
            ls_error-status = gc_msg_typ_err.
            ls_error-error = lv_msg.
            APPEND ls_error TO et_error.
            CLEAR: lv_msg.
** To Update the Application Log
            me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                        i_id         = gc_msg_id
                                        i_number     = gc_msg_no-gc_msg_009
                                        i_message_v1 = CONV #( <lfs_tab_conv>-/sttpec/gtin )
                                        i_message_v2 = ''
                                        i_message_v3 = ''
                                        i_message_v4 = '' ).
            CONTINUE.
          ENDIF.

** Validation to check Attribute has upload relevant
          DATA(lv_attribute) = VALUE #( lt_country[ zz_attributes = <lfs_tab_conv>-z_attribute ]-zz_attributes OPTIONAL ).
          IF lv_attribute IS INITIAL.
            MESSAGE ID gc_msg_id TYPE gc_msg_typ_err NUMBER gc_msg_no-gc_msg_006
            WITH lv_attribute INTO lv_msg.
            ls_error-status = gc_msg_typ_err.
            ls_error-error = lv_msg.
            APPEND ls_error TO et_error.
            CLEAR: lv_msg.
** To Update the Application Log
            me->appl_log_add_msg_error( i_type       = gc_msg_typ_err
                                        i_id         = gc_msg_id
                                        i_number     = gc_msg_no-gc_msg_010
                                        i_message_v1 = CONV #( <lfs_tab_conv>-/sttpec/gtin )
                                        i_message_v2 = CONV #( <lfs_tab_conv>-z_attribute )
                                        i_message_v3 = ''
                                        i_message_v4 = '' ).
            CONTINUE.
          ENDIF.
        ENDLOOP.
      ENDIF.
    ENDIF.

    IF lines( et_error ) > 0 OR lv_log_flag IS NOT INITIAL.
      me->appl_log_save_msg( ).
    ENDIF.
    ev_log_flag = lv_log_flag.
  ENDMETHOD.
ENDCLASS.
*******************************************************************************************************************************

