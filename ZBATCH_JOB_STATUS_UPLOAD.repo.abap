*&---------------------------------------------------------------------*
*& Report ZBATCH_JOB_STATUS_UPLOAD
*&---------------------------------------------------------------------*
*& Cutover tool: suspend and release background jobs.
**&  1. Excel list (selective): SUSPEND / RELEASE per row --
**&     (BP_JOB_SELECT + BP_JOB_MODIFY derelease / release) --
**&  2. Release jobs this program suspended (selective, from log) --
**&  3. Suspend all released jobs:   SUBMIT BTCTRNS1 --
**&  4. Release all suspended jobs:  SUBMIT BTCTRNS2 --
*&  1. Excel list: SUSPEND rows (exact name or pattern with *) and RELEASE rows (exact names only)
*&  2. Release jobs by exact name (Scheduled or suspended Z jobs, no log needed)
*&  3. Suspend all released jobs:   SUBMIT BTCTRNS1
*&  4. Release all suspended jobs:  SUBMIT BTCTRNS2
*& Release start condition: future start kept; periodic past start moved forward by whole periods; other past/missing start skipped for manual decision.
*& Every change is logged in ZBTCTRNS_LOG.
*& Test run (P_TEST = 'X') changes nothing and writes no log.
*&---------------------------------------------------------------------*
REPORT zbatch_job_status_upload.
" Standard background-processing constants (opcodes)
INCLUDE lbtchdef.

TABLES sscrfields.

DATA gv_jobname TYPE btcjob.

" -----------------------------------------------------------------------
" Selection screen
" -----------------------------------------------------------------------
SELECTION-SCREEN BEGIN OF BLOCK b_act WITH FRAME TITLE text-b01.
PARAMETERS:
  rb_xls   RADIOBUTTON GROUP act DEFAULT 'X' USER-COMMAND act,
  rb_xlsus RADIOBUTTON GROUP act, "
  rb_rsel  RADIOBUTTON GROUP act,
  rb_sall  RADIOBUTTON GROUP act,
  rb_rall  RADIOBUTTON GROUP act.
SELECTION-SCREEN END OF BLOCK b_act.

SELECTION-SCREEN BEGIN OF BLOCK b_fil WITH FRAME TITLE text-b02.
PARAMETERS p_file TYPE c LENGTH 255 LOWER CASE MODIF ID fil.
SELECTION-SCREEN PUSHBUTTON /1(40) pb_tmpl USER-COMMAND tmpl MODIF ID fil.
SELECTION-SCREEN END OF BLOCK b_fil.

SELECTION-SCREEN BEGIN OF BLOCK b_sel WITH FRAME TITLE text-b03.
SELECT-OPTIONS s_rjob FOR gv_jobname MODIF ID rel.
SELECT-OPTIONS s_excl FOR gv_jobname MODIF ID sel.
PARAMETERS p_user TYPE btcsdlnm MODIF ID sel.
SELECTION-SCREEN END OF BLOCK b_sel.

SELECTION-SCREEN BEGIN OF BLOCK b_opt WITH FRAME TITLE text-b04.
PARAMETERS p_test AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN END OF BLOCK b_opt.

" -----------------------------------------------------------------------
" Types and constants
" -----------------------------------------------------------------------
TYPES ty_action TYPE c LENGTH 4.
TYPES ty_mode   TYPE c LENGTH 3.
TYPES ty_method TYPE c LENGTH 10.
TYPES ty_req    TYPE c LENGTH 7.
TYPES ty_res    TYPE c LENGTH 10.
TYPES ty_msg    TYPE c LENGTH 200.
TYPES ty_secs   TYPE p LENGTH 12 DECIMALS 0.
TYPES ty_r_job  TYPE RANGE OF btcjob.
TYPES tt_job    TYPE STANDARD TABLE OF tbtcjob WITH DEFAULT KEY.
TYPES: BEGIN OF ty_xls_row,
         row_no  TYPE i,
         jobname TYPE string,
         status  TYPE string,
       END OF ty_xls_row,
       tt_xls_row TYPE STANDARD TABLE OF ty_xls_row WITH DEFAULT KEY.
TYPES: BEGIN OF ty_reject,
         row_no  TYPE i,
         jobname TYPE string,
         action  TYPE string,
         message TYPE ty_msg,
       END OF ty_reject,
       tt_reject TYPE STANDARD TABLE OF ty_reject WITH DEFAULT KEY.
TYPES tt_name TYPE SORTED TABLE OF btcjob WITH UNIQUE KEY table_line.
TYPES: BEGIN OF ty_result,
         icon       TYPE icon_d,
         row_no     TYPE i,
         jobname    TYPE btcjob,
         jobcount   TYPE btcjobcnt,
         old_status TYPE btcstatus,
         new_status TYPE btcstatus, "
         req_status TYPE ty_req,
         result     TYPE ty_res,
         message    TYPE ty_msg,
       END OF ty_result,
       tt_result TYPE STANDARD TABLE OF ty_result WITH DEFAULT KEY.
TYPES: BEGIN OF ty_job_key,
         jobname  TYPE btcjob,
         jobcount TYPE btcjobcnt,
       END OF ty_job_key,
       tt_job_key TYPE HASHED TABLE OF ty_job_key
                  WITH UNIQUE KEY jobname jobcount.
TYPES: BEGIN OF ty_tbtco,
         jobname  TYPE btcjob,
         jobcount TYPE btcjobcnt,
         status   TYPE btcstatus,
         sdldate  TYPE tbtco-sdldate,
         sdltime  TYPE tbtco-sdltime,
       END OF ty_tbtco,
       tt_tbtco        TYPE STANDARD TABLE OF ty_tbtco WITH DEFAULT KEY,
       tt_tbtco_sorted TYPE SORTED TABLE OF ty_tbtco
                       WITH UNIQUE KEY jobname jobcount.

CONSTANTS gc_act_susp      TYPE ty_action        VALUE 'SUSP'.
CONSTANTS gc_act_rele      TYPE ty_action        VALUE 'RELE'.
CONSTANTS gc_act_excl      TYPE ty_action        VALUE 'EXCL'.
CONSTANTS gc_act_rej       TYPE ty_action        VALUE 'REJ'.
CONSTANTS gc_mode_sel      TYPE ty_mode          VALUE 'SEL'.
CONSTANTS gc_mode_all      TYPE ty_mode          VALUE 'ALL'.
CONSTANTS gc_meth_mod      TYPE ty_method        VALUE 'MODIFY'.
CONSTANTS gc_meth_trns     TYPE ty_method        VALUE 'BTCTRNS'.
CONSTANTS gc_meth_upg      TYPE ty_method        VALUE 'BP_UPGRADE'. "
CONSTANTS gc_req_susp      TYPE ty_req           VALUE 'SUSPEND'.
CONSTANTS gc_req_rele      TYPE ty_req           VALUE 'RELEASE'.
CONSTANTS gc_req_excl      TYPE ty_req           VALUE 'EXCLUDE'. "
CONSTANTS gc_res_ok        TYPE ty_res           VALUE 'Success'.
CONSTANTS gc_res_skip      TYPE ty_res           VALUE 'Skipped'.
CONSTANTS gc_res_err       TYPE ty_res           VALUE 'Error'.
" Job status values (TBTCO-STATUS)
CONSTANTS gc_st_sched      TYPE btcstatus        VALUE 'P'.
CONSTANTS gc_st_rel        TYPE btcstatus        VALUE 'S'.
CONSTANTS gc_st_susp       TYPE btcstatus        VALUE 'Z'.
CONSTANTS gc_st_ready      TYPE btcstatus        VALUE 'Y'.
CONSTANTS gc_st_active     TYPE btcstatus        VALUE 'R'.
" Start condition types (TBTCSTRT-STARTDTTYP)
CONSTANTS gc_stdt_date     TYPE btcstdttyp       VALUE 'D'.
CONSTANTS gc_stdt_event    TYPE btcstdttyp       VALUE 'E'.
CONSTANTS gc_stdt_after    TYPE btcstdttyp       VALUE 'A'.
CONSTANTS gc_stdt_wday     TYPE btcstdttyp       VALUE 'W'.
CONSTANTS gc_stdt_immed    TYPE btcstdttyp       VALUE 'I'.
" As in function group BTCH (LBTCHTOP): no_date, no_time, immediate_flag
CONSTANTS gc_no_date       TYPE d                VALUE '        '.
CONSTANTS gc_no_time       TYPE t                VALUE '      '.
CONSTANTS gc_immediate     TYPE tbtcjob-jobgroup VALUE '%_IMMEDIATE'.
CONSTANTS gc_evt_endjob    TYPE btceventid       VALUE 'SAP_END_OF_JOB'.
" BP_START_DATE_EDITOR accepts a start time up to 62 minutes late
* gc_late_secs  TYPE i VALUE 3720, --

CONSTANTS gc_reason_manual TYPE string           VALUE 'start time in the past or missing, manual decision required'.
CONSTANTS gc_future_secs   TYPE i                VALUE 60.
" Activities for the custom object ZBTCTRNS (check not active yet)
CONSTANTS gc_actvt_susp    TYPE activ_auth       VALUE '05'.
CONSTANTS gc_actvt_rele    TYPE activ_auth       VALUE '43'.
" Exceptions of BP_JOB_MODIFY, in the order used in CALL FUNCTION
" (three parts: a text literal is limited to 255 characters)
CONSTANTS gc_modify_exc_1  TYPE string           VALUE 'NOTHING_TO_DO,CANT_DERELEASE_JOB,CANT_ENQ_JOB,CANT_READ_JOBDATA,' &
            'CANT_RELEASE_JOB,CANT_SET_JOBSTATUS_IN_DB,' &
            'CANT_START_JOB_IMMEDIATELY,CANT_UPDATE_JOBDATA,' &
            'EVENTCNT_GENERATION_ERROR,INVALID_DIALOG_TYPE,'.
CONSTANTS gc_modify_exc_2  TYPE string           VALUE 'INVALID_NEW_JOBDATA,INVALID_NEW_JOBSTATUS,INVALID_OPCODE,' &
            'INVALID_STARTDATE,JOB_EDIT_FAILED,JOB_MODIFY_CANCELED,' &
            'JOB_NOT_MODIFIABLE_ANYMORE,NO_BATCH_ON_TARGET_HOST,' &
            'NO_BATCH_SERVER_FOUND,'.
CONSTANTS gc_modify_exc_3  TYPE string           VALUE 'NO_BATCH_WP_FOR_JOBCLASS,' &
            'NO_MODIFY_PRIVILEGE_GIVEN,NO_RELEASE_PRIVILEGE_GIVEN,' &
            'NO_STARTDATE_NO_RELEASE,TARGET_HOST_NOT_DEFINED,' &
            'TGT_HOST_CHK_HAS_FAILED,INVALID_TARGETGROUP,CONFLICTING_TARGETS'.

" -----------------------------------------------------------------------
" Exception class
" -----------------------------------------------------------------------
CLASS lcx_error DEFINITION INHERITING FROM cx_static_check FINAL.
  PUBLIC SECTION.
    METHODS constructor IMPORTING iv_text TYPE string.
    METHODS get_text REDEFINITION.

  PRIVATE SECTION.
    DATA mv_text TYPE string.
ENDCLASS.

CLASS lcx_error IMPLEMENTATION.
  METHOD constructor.
    super->constructor( ).
    mv_text = iv_text.
  ENDMETHOD.

  METHOD get_text.
    result = mv_text.
  ENDMETHOD.
ENDCLASS.

" -----------------------------------------------------------------------
" Excel upload, F4 help and template download
" -----------------------------------------------------------------------
CLASS lcl_excel DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS f4_file CHANGING cv_file TYPE clike.

    CLASS-METHODS read IMPORTING iv_file        TYPE string
                       RETURNING VALUE(rt_rows) TYPE tt_xls_row
                       RAISING   lcx_error.

*      download_template. --

    CLASS-METHODS download_template IMPORTING iv_susp TYPE abap_bool DEFAULT abap_false.

    CLASS-METHODS read_excel_suspend IMPORTING iv_file     TYPE string
                                     EXPORTING et_rows     TYPE tt_xls_row
                                               et_rejected TYPE tt_reject
                                     RAISING   lcx_error.

  PRIVATE SECTION.
    CLASS-METHODS to_xstring IMPORTING iv_text        TYPE string
                             RETURNING VALUE(rv_xstr) TYPE xstring.
ENDCLASS.

CLASS lcl_excel IMPLEMENTATION.
  METHOD f4_file.
    DATA lt_files  TYPE filetable.
    DATA lv_rc     TYPE i.
    DATA lv_action TYPE i.

    cl_gui_frontend_services=>file_open_dialog( EXPORTING  window_title            = `Select Excel file`
                                                           default_extension       = `xlsx`
                                                           file_filter             = `Excel workbook (*.xlsx)|*.xlsx`
                                                CHANGING   file_table              = lt_files
                                                           rc                      = lv_rc
                                                           user_action             = lv_action
                                                EXCEPTIONS file_open_dialog_failed = 1
                                                           cntl_error              = 2
                                                           error_no_gui            = 3
                                                           not_supported_by_gui    = 4
                                                           OTHERS                  = 5 ).
    IF sy-subrc <> 0.
      MESSAGE 'The file dialog could not be opened'(m02) TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.
    IF lv_action = cl_gui_frontend_services=>action_ok AND lv_rc > 0.
      READ TABLE lt_files INTO DATA(ls_file) INDEX 1.
      IF sy-subrc = 0.
        cv_file = ls_file-filename.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD read.
    DATA lt_bin    TYPE solix_tab.
    DATA lv_length TYPE i.
    DATA lv_rc     TYPE i.
    DATA lv_xdoc   TYPE xstring.
    DATA lo_excel  TYPE REF TO cl_fdt_xl_spreadsheet.
    DATA lt_sheets TYPE if_fdt_doc_spreadsheet=>t_worksheet_names.
    DATA lr_sheet  TYPE REF TO data.
    FIELD-SYMBOLS <lt_sheet> TYPE STANDARD TABLE.
    FIELD-SYMBOLS <ls_line>  TYPE any.
    FIELD-SYMBOLS <lv_col_a> TYPE any.
    FIELD-SYMBOLS <lv_col_b> TYPE any.

    IF iv_file IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING
          iv_text = `Enter the path of the Excel file`.
    ENDIF.

    cl_gui_frontend_services=>gui_upload( EXPORTING  filename                = iv_file
                                                     filetype                = 'BIN'
                                          IMPORTING  filelength              = lv_length
                                          CHANGING   data_tab                = lt_bin
                                          EXCEPTIONS file_open_error         = 1
                                                     file_read_error         = 2
                                                     no_batch                = 3
                                                     gui_refuse_filetransfer = 4
                                                     invalid_type            = 5
                                                     no_authority            = 6
                                                     unknown_error           = 7
                                                     bad_data_format         = 8
                                                     header_not_allowed      = 9
                                                     separator_not_allowed   = 10
                                                     header_too_long         = 11
                                                     unknown_dp_error        = 12
                                                     access_denied           = 13
                                                     dp_out_of_memory        = 14
                                                     disk_full               = 15
                                                     dp_timeout              = 16
                                                     not_supported_by_gui    = 17
                                                     error_no_gui            = 18
                                                     OTHERS                  = 19 ).
    lv_rc = sy-subrc.
    IF lv_rc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING
          iv_text = |The file { iv_file } could not be read (GUI_UPLOAD return code { lv_rc })|.
    ENDIF.
    IF lv_length <= 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING
          iv_text = `The Excel file is empty`.
    ENDIF.

    " Any parser problem (not an .xlsx, damaged file, ...) becomes a
    " message instead of a dump.
    TRY.
        lv_xdoc = cl_bcs_convert=>solix_to_xstring( it_solix = lt_bin
                                                    iv_size  = lv_length ).
        lo_excel = NEW #( document_name = iv_file
                          xdocument     = lv_xdoc ).
        lo_excel->if_fdt_doc_spreadsheet~get_worksheet_names( IMPORTING worksheet_names = lt_sheets ).
        IF lt_sheets IS NOT INITIAL.
          lr_sheet = lo_excel->if_fdt_doc_spreadsheet~get_itab_from_worksheet( lt_sheets[ 1 ] ).
        ENDIF.
      CATCH cx_root INTO DATA(lx_root).
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING
            iv_text = |The file is not a readable .xlsx file: { lx_root->get_text( ) }|.
    ENDTRY.
    IF lr_sheet IS NOT BOUND.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING
          iv_text = `The Excel file contains no worksheet`.
    ENDIF.
    ASSIGN lr_sheet->* TO <lt_sheet>.
    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING
          iv_text = `The worksheet could not be read`.
    ENDIF.

    LOOP AT <lt_sheet> ASSIGNING <ls_line>.
      DATA(lv_row_no) = sy-tabix.
      IF lv_row_no = 1.
        CONTINUE.                                 " header row
      ENDIF.
      UNASSIGN: <lv_col_a>, <lv_col_b>.
      ASSIGN COMPONENT 1 OF STRUCTURE <ls_line> TO <lv_col_a>.
      ASSIGN COMPONENT 2 OF STRUCTURE <ls_line> TO <lv_col_b>.
      DATA(ls_row) = VALUE ty_xls_row( row_no = lv_row_no ).
      IF <lv_col_a> IS ASSIGNED.
        ls_row-jobname = <lv_col_a>.
      ENDIF.
      IF <lv_col_b> IS ASSIGNED.
        ls_row-status = <lv_col_b>.
      ENDIF.
      ls_row-jobname = to_upper( condense( val = ls_row-jobname ) ).
      ls_row-status  = to_upper( condense( val = ls_row-status ) ).
      IF ls_row-jobname IS INITIAL AND ls_row-status IS INITIAL.
        CONTINUE.                                 " blank row
      ENDIF.
      APPEND ls_row TO rt_rows.
    ENDLOOP.
  ENDMETHOD.

  METHOD read_excel_suspend.
    TYPES: BEGIN OF ty_cnt,
             jobname TYPE string,
             cnt     TYPE i,
           END OF ty_cnt.
    DATA lt_cnt TYPE HASHED TABLE OF ty_cnt WITH UNIQUE KEY jobname.

    CLEAR: et_rows,
           et_rejected.

    DATA(lt_all) = read( iv_file ).          " may raise lcx_error (bad file)
    LOOP AT lt_all INTO DATA(ls_count) WHERE jobname IS NOT INITIAL.
      COLLECT VALUE ty_cnt( jobname = ls_count-jobname
                            cnt     = 1 ) INTO lt_cnt.
    ENDLOOP.

    LOOP AT lt_all INTO DATA(ls_row).
      DATA(lv_msg) = VALUE ty_msg( ).
      IF ls_row-jobname IS INITIAL.
        lv_msg = `JOBNAME is empty`.
      ELSEIF strlen( ls_row-jobname ) > 32.
        lv_msg = |JOBNAME { ls_row-jobname } is longer than 32 characters|.
      ELSEIF ls_row-jobname CA '*+'.
        lv_msg = `Patterns are not allowed; enter the exact job name`.
      ELSEIF     ls_row-status <> gc_req_susp AND ls_row-status <> gc_req_excl
             AND ls_row-status <> gc_req_rele.
        lv_msg = |Unknown action '{ ls_row-status }'; use SUSPEND, EXCLUDE or RELEASE|.
      ELSE.
        READ TABLE lt_cnt INTO DATA(ls_c) WITH TABLE KEY jobname = ls_row-jobname.
        IF sy-subrc = 0 AND ls_c-cnt > 1.
          lv_msg = |Duplicate job name ({ ls_c-cnt } rows in the file); all its rows are rejected|.
        ENDIF.
      ENDIF.
      IF lv_msg IS INITIAL.
        APPEND ls_row TO et_rows.
      ELSE.
        APPEND VALUE #( row_no  = ls_row-row_no
                        jobname = ls_row-jobname
                        action  = ls_row-status
                        message = lv_msg ) TO et_rejected.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD download_template.
    DATA lv_name   TYPE string.
    DATA lv_path   TYPE string.
    DATA lv_full   TYPE string.
    DATA lv_action TYPE i.
    DATA lt_bin    TYPE solix_tab.

    cl_gui_frontend_services=>file_save_dialog( EXPORTING  window_title         = `Save Excel template`
                                                           default_extension    = `xlsx`
                                                           default_file_name    = `ZBATCH_JOB_STATUS_TEMPLATE.xlsx`
                                                           file_filter          = `Excel workbook (*.xlsx)|*.xlsx`
                                                CHANGING   filename             = lv_name
                                                           path                 = lv_path
                                                           fullpath             = lv_full
                                                           user_action          = lv_action
                                                EXCEPTIONS cntl_error           = 1
                                                           error_no_gui         = 2
                                                           not_supported_by_gui = 3
                                                           OTHERS               = 4 ).
    IF sy-subrc <> 0.
      MESSAGE 'The save dialog could not be opened'(m01) TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.
    IF lv_action <> cl_gui_frontend_services=>action_ok OR lv_full IS INITIAL.
      RETURN.
    ENDIF.

    " Minimal Office Open XML workbook, built with CL_ABAP_ZIP
    DATA(lv_head)    = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.
    DATA(lv_ns_rel)  = `http://schemas.openxmlformats.org/package/2006/relationships`.
    DATA(lv_ns_doc)  = `http://schemas.openxmlformats.org/officeDocument/2006/relationships`.
    DATA(lv_ns_main) = `http://schemas.openxmlformats.org/spreadsheetml/2006/main`.
    DATA(lv_ct)      = `application/vnd.openxmlformats-officedocument.spreadsheetml`.

    DATA(lv_types) = lv_head &&
      |<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">| &&
      |<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>| &&
      |<Default Extension="xml" ContentType="application/xml"/>| &&
      |<Override PartName="/xl/workbook.xml" ContentType="{ lv_ct }.sheet.main+xml"/>| &&
      |<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ lv_ct }.worksheet+xml"/>| &&
      |</Types>|.
    DATA(lv_rels) = lv_head &&
      |<Relationships xmlns="{ lv_ns_rel }">| &&
      |<Relationship Id="rId1" Type="{ lv_ns_doc }/officeDocument" Target="xl/workbook.xml"/>| &&
      |</Relationships>|.
    DATA(lv_workbook) = lv_head &&
      |<workbook xmlns="{ lv_ns_main }" xmlns:r="{ lv_ns_doc }">| &&
      |<sheets><sheet name="Jobs" sheetId="1" r:id="rId1"/></sheets></workbook>|.
    DATA(lv_wb_rels) = lv_head &&
      |<Relationships xmlns="{ lv_ns_rel }">| &&
      |<Relationship Id="rId1" Type="{ lv_ns_doc }/worksheet" Target="worksheets/sheet1.xml"/>| &&
      |</Relationships>|.

    DATA lv_sheet TYPE string.
    IF iv_susp = abap_true.
      lv_sheet = lv_head &&
        |<worksheet xmlns="{ lv_ns_main }"><sheetData>| &&
        |<row r="1"><c r="A1" t="inlineStr"><is><t>JOBNAME</t></is></c>| &&
        |<c r="B1" t="inlineStr"><is><t>ACTION</t></is></c></row>| &&
        |<row r="2"><c r="A2" t="inlineStr"><is><t>ZEXAMPLE_JOB_01</t></is></c>| &&
        |<c r="B2" t="inlineStr"><is><t>SUSPEND</t></is></c></row>| &&
        |<row r="3"><c r="A3" t="inlineStr"><is><t>ZEXAMPLE_JOB_02</t></is></c>| &&
        |<c r="B3" t="inlineStr"><is><t>EXCLUDE</t></is></c></row>| &&
        |<row r="4"><c r="A4" t="inlineStr"><is><t>ZEXAMPLE_JOB_03</t></is></c>| &&
        |<c r="B4" t="inlineStr"><is><t>RELEASE</t></is></c></row>| &&
        |</sheetData></worksheet>|.
    ELSE.
      lv_sheet = lv_head &&

      |<worksheet xmlns="{ lv_ns_main }"><sheetData>| &&
      |<row r="1"><c r="A1" t="inlineStr"><is><t>JOBNAME</t></is></c>| &&
      |<c r="B1" t="inlineStr"><is><t>STATUS</t></is></c></row>| &&
      |<row r="2"><c r="A2" t="inlineStr"><is><t>ZEXAMPLE_JOB_01</t></is></c>| &&
      |<c r="B2" t="inlineStr"><is><t>SUSPEND</t></is></c></row>| &&
      |<row r="3"><c r="A3" t="inlineStr"><is><t>ZEXAMPLE_JOB_02</t></is></c>| && "
      |<c r="B3" t="inlineStr"><is><t>RELEASE</t></is></c></row>| &&
      |</sheetData></worksheet>|.
    ENDIF.

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->add( name    = `[Content_Types].xml`
                 content = to_xstring( lv_types ) ).
    lo_zip->add( name    = `_rels/.rels`
                 content = to_xstring( lv_rels ) ).
    lo_zip->add( name    = `xl/workbook.xml`
                 content = to_xstring( lv_workbook ) ).
    lo_zip->add( name    = `xl/_rels/workbook.xml.rels`
                 content = to_xstring( lv_wb_rels ) ).
    lo_zip->add( name    = `xl/worksheets/sheet1.xml`
                 content = to_xstring( lv_sheet ) ).
    DATA(lv_xlsx) = lo_zip->save( ).
    DATA(lv_size) = xstrlen( lv_xlsx ).
    lt_bin = cl_bcs_convert=>xstring_to_solix( iv_xstring = lv_xlsx ).

    cl_gui_frontend_services=>gui_download( EXPORTING  bin_filesize            = lv_size
                                                       filename                = lv_full
                                                       filetype                = 'BIN'
                                            CHANGING   data_tab                = lt_bin
                                            EXCEPTIONS file_write_error        = 1
                                                       no_batch                = 2
                                                       gui_refuse_filetransfer = 3
                                                       invalid_type            = 4
                                                       no_authority            = 5
                                                       unknown_error           = 6
                                                       header_not_allowed      = 7
                                                       separator_not_allowed   = 8
                                                       filesize_not_allowed    = 9
                                                       header_too_long         = 10
                                                       dp_error_create         = 11
                                                       dp_error_send           = 12
                                                       dp_error_write          = 13
                                                       unknown_dp_error        = 14
                                                       access_denied           = 15
                                                       dp_out_of_memory        = 16
                                                       disk_full               = 17
                                                       dp_timeout              = 18
                                                       file_not_found          = 19
                                                       dataprovider_exception  = 20
                                                       control_flush_error     = 21
                                                       not_supported_by_gui    = 22
                                                       error_no_gui            = 23
                                                       OTHERS                  = 24 ).
    IF sy-subrc <> 0.
      MESSAGE |The template could not be saved (GUI_DOWNLOAD return code { sy-subrc })|
              TYPE 'S' DISPLAY LIKE 'E'.
    ELSE.
      MESSAGE |Template saved to { lv_full }| TYPE 'S'.
    ENDIF.
  ENDMETHOD.

  METHOD to_xstring.
    TRY.
        rv_xstr = cl_abap_codepage=>convert_to( source   = iv_text
                                                codepage = `UTF-8` ).
      CATCH cx_root.
        CLEAR rv_xstr.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.

" -----------------------------------------------------------------------
" Job service: selection, checks, status change, log
" -----------------------------------------------------------------------
CLASS lcl_job_service DEFINITION FINAL.
  PUBLIC SECTION.
    DATA mt_result         TYPE tt_result   READ-ONLY.
    DATA mv_run_id         TYPE sysuuid_c32 READ-ONLY.
    DATA mv_test           TYPE abap_bool   READ-ONLY.
    DATA mv_program_output TYPE string      READ-ONLY.

    METHODS constructor IMPORTING iv_test TYPE abap_bool
                                  iv_user TYPE btcsdlnm
                                  it_excl TYPE ty_r_job
                                  it_rjob TYPE ty_r_job.

    METHODS check_authority IMPORTING iv_actvt TYPE activ_auth
                                      iv_scope TYPE ty_mode
                            RAISING   lcx_error.

    METHODS process_excel IMPORTING it_rows TYPE tt_xls_row.

    METHODS process_excel_suspend IMPORTING it_rows     TYPE tt_xls_row
                                            it_rejected TYPE tt_reject
                                  RAISING   lcx_error.

    METHODS release_by_name_list.
    METHODS suspend_all.
    METHODS release_all.

  PRIVATE SECTION.
    DATA mv_user     TYPE btcsdlnm.
    DATA mt_excl     TYPE ty_r_job.
    DATA mt_rjob     TYPE ty_r_job.
    DATA mt_done     TYPE tt_job_key.
    DATA mt_done_rel TYPE tt_job_key.

    METHODS select_jobs IMPORTING iv_pattern     TYPE btcjob
                                  iv_status      TYPE btcstatus
                        RETURNING VALUE(rt_jobs) TYPE tt_job
                        RAISING   lcx_error.

    METHODS skip_reason IMPORTING is_job           TYPE tbtcjob
                        RETURNING VALUE(rv_reason) TYPE string.

    METHODS read_job IMPORTING iv_jobname  TYPE btcjob
                               iv_jobcount TYPE btcjobcnt
                     EXPORTING es_head     TYPE tbtcjob
                               ev_error    TYPE string.

    METHODS job_status IMPORTING iv_jobname       TYPE btcjob
                                 iv_jobcount      TYPE btcjobcnt
                       RETURNING VALUE(rv_status) TYPE btcstatus.

    METHODS build_stdt IMPORTING is_head        TYPE tbtcjob
                       RETURNING VALUE(rs_stdt) TYPE tbtcstrt.

    METHODS late_seconds IMPORTING iv_date        TYPE d
                                   iv_time        TYPE t
                         RETURNING VALUE(rv_secs) TYPE ty_secs.

    METHODS suspend_job IMPORTING is_job TYPE tbtcjob
                                  iv_row TYPE i.

    METHODS release_job IMPORTING is_job TYPE tbtcjob
                                  iv_row TYPE i.

    METHODS call_modify IMPORTING is_head          TYPE tbtcjob
                                  iv_opcode        TYPE btch0000-int4
                                  is_stdt          TYPE tbtcstrt OPTIONAL
                        EXPORTING ev_error         TYPE string
                                  ev_nothing_to_do TYPE abap_bool.

    METHODS write_log IMPORTING iv_action     TYPE ty_action
                                iv_mode       TYPE ty_mode
                                iv_method     TYPE ty_method
                                iv_jobname    TYPE btcjob
                                iv_jobcount   TYPE btcjobcnt
                                iv_old        TYPE btcstatus
                                iv_new        TYPE btcstatus
                                iv_created_on TYPE d
                                iv_created_at TYPE t
                                iv_start_cond TYPE string OPTIONAL
                                iv_message    TYPE csequence
                      RETURNING VALUE(rv_ok)  TYPE abap_bool.

    METHODS add_result IMPORTING iv_row      TYPE i         DEFAULT 0
                                 iv_jobname  TYPE btcjob    OPTIONAL
                                 iv_jobcount TYPE btcjobcnt OPTIONAL
                                 iv_old      TYPE btcstatus OPTIONAL
                                 iv_new      TYPE btcstatus OPTIONAL "
                                 iv_req      TYPE ty_req
                                 iv_result   TYPE ty_res
                                 iv_message  TYPE csequence.

    METHODS serialize_stdt IMPORTING is_stdt       TYPE tbtcstrt
                           RETURNING VALUE(rv_xml) TYPE string.

    METHODS is_btctrns1_excluded IMPORTING iv_jobname    TYPE btcjob
                                 RETURNING VALUE(rv_yes) TYPE abap_bool.

    METHODS run_standard_program IMPORTING iv_suspend     TYPE abap_bool
                                 RETURNING VALUE(rv_text) TYPE string.

    METHODS compare_after_submit IMPORTING it_before TYPE tt_tbtco
                                           iv_action TYPE ty_action
                                           iv_old    TYPE btcstatus
                                           iv_new    TYPE btcstatus
                                           iv_req    TYPE ty_req.

    METHODS release_named IMPORTING iv_name TYPE btcjob
                                    iv_row  TYPE i.

    METHODS select_release_jobs IMPORTING iv_name        TYPE btcjob
                                RETURNING VALUE(rt_jobs) TYPE tt_job.

    METHODS suspend_note IMPORTING is_stdt        TYPE tbtcstrt
                         RETURNING VALUE(rv_note) TYPE string.

    METHODS prepare_release_stdt IMPORTING is_stdt TYPE tbtcstrt
                                 EXPORTING es_stdt TYPE tbtcstrt
                                           ev_skip TYPE string
                                           ev_note TYPE string.

    METHODS roll_forward IMPORTING is_stdt        TYPE tbtcstrt
                         RETURNING VALUE(rs_stdt) TYPE tbtcstrt.

    METHODS add_seconds IMPORTING iv_date TYPE d
                                  iv_time TYPE t
                                  iv_secs TYPE ty_secs
                        EXPORTING ev_date TYPE d
                                  ev_time TYPE t.

    METHODS add_months_clamped IMPORTING iv_date        TYPE d
                                         iv_months      TYPE i
                               RETURNING VALUE(rv_date) TYPE d.

    METHODS plan_suspend IMPORTING it_suspend  TYPE tt_name
                         EXPORTING et_targets  TYPE tt_tbtco
                                   et_released TYPE tt_tbtco.

    METHODS build_exclusions IMPORTING it_targets      TYPE tt_tbtco
                                       it_released     TYPE tt_tbtco
                                       it_exclude      TYPE tt_name
                             RETURNING VALUE(rt_names) TYPE tt_name.

    METHODS btctrns1_exclusions RETURNING VALUE(rt_names) TYPE tt_name.

    METHODS confirm_live IMPORTING iv_susp      TYPE i
                                   iv_rele      TYPE i
                         RETURNING VALUE(rv_ok) TYPE abap_bool.

    METHODS run_suspend IMPORTING it_targets  TYPE tt_tbtco
                                  it_released TYPE tt_tbtco
                                  it_exclude  TYPE tt_name.

    METHODS log_result_list.

ENDCLASS.


CLASS lcl_job_service IMPLEMENTATION.
  METHOD constructor.
    mv_test = iv_test.
    mv_user = iv_user.
    mt_excl = it_excl.
    mt_rjob = it_rjob.
    TRY.
        mv_run_id = cl_system_uuid=>create_uuid_c32_static( ).
      CATCH cx_uuid_error.
        mv_run_id = |{ sy-datum }{ sy-uzeit }{ sy-uname }|.
    ENDTRY.
  ENDMETHOD.

  METHOD check_authority.
    " TODO: parameter IV_ACTVT is only used in commented-out code (ABAP cleaner)

    " Batch administrators pass the job checks (same rule as SM37)
    AUTHORITY-CHECK OBJECT 'S_BTCH_ADM' ID 'BTCADMIN' FIELD 'Y'.
    DATA(lv_admin) = xsdbool( sy-subrc = 0 ).

    IF iv_scope = gc_mode_all.
      " BTCTRNS1 / BTCTRNS2 themselves require S_BTCH_ADM
      IF lv_admin = abap_false.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING
            iv_text = `Suspending/releasing all jobs needs batch administrator authorization (S_BTCH_ADM, BTCADMIN = Y)`.
      ENDIF.
    ELSEIF lv_admin = abap_false.
      AUTHORITY-CHECK OBJECT 'S_BTCH_JOB'
                      ID 'JOBACTION' FIELD 'RELE'
                      ID 'JOBGROUP'  DUMMY.
      IF sy-subrc <> 0.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING
            iv_text = `No authorization to release background jobs (S_BTCH_JOB, JOBACTION = RELE)`.
      ENDIF.
      AUTHORITY-CHECK OBJECT 'S_BTCH_JOB'
                      ID 'JOBACTION' FIELD 'MODI'
                      ID 'JOBGROUP'  DUMMY.
      IF sy-subrc <> 0.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING
            iv_text = `No authorization to change background jobs of other users (S_BTCH_JOB, JOBACTION = MODI)`.
      ENDIF.
    ENDIF.

*   Custom authorization object ZBTCTRNS (fields ACTVT, ZSCOPE).
*   Not active yet: the object does not exist on this system.
*   Uncomment after ZBTCTRNS has been created in SU21
*   (ACTVT 05 = suspend, 43 = release; ZSCOPE SEL = selective,
*   ALL = all jobs).
*    AUTHORITY-CHECK OBJECT 'ZBTCTRNS'
*      ID 'ACTVT'  FIELD iv_actvt
*      ID 'ZSCOPE' FIELD iv_scope.
*    IF sy-subrc <> 0.
*      RAISE EXCEPTION TYPE lcx_error EXPORTING iv_text =
*        |No authorization for ZBTCTRNS (activity { iv_actvt }, scope { iv_scope })|.
*    ENDIF.
  ENDMETHOD.

  METHOD process_excel.
    LOOP AT it_rows INTO DATA(ls_row).
      DATA(lv_req) = COND ty_req( WHEN ls_row-status = gc_req_susp THEN gc_req_susp
                                  WHEN ls_row-status = gc_req_rele THEN gc_req_rele ).
      IF ls_row-jobname IS INITIAL.
        add_result( iv_row     = ls_row-row_no
                    iv_req     = lv_req
                    iv_result  = gc_res_err
                    iv_message = `JOBNAME is empty` ).
        CONTINUE.
      ENDIF.
      IF strlen( ls_row-jobname ) > 32.
        add_result( iv_row     = ls_row-row_no
                    iv_req     = lv_req
                    iv_result  = gc_res_err
                    iv_message = |JOBNAME { ls_row-jobname } is longer than 32 characters| ).
        CONTINUE.
      ENDIF.
      DATA(lv_pattern) = CONV btcjob( ls_row-jobname ).
      IF lv_req IS INITIAL.
        add_result( iv_row     = ls_row-row_no
                    iv_jobname = lv_pattern
                    iv_req     = lv_req
                    iv_result  = gc_res_err
                    iv_message = |STATUS '{ ls_row-status }' is not valid; use SUSPEND or RELEASE| ).
        CONTINUE.
      ENDIF.

      IF lv_req = gc_req_rele AND ls_row-jobname CA '*'.
        add_result( iv_row     = ls_row-row_no
                    iv_jobname = lv_pattern
                    iv_req     = lv_req
                    iv_result  = gc_res_err
                    iv_message = `Patterns (*) are not allowed for RELEASE rows; enter the exact job name` ).
        CONTINUE.
      ENDIF.
      IF lv_req = gc_req_rele.
        release_named( iv_name = lv_pattern
                       iv_row  = ls_row-row_no ).
        CONTINUE.
      ENDIF.

      TRY.
          DATA(lt_jobs) = select_jobs( iv_pattern = lv_pattern
                                       iv_status  = gc_st_rel ). "
        CATCH lcx_error INTO DATA(lx_error).
          add_result( iv_row     = ls_row-row_no
                      iv_jobname = lv_pattern
                      iv_req     = lv_req
                      iv_result  = gc_res_err
                      iv_message = lx_error->get_text( ) ).
          CONTINUE.
      ENDTRY.
      IF lt_jobs IS INITIAL.
        add_result( iv_row     = ls_row-row_no
                    iv_jobname = lv_pattern
                    iv_req     = lv_req
                    iv_result  = gc_res_skip
                    iv_message = |No job in status Released matches { lv_pattern }| ). "
        CONTINUE.
      ENDIF.

      LOOP AT lt_jobs INTO DATA(ls_job).
        INSERT VALUE #( jobname  = ls_job-jobname
                        jobcount = ls_job-jobcount ) INTO TABLE mt_done.
        IF sy-subrc <> 0.
          add_result( iv_row      = ls_row-row_no
                      iv_jobname  = ls_job-jobname
                      iv_jobcount = ls_job-jobcount
                      iv_old      = ls_job-status
                      iv_req      = lv_req
                      iv_result   = gc_res_skip
                      iv_message  = `Job already processed by an earlier row of the file` ).
          CONTINUE.
        ENDIF.
        DATA(lv_reason) = skip_reason( ls_job ).
        IF lv_reason IS NOT INITIAL.
          add_result( iv_row      = ls_row-row_no
                      iv_jobname  = ls_job-jobname
                      iv_jobcount = ls_job-jobcount
                      iv_old      = ls_job-status
                      iv_req      = lv_req
                      iv_result   = gc_res_skip
                      iv_message  = lv_reason ).
          CONTINUE.
        ENDIF.
        suspend_job( is_job = ls_job
                     iv_row = ls_row-row_no ). "
      ENDLOOP.
    ENDLOOP.
  ENDMETHOD.

  METHOD select_release_jobs.
    " Read-only: candidates for release are jobs in status Scheduled (P) or Z.
    SELECT * FROM tbtco
      INTO CORRESPONDING FIELDS OF TABLE @rt_jobs
      WHERE jobname = @iv_name
        AND ( status = @gc_st_sched OR status = @gc_st_susp ).
    IF mv_user IS NOT INITIAL.
      DELETE rt_jobs WHERE sdluname <> mv_user.
    ENDIF.
  ENDMETHOD.

  METHOD release_named.
    DATA(lt_jobs) = select_release_jobs( iv_name ).
    IF lt_jobs IS INITIAL.
      add_result( iv_row     = iv_row
                  iv_jobname = iv_name
                  iv_req     = gc_req_rele
                  iv_result  = gc_res_skip
                  iv_message = |No job named { iv_name } in status Scheduled or suspended (Z)| ).
      RETURN.
    ENDIF.
    LOOP AT lt_jobs INTO DATA(ls_job).
      INSERT VALUE #( jobname  = ls_job-jobname
                      jobcount = ls_job-jobcount ) INTO TABLE mt_done_rel.
      IF sy-subrc <> 0.
        add_result( iv_row      = iv_row
                    iv_jobname  = ls_job-jobname
                    iv_jobcount = ls_job-jobcount
                    iv_old      = ls_job-status
                    iv_req      = gc_req_rele
                    iv_result   = gc_res_skip
                    iv_message  = `Job already processed by an earlier entry` ).
        CONTINUE.
      ENDIF.
      DATA(lv_reason) = skip_reason( ls_job ).
      IF lv_reason IS NOT INITIAL.
        add_result( iv_row      = iv_row
                    iv_jobname  = ls_job-jobname
                    iv_jobcount = ls_job-jobcount
                    iv_old      = ls_job-status
                    iv_req      = gc_req_rele
                    iv_result   = gc_res_skip
                    iv_message  = lv_reason ).
        CONTINUE.
      ENDIF.
      release_job( is_job = ls_job
                   iv_row = iv_row ).
    ENDLOOP.
  ENDMETHOD.

  METHOD release_by_name_list.
    IF mt_rjob IS INITIAL.
      add_result( iv_req     = gc_req_rele
                  iv_result  = gc_res_err
                  iv_message = `Enter at least one exact job name in 'Job names to release'` ).
      RETURN.
    ENDIF.
    LOOP AT mt_rjob INTO DATA(ls_name).
      IF ls_name-sign <> 'I' OR ls_name-option <> 'EQ' OR ls_name-low IS INITIAL OR ls_name-low CA '*+'.
        add_result(
            iv_req     = gc_req_rele
            iv_result  = gc_res_err
            iv_message = |Entry '{ ls_name-low }': only single exact job names are allowed for release (no patterns or ranges)| ).
        CONTINUE.
      ENDIF.
      release_named( iv_name = CONV #( to_upper( ls_name-low ) )
                     iv_row  = 0 ).
    ENDLOOP.
  ENDMETHOD.

  METHOD select_jobs.
    DATA ls_sel   TYPE btcselect.
    DATA lt_jobs  TYPE STANDARD TABLE OF tbtcjob.
    " TODO: variable is assigned but never used (ABAP cleaner)
    DATA lv_found TYPE i.

    ls_sel-jobname   = iv_pattern.
    ls_sel-username  = COND #( WHEN mv_user IS INITIAL THEN '*' ELSE mv_user ).
    ls_sel-from_date = '19000101'.
    ls_sel-from_time = '000000'.
    ls_sel-to_date   = '99991231'.
    ls_sel-to_time   = '235959'.
    ls_sel-no_date   = abap_true.                 " include jobs without start date
    ls_sel-with_pred = abap_true.                 " include jobs started after a predecessor
    ls_sel-eventid   = '*'.                       " include event-triggered jobs
    IF iv_status = gc_st_rel.
      ls_sel-schedul = abap_true.                 " BTCSELECT-SCHEDUL = status S (Released)
    ELSE.
      ls_sel-prelim  = abap_true.                 " BTCSELECT-PRELIM  = status P (Scheduled)
    ENDIF.

    CALL FUNCTION 'BP_JOB_SELECT'
      EXPORTING
        jobselect_dialog    = 'N'
        jobsel_param_in     = ls_sel
      IMPORTING
        nr_of_jobs_found    = lv_found
      TABLES
        jobselect_joblist   = lt_jobs
      EXCEPTIONS
        invalid_dialog_type = 1
        jobname_missing     = 2
        no_jobs_found       = 3
        selection_canceled  = 4
        username_missing    = 5
        OTHERS              = 6.
    DATA(lv_rc) = sy-subrc.
    CASE lv_rc.
      WHEN 0 OR 3.
      WHEN OTHERS.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING
            iv_text = |BP_JOB_SELECT failed for { iv_pattern } (return code { lv_rc })|.
    ENDCASE.
    " Keep only the requested status, whatever the selection returned
    DELETE lt_jobs WHERE status <> iv_status.
    rt_jobs = lt_jobs.
  ENDMETHOD.

  METHOD skip_reason.
    IF is_job-jobname CP 'SAP_*'.
      rv_reason = `Job name starts with SAP_; standard SAP jobs are never changed`.
    ELSEIF mt_excl IS NOT INITIAL AND is_job-jobname IN mt_excl.
      rv_reason = `Job is in the exclusion list`.
    ELSEIF is_job-status = gc_st_active OR is_job-status = gc_st_ready.
      rv_reason = `Job is active or ready to start; running jobs are never changed`.
    ENDIF.
  ENDMETHOD.

  METHOD read_job.
    DATA lt_steps TYPE STANDARD TABLE OF tbtcstep.

    CLEAR: es_head,
           ev_error.
    CALL FUNCTION 'BP_JOB_READ'
      EXPORTING
        job_read_jobcount     = iv_jobcount
        job_read_jobname      = iv_jobname
        job_read_opcode       = btc_read_jobhead_only
      IMPORTING
        job_read_jobhead      = es_head
      TABLES
        job_read_steplist     = lt_steps
      EXCEPTIONS
        invalid_opcode        = 1
        job_doesnt_exist      = 2
        job_doesnt_have_steps = 3
        OTHERS                = 4.
    DATA(lv_rc) = sy-subrc.
    CASE lv_rc.
      WHEN 0.
      WHEN 2.
        ev_error = `Job no longer exists`.
      WHEN OTHERS.
        ev_error = |BP_JOB_READ failed (return code { lv_rc })|.
    ENDCASE.
  ENDMETHOD.

  METHOD job_status.
    CALL FUNCTION 'BP_JOB_STATUS_GET'
      EXPORTING
        jobcount                   = iv_jobcount
        jobname                    = iv_jobname
        read_only_status           = abap_true
      IMPORTING
        status                     = rv_status
      EXCEPTIONS
        job_doesnt_exist           = 1
        unknown_error              = 2
        parent_child_inconsistency = 3
        OTHERS                     = 4.
    IF sy-subrc <> 0.
      CLEAR rv_status.
    ENDIF.
  ENDMETHOD.

  METHOD late_seconds.
    " Seconds since the given date/time (negative = still in the future)
    rv_secs = ( sy-datum - iv_date ) * 86400 + ( sy-uzeit - iv_time ).
  ENDMETHOD.

  METHOD build_stdt.
    " Rebuilds the start condition from the job header, following the
    " standard form EXTRACT_STDT_FROM_JOBHEAD (function group BTCH).
    CLEAR rs_stdt.
    rs_stdt-sdlstrtdt  = gc_no_date.
    rs_stdt-sdlstrttm  = gc_no_time.
    rs_stdt-laststrtdt = gc_no_date.
    rs_stdt-laststrttm = gc_no_time.
    rs_stdt-calendarid = is_head-calendarid.
    rs_stdt-prdbehav   = is_head-prdbehav.
    rs_stdt-checkstat  = is_head-checkstat.
    IF is_head-jobgroup = gc_immediate.
      rs_stdt-startdttyp = gc_stdt_immed.
    ELSEIF is_head-emergmode = 'W'.
      rs_stdt-startdttyp = gc_stdt_wday.
      rs_stdt-wdayno     = is_head-prddays.
      rs_stdt-wdaycdir   = is_head-prdmins.
      rs_stdt-sdlstrtdt  = is_head-sdlstrtdt.
      rs_stdt-sdlstrttm  = is_head-sdlstrttm.
      rs_stdt-notbefore  = is_head-laststrtdt.
    ELSEIF is_head-eventid IS NOT INITIAL.
      IF is_head-eventid = gc_evt_endjob.
        rs_stdt-startdttyp = gc_stdt_after.
        rs_stdt-predjob    = is_head-eventparm(32).
        rs_stdt-predjobcnt = is_head-eventparm+32(8).
      ELSE.
        rs_stdt-startdttyp = gc_stdt_event.
        rs_stdt-eventid    = is_head-eventid.
        rs_stdt-eventparm  = is_head-eventparm.
      ENDIF.
    ELSEIF is_head-sdlstrtdt IS NOT INITIAL AND is_head-sdlstrtdt <> gc_no_date.
      rs_stdt-startdttyp = gc_stdt_date.
      rs_stdt-sdlstrtdt  = is_head-sdlstrtdt.
      rs_stdt-sdlstrttm  = is_head-sdlstrttm.
      rs_stdt-laststrtdt = is_head-laststrtdt.
      rs_stdt-laststrttm = is_head-laststrttm.
    ENDIF.
    IF is_head-periodic = abap_true.
      rs_stdt-periodic = abap_true.
      IF is_head-prdmins + is_head-prdhours + is_head-prddays +
         is_head-prdweeks + is_head-prdmonths <> 0.
        IF rs_stdt-startdttyp = gc_stdt_wday.
          rs_stdt-prdmonths = is_head-prdmonths.
        ELSE.
          rs_stdt-prdmins   = is_head-prdmins.
          rs_stdt-prdhours  = is_head-prdhours.
          rs_stdt-prddays   = is_head-prddays.
          rs_stdt-prdweeks  = is_head-prdweeks.
          rs_stdt-prdmonths = is_head-prdmonths.
        ENDIF.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD suspend_note.
    CASE is_stdt-startdttyp.
      WHEN gc_stdt_event.
        rv_note = |Event-triggered job ({ is_stdt-eventid }): events raised while suspended are lost|.
      WHEN gc_stdt_after.
        rv_note = |After-job start (predecessor { is_stdt-predjob }): the job does not start if the predecessor ends while suspended|.
      WHEN gc_stdt_date.
        IF late_seconds( iv_date = is_stdt-sdlstrtdt
                         iv_time = is_stdt-sdlstrttm ) + gc_future_secs >= 0.
          rv_note = `Start time is already in the past; on release a periodic job moves to the next slot, others are skipped`.
        ENDIF.
      WHEN OTHERS.
        rv_note = `No restorable start condition; release will be skipped and needs a manual decision`.
    ENDCASE.
  ENDMETHOD.

  METHOD prepare_release_stdt.
    CLEAR: ev_skip,
           ev_note.
    es_stdt = is_stdt.
    CASE is_stdt-startdttyp.
      WHEN gc_stdt_event OR gc_stdt_after OR gc_stdt_wday.
        RETURN.                                   " unchanged
      WHEN gc_stdt_date.
        IF late_seconds( iv_date = is_stdt-sdlstrtdt
                         iv_time = is_stdt-sdlstrttm ) + gc_future_secs < 0.
          RETURN.                                 " start time is in the future
        ENDIF.
        IF     is_stdt-periodic = abap_true
           AND ( is_stdt-prdmins + is_stdt-prdhours + is_stdt-prddays + is_stdt-prdweeks + is_stdt-prdmonths ) > 0.
          es_stdt = roll_forward( is_stdt ).
          ev_note = |start time moved from { is_stdt-sdlstrtdt DATE = USER } { is_stdt-sdlstrttm TIME = USER } | &&
                    |to { es_stdt-sdlstrtdt DATE = USER } { es_stdt-sdlstrttm TIME = USER }|.
        ELSE.
          ev_skip = gc_reason_manual.
        ENDIF.
      WHEN OTHERS.                                " no start condition, or immediate
        ev_skip = gc_reason_manual.
    ENDCASE.
  ENDMETHOD.

  METHOD add_seconds.
    DATA lv_sod   TYPE i.
    DATA lv_total TYPE ty_secs.
    DATA lv_days  TYPE i.
    DATA lv_rest  TYPE i.

    lv_sod   = iv_time.                           " time -> seconds since midnight
    lv_total = lv_sod + iv_secs.
    lv_days  = floor( lv_total / 86400 ).
    lv_rest  = lv_total - lv_days * 86400.
    ev_date  = iv_date + lv_days.
    ev_time  = lv_rest.                           " seconds -> time
  ENDMETHOD.

  METHOD add_months_clamped.
    DATA lv_y     TYPE i.
    DATA lv_m     TYPE i.
    DATA lv_d     TYPE i.
    DATA lv_last  TYPE i.
    DATA lv_first TYPE d.
    DATA lv_next  TYPE d.
    DATA lv_end   TYPE d.

    lv_y = iv_date(4).
    lv_m = iv_date+4(2).
    lv_d = iv_date+6(2).
    lv_m = lv_m - 1 + iv_months.
    lv_y = lv_y + lv_m DIV 12.
    lv_m = lv_m MOD 12 + 1.
    lv_first = |{ lv_y WIDTH = 4 ALIGN = RIGHT PAD = '0' }{ lv_m WIDTH = 2 ALIGN = RIGHT PAD = '0' }01|.
    lv_next = lv_first + 31.
    lv_next+6(2) = '01'.
    lv_end = lv_next - 1.
    lv_last = lv_end+6(2).
    rv_date = lv_first.
    rv_date+6(2) = |{ nmin( val1 = lv_d
                            val2 = lv_last ) WIDTH = 2 ALIGN = RIGHT PAD = '0' }|.
  ENDMETHOD.

  METHOD roll_forward.
    " Moves the start time of a periodic time-based job forward by whole periods
    " to the first slot that is later than now + gc_future_secs. The period is kept.
    DATA lv_gap   TYPE ty_secs.
    DATA lv_n     TYPE ty_secs.
    DATA lv_d     TYPE d.
    DATA lv_t     TYPE t.
    DATA lv_delta TYPE ty_secs.

    rs_stdt = is_stdt.
    DATA(lv_period) = CONV ty_secs( is_stdt-prdmins * 60 + is_stdt-prdhours * 3600
                                  + is_stdt-prddays * 86400 + is_stdt-prdweeks * 604800 ).
    DATA(lv_months) = CONV i( is_stdt-prdmonths ).
    IF lv_months = 0.
      IF lv_period <= 0.
        RETURN.
      ENDIF.
      lv_gap = late_seconds( iv_date = is_stdt-sdlstrtdt
                             iv_time = is_stdt-sdlstrttm ) + gc_future_secs.
      lv_n   = floor( lv_gap / lv_period ) + 1.
      add_seconds( EXPORTING iv_date = is_stdt-sdlstrtdt
                             iv_time = is_stdt-sdlstrttm
                             iv_secs = lv_n * lv_period
                   IMPORTING ev_date = lv_d
                             ev_time = lv_t ).
    ELSE.
      DO 2400 TIMES.
        lv_d = add_months_clamped( iv_date   = is_stdt-sdlstrtdt
                                   iv_months = sy-index * lv_months ).
        lv_t = is_stdt-sdlstrttm.
        IF lv_period > 0.
          add_seconds( EXPORTING iv_date = lv_d
                                 iv_time = lv_t
                                 iv_secs = sy-index * lv_period
                       IMPORTING ev_date = lv_d
                                 ev_time = lv_t ).
        ENDIF.
        IF late_seconds( iv_date = lv_d
                         iv_time = lv_t ) + gc_future_secs < 0.
          EXIT.
        ENDIF.
      ENDDO.
    ENDIF.
    IF is_stdt-laststrtdt IS NOT INITIAL AND is_stdt-laststrtdt <> gc_no_date.
      lv_delta = ( is_stdt-laststrtdt - is_stdt-sdlstrtdt ) * 86400 + ( is_stdt-laststrttm - is_stdt-sdlstrttm ).
      add_seconds( EXPORTING iv_date = lv_d
                             iv_time = lv_t
                             iv_secs = lv_delta
                   IMPORTING ev_date = rs_stdt-laststrtdt
                             ev_time = rs_stdt-laststrttm ).
    ENDIF.
    rs_stdt-sdlstrtdt = lv_d.
    rs_stdt-sdlstrttm = lv_t.
  ENDMETHOD.

  METHOD serialize_stdt.
    CALL TRANSFORMATION id SOURCE stdt = is_stdt RESULT XML rv_xml.
  ENDMETHOD.

  METHOD suspend_job.
    read_job( EXPORTING iv_jobname  = is_job-jobname
                        iv_jobcount = is_job-jobcount
              IMPORTING es_head     = DATA(ls_head)
                        ev_error    = DATA(lv_error) ).
    IF lv_error IS NOT INITIAL.
      add_result( iv_row      = iv_row
                  iv_jobname  = is_job-jobname
                  iv_jobcount = is_job-jobcount
                  iv_old      = is_job-status
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_err
                  iv_message  = lv_error ).
      RETURN.
    ENDIF.
    IF ls_head-status <> gc_st_rel.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_skip
                  iv_message  = |Job is no longer released (current status '{ ls_head-status }')| ).
      RETURN.
    ENDIF.

    DATA(ls_stdt) = build_stdt( ls_head ).

    DATA(lv_warning) = suspend_note( ls_stdt ). "

    DATA(lv_msg) = COND string( WHEN mv_test = abap_true
                                THEN `Test run: would be suspended (Released -> Scheduled)`
                                ELSE `Suspended (Released -> Scheduled)` ).
    IF lv_warning IS NOT INITIAL.
      lv_msg = |{ lv_msg }. { lv_warning }|.
    ENDIF.
    IF mv_test = abap_true.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_new      = gc_st_sched
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_ok "
                  iv_message  = lv_msg ).
      RETURN.
    ENDIF.

    call_modify( EXPORTING is_head          = ls_head
                           iv_opcode        = btc_derelease_job
                 IMPORTING ev_error         = lv_error
                           ev_nothing_to_do = DATA(lv_nothing) ).
    IF lv_nothing = abap_true.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_skip
                  iv_message  = `Job is already scheduled; nothing to do` ).
      RETURN.
    ENDIF.
    IF lv_error IS NOT INITIAL.
      ROLLBACK WORK.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_err
                  iv_message  = lv_error ).
      RETURN.
    ENDIF.

    IF write_log( iv_action     = gc_act_susp
                  iv_mode       = gc_mode_sel
                  iv_method     = gc_meth_mod
                  iv_jobname    = ls_head-jobname
                  iv_jobcount   = ls_head-jobcount
                  iv_old        = gc_st_rel
                  iv_new        = gc_st_sched
                  iv_created_on = ls_head-sdldate
                  iv_created_at = ls_head-sdltime
                  iv_start_cond = serialize_stdt( ls_stdt )
                  iv_message    = lv_msg ) = abap_true.
      COMMIT WORK.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = gc_st_rel
                  iv_new      = gc_st_sched
                  iv_req      = gc_req_susp
                  iv_result   = gc_res_ok "
                  iv_message  = lv_msg ).
    ELSE.
      COMMIT WORK.
      add_result(
          iv_row      = iv_row
          iv_jobname  = ls_head-jobname
          iv_jobcount = ls_head-jobcount
          iv_old      = gc_st_rel
          iv_req      = gc_req_susp
          iv_result   = gc_res_err
          iv_message  = `Job suspended, but the log entry failed; it cannot be released by this program - use SM37` ).
    ENDIF.
  ENDMETHOD.

  METHOD release_job.
    read_job( EXPORTING iv_jobname  = is_job-jobname
                        iv_jobcount = is_job-jobcount
              IMPORTING es_head     = DATA(ls_head)
                        ev_error    = DATA(lv_error) ).
    IF lv_error IS NOT INITIAL.
      add_result( iv_row      = iv_row
                  iv_jobname  = is_job-jobname
                  iv_jobcount = is_job-jobcount
                  iv_old      = is_job-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_err
                  iv_message  = lv_error ).
      RETURN.
    ENDIF.
    IF ls_head-status <> gc_st_sched AND ls_head-status <> gc_st_susp.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_skip
                  iv_message  = |Job is not in status Scheduled or suspended (current status '{ ls_head-status }')| ).
      RETURN.
    ENDIF.

    DATA(ls_stdt) = build_stdt( ls_head ).
    prepare_release_stdt( EXPORTING is_stdt = ls_stdt
                          IMPORTING es_stdt = DATA(ls_new)
                                    ev_skip = DATA(lv_skip)
                                    ev_note = DATA(lv_note) ).
    IF lv_skip IS NOT INITIAL.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_skip
                  iv_message  = lv_skip ).
      RETURN.
    ENDIF.

    DATA(lv_old_text) = COND string( WHEN ls_head-status = gc_st_susp THEN `suspended Z` ELSE `Scheduled` ).
    DATA(lv_suffix)   = COND string( WHEN lv_note IS NOT INITIAL THEN |, { lv_note }| ELSE `` ).

    IF mv_test = abap_true.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_ok
                  iv_new      = gc_st_rel "
                  iv_message  = |Test run: would be released ({ lv_old_text } -> Released){ lv_suffix }| ).
      RETURN.
    ENDIF.

    call_modify( EXPORTING is_head          = ls_head
                           iv_opcode        = btc_release_job
                           is_stdt          = ls_new
                 IMPORTING ev_error         = lv_error
                           ev_nothing_to_do = DATA(lv_nothing) ).
    IF lv_nothing = abap_true.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_skip
                  iv_message  = `Job is already released; nothing to do` ).
      RETURN.
    ENDIF.
    IF lv_error IS NOT INITIAL.
      ROLLBACK WORK.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_err
                  iv_message  = lv_error ).
      RETURN.
    ENDIF.

    DATA(lv_msg) = |Released ({ lv_old_text } -> Released){ lv_suffix }|.
    IF write_log( iv_action     = gc_act_rele
                  iv_mode       = gc_mode_sel
                  iv_method     = gc_meth_mod
                  iv_jobname    = ls_head-jobname
                  iv_jobcount   = ls_head-jobcount
                  iv_old        = ls_head-status
                  iv_new        = gc_st_rel
                  iv_created_on = ls_head-sdldate
                  iv_created_at = ls_head-sdltime
                  iv_start_cond = serialize_stdt( ls_new )
                  iv_message    = lv_msg ) = abap_true.
      COMMIT WORK.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_ok
                  iv_new      = gc_st_rel "
                  iv_message  = lv_msg ).
    ELSE.
      COMMIT WORK.
      add_result( iv_row      = iv_row
                  iv_jobname  = ls_head-jobname
                  iv_jobcount = ls_head-jobcount
                  iv_old      = ls_head-status
                  iv_req      = gc_req_rele
                  iv_result   = gc_res_err
                  iv_message  = `Job released, but the log entry failed` ).
    ENDIF.
  ENDMETHOD.

  METHOD call_modify.
    DATA lv_ret   TYPE i.
    DATA ls_emsg  TYPE symsg.
    " TODO: variable is assigned but never used (ABAP cleaner)
    DATA ls_mod   TYPE tbtcjob.
    DATA lt_steps TYPE STANDARD TABLE OF tbtcstep.
    DATA lv_rc    TYPE i.

    CLEAR: ev_error,
           ev_nothing_to_do.

    IF iv_opcode = btc_release_job.
      CALL FUNCTION 'BP_JOB_MODIFY'
        EXPORTING
          dialog                     = 'N'
          jobcount                   = is_head-jobcount
          jobname                    = is_head-jobname
          new_jobhead                = is_head
          opcode                     = iv_opcode
          release_stdt               = is_stdt
        IMPORTING
          modified_jobhead           = ls_mod
        TABLES
          new_steplist               = lt_steps
        CHANGING
          ret                        = lv_ret
          emsg                       = ls_emsg
        EXCEPTIONS
          nothing_to_do              = 1
          cant_derelease_job         = 2
          cant_enq_job               = 3
          cant_read_jobdata          = 4
          cant_release_job           = 5
          cant_set_jobstatus_in_db   = 6
          cant_start_job_immediately = 7
          cant_update_jobdata        = 8
          eventcnt_generation_error  = 9
          invalid_dialog_type        = 10
          invalid_new_jobdata        = 11
          invalid_new_jobstatus      = 12
          invalid_opcode             = 13
          invalid_startdate          = 14
          job_edit_failed            = 15
          job_modify_canceled        = 16
          job_not_modifiable_anymore = 17
          no_batch_on_target_host    = 18
          no_batch_server_found      = 19
          no_batch_wp_for_jobclass   = 20
          no_modify_privilege_given  = 21
          no_release_privilege_given = 22
          no_startdate_no_release    = 23
          target_host_not_defined    = 24
          tgt_host_chk_has_failed    = 25
          invalid_targetgroup        = 26
          conflicting_targets        = 27
          OTHERS                     = 28.
      lv_rc = sy-subrc.
    ELSE.
      CALL FUNCTION 'BP_JOB_MODIFY'
        EXPORTING
          dialog                     = 'N'
          jobcount                   = is_head-jobcount
          jobname                    = is_head-jobname
          new_jobhead                = is_head
          opcode                     = iv_opcode
        IMPORTING
          modified_jobhead           = ls_mod
        TABLES
          new_steplist               = lt_steps
        CHANGING
          ret                        = lv_ret
          emsg                       = ls_emsg
        EXCEPTIONS
          nothing_to_do              = 1
          cant_derelease_job         = 2
          cant_enq_job               = 3
          cant_read_jobdata          = 4
          cant_release_job           = 5
          cant_set_jobstatus_in_db   = 6
          cant_start_job_immediately = 7
          cant_update_jobdata        = 8
          eventcnt_generation_error  = 9
          invalid_dialog_type        = 10
          invalid_new_jobdata        = 11
          invalid_new_jobstatus      = 12
          invalid_opcode             = 13
          invalid_startdate          = 14
          job_edit_failed            = 15
          job_modify_canceled        = 16
          job_not_modifiable_anymore = 17
          no_batch_on_target_host    = 18
          no_batch_server_found      = 19
          no_batch_wp_for_jobclass   = 20
          no_modify_privilege_given  = 21
          no_release_privilege_given = 22
          no_startdate_no_release    = 23
          target_host_not_defined    = 24
          tgt_host_chk_has_failed    = 25
          invalid_targetgroup        = 26
          conflicting_targets        = 27
          OTHERS                     = 28.
      lv_rc = sy-subrc.
    ENDIF.

    CASE lv_rc.
      WHEN 0.
        RETURN.
      WHEN 1.
        ev_nothing_to_do = abap_true.
        RETURN.
    ENDCASE.

    " Name of the exception that was raised
    DATA(lv_exceptions) = gc_modify_exc_1 && gc_modify_exc_2 && gc_modify_exc_3.
    SPLIT lv_exceptions AT ',' INTO TABLE DATA(lt_names).
    READ TABLE lt_names INTO DATA(lv_name) INDEX lv_rc.
    IF sy-subrc <> 0.
      lv_name = `OTHERS`.
    ENDIF.
    ev_error = |BP_JOB_MODIFY: { lv_name }|.
    " Message text returned by the function module, if any
    IF ls_emsg-msgid IS NOT INITIAL.
      MESSAGE ID ls_emsg-msgid TYPE 'S' NUMBER ls_emsg-msgno
              WITH ls_emsg-msgv1 ls_emsg-msgv2 ls_emsg-msgv3 ls_emsg-msgv4
              INTO DATA(lv_text).
      ev_error = |{ ev_error } - { lv_text }|.
    ENDIF.
  ENDMETHOD.

  METHOD write_log.
    DATA(ls_log) = VALUE zbtctrns_log( mandt      = sy-mandt
                                       run_id     = mv_run_id
                                       jobname    = iv_jobname
                                       jobcount   = iv_jobcount
                                       action     = iv_action
                                       run_mode   = iv_mode
                                       method     = iv_method
                                       old_status = iv_old
                                       new_status = iv_new
                                       created_on = iv_created_on
                                       created_at = iv_created_at
                                       username   = sy-uname
                                       log_date   = sy-datum
                                       log_time   = sy-uzeit
                                       start_cond = iv_start_cond
                                       message    = iv_message ).
    INSERT zbtctrns_log FROM @ls_log.
    rv_ok = xsdbool( sy-subrc = 0 ).
  ENDMETHOD.

  METHOD add_result.
    APPEND VALUE #( icon       = SWITCH #( iv_result
                                           WHEN gc_res_ok   THEN icon_green_light
                                           WHEN gc_res_skip THEN icon_yellow_light
                                           ELSE                  icon_red_light )
                    row_no     = iv_row
                    jobname    = iv_jobname
                    jobcount   = iv_jobcount
                    old_status = iv_old
                    new_status = COND #( WHEN iv_new IS NOT INITIAL  THEN iv_new "
                                         WHEN iv_result <> gc_res_ok THEN iv_old )
                    req_status = iv_req
                    result     = iv_result
                    message    = iv_message ) TO mt_result.
  ENDMETHOD.

  METHOD is_btctrns1_excluded.
    " Fixed exclusion list of standard report BTCTRNS1 on this release
    rv_yes = xsdbool(    iv_jobname  = 'RDDIMPDP'
                      OR iv_jobname CP 'RDDIMPDP_CLIENT_*'
                      OR iv_jobname  = 'ICNV-INCREMENT'
                      OR iv_jobname  = 'ICNV-STATISTIC'
                      OR iv_jobname  = 'ICNV-INIT' ).
  ENDMETHOD.

  METHOD plan_suspend.
    DATA lt_inst TYPE tt_tbtco.

    CLEAR: et_targets,
           et_released.
    " All Released job instances (TBTCO is client independent): basis of the exclusion list
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @et_released
      WHERE status = @gc_st_rel.
    DATA(lt_fixed) = btctrns1_exclusions( ).

    LOOP AT it_suspend INTO DATA(lv_name).
      IF lv_name CP 'SAP_*'.
        add_result( iv_jobname = lv_name
                    iv_req     = gc_req_susp
                    iv_result  = gc_res_skip
                    iv_message = `Job name starts with SAP_; standard SAP jobs are never changed` ).
        CONTINUE.
      ENDIF.
      IF line_exists( lt_fixed[ table_line = lv_name ] ).
        add_result( iv_jobname = lv_name
                    iv_req     = gc_req_susp
                    iv_result  = gc_res_skip
                    iv_message = `On the fixed exclusion list of standard report BTCTRNS1; not changed` ).
        CONTINUE.
      ENDIF.
      SELECT jobname, jobcount, status, sdldate, sdltime
        FROM tbtco
        INTO TABLE @lt_inst
        WHERE jobname = @lv_name
          AND (    status = @gc_st_rel   OR status = @gc_st_active
                OR status = @gc_st_ready OR status = @gc_st_susp ).
      IF lt_inst IS INITIAL.
        add_result( iv_jobname = lv_name
                    iv_req     = gc_req_susp
                    iv_result  = gc_res_skip
                    iv_message = `No job with this name in status Released, Active, Ready or suspended (Z)` ).
        CONTINUE.
      ENDIF.
      LOOP AT lt_inst INTO DATA(ls_inst).
        CASE ls_inst-status.
          WHEN gc_st_rel.
            APPEND ls_inst TO et_targets.
          WHEN gc_st_active OR gc_st_ready.
            add_result( iv_jobname  = ls_inst-jobname
                        iv_jobcount = ls_inst-jobcount
                        iv_old      = ls_inst-status
                        iv_req      = gc_req_susp
                        iv_result   = gc_res_skip
                        iv_message  = `In execution, not changed` ).
          WHEN gc_st_susp.
            add_result( iv_jobname  = ls_inst-jobname
                        iv_jobcount = ls_inst-jobcount
                        iv_old      = ls_inst-status
                        iv_req      = gc_req_susp
                        iv_result   = gc_res_skip
                        iv_message  = `Already suspended (status Z), not changed` ).
        ENDCASE.
      ENDLOOP.
    ENDLOOP.
  ENDMETHOD.

  METHOD btctrns1_exclusions.
    " Copy of the fixed exclusion list of standard report BTCTRNS1 (checked on HMG)

    INSERT CONV btcjob( 'RDDIMPDP' ) INTO TABLE rt_names.
    INSERT CONV btcjob( 'ICNV-INCREMENT' ) INTO TABLE rt_names.
    INSERT CONV btcjob( 'ICNV-STATISTIC' ) INTO TABLE rt_names.
    INSERT CONV btcjob( 'ICNV-INIT' ) INTO TABLE rt_names.
    SELECT mandt FROM t000 INTO TABLE @DATA(lt_mandt).
    LOOP AT lt_mandt INTO DATA(ls_mandt).
      INSERT CONV btcjob( |RDDIMPDP_CLIENT_{ ls_mandt-mandt }| ) INTO TABLE rt_names.
    ENDLOOP.
  ENDMETHOD.

  METHOD build_exclusions.
    " Fixed BTCTRNS1 list + EXCLUDE rows + every Released job name that is not a target.
    " BP_UPGRADE_BEGIN suspends all Released jobs that are not in this list.
    rt_names = btctrns1_exclusions( ).
    LOOP AT it_exclude INTO DATA(lv_ex).
      INSERT lv_ex INTO TABLE rt_names.
    ENDLOOP.
    LOOP AT it_released INTO DATA(ls_rel).
      IF NOT line_exists( it_targets[ jobname = ls_rel-jobname ] ).
        INSERT ls_rel-jobname INTO TABLE rt_names.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD confirm_live.
    DATA lv_answer TYPE c LENGTH 1.
    DATA lv_text   TYPE c LENGTH 200.

    lv_text = |Suspend { iv_susp } job(s) with BP_UPGRADE_BEGIN (all clients, job table | &&
              |locked while it runs) and release { iv_rele } job name(s). Continue?|.
    CALL FUNCTION 'POPUP_TO_CONFIRM'
      EXPORTING
        titlebar              = 'Live run: suspend / release jobs'
        text_question         = lv_text
        text_button_1         = 'Execute'
        text_button_2         = 'Cancel'
        default_button        = '2'
        display_cancel_button = space
      IMPORTING
        answer                = lv_answer
      EXCEPTIONS
        text_not_found        = 1
        OTHERS                = 2.
    rv_ok = xsdbool( sy-subrc = 0 AND lv_answer = '1' ).
  ENDMETHOD.

  METHOD run_suspend.
    DATA lt_excl  TYPE STANDARD TABLE OF bpexcljobs.
    " TODO: variable is assigned but never used (ABAP cleaner)
    DATA lv_cnt   TYPE sy-dbcnt.
    DATA lt_after TYPE tt_tbtco_sorted.

    LOOP AT build_exclusions( it_targets  = it_targets
                              it_released = it_released
                              it_exclude  = it_exclude ) INTO DATA(lv_name).
      APPEND VALUE #( jobname = lv_name ) TO lt_excl.
    ENDLOOP.

    GET TIME.
    DATA(lv_start_d) = sy-datum.
    DATA(lv_start_t) = sy-uzeit.
    CALL FUNCTION 'BP_UPGRADE_BEGIN'
      IMPORTING
        suspended_jobs_no     = lv_cnt
      TABLES
        excluded_jobs         = lt_excl
      EXCEPTIONS
        jobs_already_locked   = 1
        job_lock_problem      = 2
        job_suspension_failed = 3
        no_authority          = 4
        OTHERS                = 5.
    DATA(lv_rc) = sy-subrc.
    IF lv_rc <> 0.
      ROLLBACK WORK.                            " BP_UPGRADE_BEGIN does not roll back by itself
      DATA(lv_why) = SWITCH string( lv_rc
                                    WHEN 1 THEN `JOBS_ALREADY_LOCKED (job table locked by another user)`
                                    WHEN 2 THEN `JOB_LOCK_PROBLEM`
                                    WHEN 3 THEN `JOB_SUSPENSION_FAILED (changes rolled back)`
                                    WHEN 4 THEN `NO_AUTHORITY (S_BTCH_ADM)`
                                    ELSE        |return code { lv_rc }| ).
      LOOP AT it_targets INTO DATA(ls_fail).
        add_result( iv_jobname  = ls_fail-jobname
                    iv_jobcount = ls_fail-jobcount
                    iv_old      = ls_fail-status
                    iv_req      = gc_req_susp
                    iv_result   = gc_res_err
                    iv_message  = |BP_UPGRADE_BEGIN failed: { lv_why }| ).
      ENDLOOP.
      RETURN.
    ENDIF.
    COMMIT WORK.                                " BP_UPGRADE_BEGIN does not commit

    " Read back (read-only) what really happened
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @lt_after
      FOR ALL ENTRIES IN @it_targets
      WHERE jobname  = @it_targets-jobname
        AND jobcount = @it_targets-jobcount.
    LOOP AT it_targets INTO DATA(ls_target).
      READ TABLE lt_after INTO DATA(ls_a)
           WITH TABLE KEY jobname  = ls_target-jobname
                          jobcount = ls_target-jobcount.
      IF sy-subrc <> 0.
        CLEAR ls_a.                               "
      ENDIF.
      IF ls_a-status = gc_st_susp.
        add_result( iv_jobname  = ls_target-jobname
                    iv_jobcount = ls_target-jobcount
                    iv_old      = ls_target-status
                    iv_new      = gc_st_susp
                    iv_req      = gc_req_susp
                    iv_result   = gc_res_ok
                    iv_message  = `Suspended (Released -> Z) by BP_UPGRADE_BEGIN` ).
      ELSE.
        add_result( iv_jobname  = ls_target-jobname
                    iv_jobcount = ls_target-jobcount
                    iv_old      = ls_target-status
                    iv_new      = ls_a-status
                    iv_req      = gc_req_susp
                    iv_result   = gc_res_err
                    iv_message  = |Not suspended; current status '{ ls_a-status }'| ).
      ENDIF.
    ENDLOOP.

    " Jobs that were suspended by this call although they are not in the Excel targets
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @DATA(lt_z)
      WHERE status     = @gc_st_susp
        AND lastchname = @sy-uname
        AND (    lastchdate > @lv_start_d
              OR ( lastchdate = @lv_start_d AND lastchtime >= @lv_start_t ) ).
    LOOP AT lt_z INTO DATA(ls_z).
      IF NOT line_exists( it_targets[ jobname  = ls_z-jobname
                                      jobcount = ls_z-jobcount ] ).
        add_result(
            iv_jobname  = ls_z-jobname
            iv_jobcount = ls_z-jobcount
            iv_old      = gc_st_rel
            iv_new      = gc_st_susp
            iv_req      = space
            iv_result   = gc_res_err
            iv_message  = `Suspended unexpectedly: became Released after the plan was made. Release it again if it must run` ).
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD process_excel_suspend.
    DATA lt_susp     TYPE tt_name.
    DATA lt_excl     TYPE tt_name.
    DATA lt_rele     TYPE tt_name.
    DATA lt_targets  TYPE tt_tbtco.
    DATA lt_released TYPE tt_tbtco.

    LOOP AT it_rejected INTO DATA(ls_rej).
      add_result( iv_row     = ls_rej-row_no
                  iv_jobname = CONV #( ls_rej-jobname )
                  iv_req     = CONV #( ls_rej-action )
                  iv_result  = gc_res_err
                  iv_message = ls_rej-message ).
    ENDLOOP.

    LOOP AT it_rows INTO DATA(ls_row).
      DATA(lv_name) = CONV btcjob( ls_row-jobname ).
      CASE ls_row-status.
        WHEN gc_req_susp. INSERT lv_name INTO TABLE lt_susp.
        WHEN gc_req_excl. INSERT lv_name INTO TABLE lt_excl.
        WHEN gc_req_rele. INSERT lv_name INTO TABLE lt_rele.
      ENDCASE.
    ENDLOOP.

    " Authorization before any change (also checked in test mode)
    IF lt_susp IS NOT INITIAL.
      check_authority( iv_actvt = gc_actvt_susp
                       iv_scope = gc_mode_all ).
    ENDIF.
    IF lt_rele IS NOT INITIAL.
      check_authority( iv_actvt = gc_actvt_rele
                       iv_scope = gc_mode_sel ).
    ENDIF.

    plan_suspend( EXPORTING it_suspend  = lt_susp
                  IMPORTING et_targets  = lt_targets
                            et_released = lt_released ).
    LOOP AT lt_excl INTO DATA(lv_ex).
      add_result( iv_jobname = lv_ex
                  iv_req     = gc_req_excl
                  iv_result  = gc_res_skip
                  iv_message = `Excluded: stays untouched` ).
    ENDLOOP.

    IF mv_test = abap_false AND ( lt_targets IS NOT INITIAL OR lt_rele IS NOT INITIAL ).
      IF confirm_live( iv_susp = lines( lt_targets )
                       iv_rele = lines( lt_rele ) ) = abap_false.
        add_result( iv_req     = space
                    iv_result  = gc_res_skip
                    iv_message = `Cancelled by the user; nothing was changed` ).
        RETURN.
      ENDIF.
    ENDIF.

    IF lt_targets IS NOT INITIAL.
      IF mv_test = abap_true.
        LOOP AT lt_targets INTO DATA(ls_t).
          add_result( iv_jobname  = ls_t-jobname
                      iv_jobcount = ls_t-jobcount
                      iv_old      = ls_t-status
                      iv_new      = gc_st_susp
                      iv_req      = gc_req_susp
                      iv_result   = gc_res_ok
                      iv_message  = `Test run: would be suspended (Released -> Z) by BP_UPGRADE_BEGIN` ).
        ENDLOOP.
      ELSE.
        run_suspend( it_targets  = lt_targets
                     it_released = lt_released
                     it_exclude  = lt_excl ).
      ENDIF.
    ENDIF.

    LOOP AT lt_rele INTO DATA(lv_rel).
      release_named( iv_name = lv_rel
                     iv_row  = 0 ).
    ENDLOOP.

    IF mv_test = abap_false.
      log_result_list( ).
    ENDIF.
  ENDMETHOD.

  METHOD log_result_list.
    " One ZBTCTRNS_LOG row per result line (live runs only). Rows already written
    " by release_job (same RUN_ID, JOBNAME, JOBCOUNT) are kept: duplicate keys are ignored.
    DATA lt_log  TYPE STANDARD TABLE OF zbtctrns_log.
    DATA lt_jobs TYPE tt_tbtco_sorted.

    IF mt_result IS INITIAL.
      RETURN.
    ENDIF.
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @lt_jobs
      FOR ALL ENTRIES IN @mt_result
      WHERE jobname  = @mt_result-jobname
        AND jobcount = @mt_result-jobcount.

    LOOP AT mt_result INTO DATA(ls_res).
      DATA(lv_tabix) = sy-tabix.
      READ TABLE lt_jobs INTO DATA(ls_job)
           WITH TABLE KEY jobname  = ls_res-jobname
                          jobcount = ls_res-jobcount.
      IF sy-subrc <> 0.
        CLEAR ls_job.
      ENDIF.
      DATA(lv_action) = SWITCH ty_action( ls_res-req_status
                                          WHEN gc_req_susp THEN gc_act_susp
                                          WHEN gc_req_rele THEN gc_act_rele
                                          WHEN gc_req_excl THEN gc_act_excl
                                          ELSE                  gc_act_rej ).
      APPEND VALUE zbtctrns_log( mandt      = sy-mandt
                                 run_id     = mv_run_id
                                 jobname    = COND #( WHEN ls_res-jobname IS INITIAL THEN '-' ELSE ls_res-jobname )
                                 jobcount   = COND #( WHEN ls_res-jobcount IS INITIAL
                                                      THEN |ROW{ lv_tabix WIDTH = 5 ALIGN = RIGHT PAD = '0' }|
                                                      ELSE ls_res-jobcount )
                                 action     = lv_action
                                 run_mode   = gc_mode_sel
                                 method     = SWITCH ty_method( ls_res-req_status
                                                                WHEN gc_req_susp THEN gc_meth_upg
                                                                WHEN gc_req_rele THEN gc_meth_mod
                                                                ELSE                  space )
                                 old_status = ls_res-old_status
                                 new_status = COND #( WHEN ls_res-new_status IS NOT INITIAL
                                                      THEN ls_res-new_status
                                                      ELSE ls_res-old_status )
                                 created_on = ls_job-sdldate
                                 created_at = ls_job-sdltime
                                 username   = sy-uname
                                 log_date   = sy-datum
                                 log_time   = sy-uzeit
                                 message    = |{ ls_res-result }: { ls_res-message }| ) TO lt_log.
    ENDLOOP.
    INSERT zbtctrns_log FROM TABLE @lt_log ACCEPTING DUPLICATE KEYS.
    COMMIT WORK.
  ENDMETHOD.

  METHOD suspend_all.
    DATA lt_before TYPE tt_tbtco.

    " Read-only snapshot of all released jobs (TBTCO is never written here)
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @lt_before
      WHERE status = @gc_st_rel.
    IF lt_before IS INITIAL.
      add_result( iv_req     = gc_req_susp
                  iv_result  = gc_res_skip
                  iv_message = `No released jobs found; nothing to suspend` ).
      RETURN.
    ENDIF.

    IF mv_test = abap_true.
      LOOP AT lt_before INTO DATA(ls_job).
        IF is_btctrns1_excluded( ls_job-jobname ) = abap_true.
          add_result( iv_jobname  = ls_job-jobname
                      iv_jobcount = ls_job-jobcount
                      iv_old      = ls_job-status
                      iv_req      = gc_req_susp
                      iv_result   = gc_res_skip
                      iv_message  = `Excluded by standard report BTCTRNS1` ).
        ELSE.
          add_result( iv_jobname  = ls_job-jobname
                      iv_jobcount = ls_job-jobcount
                      iv_old      = ls_job-status
                      iv_req      = gc_req_susp
                      iv_result   = gc_res_ok
                      iv_message  = `Test run: BTCTRNS1 would suspend this job (Released -> 'Z')` ).
        ENDIF.
      ENDLOOP.
      RETURN.
    ENDIF.

    mv_program_output = run_standard_program( iv_suspend = abap_true ).
    compare_after_submit( it_before = lt_before
                          iv_action = gc_act_susp
                          iv_old    = gc_st_rel
                          iv_new    = gc_st_susp
                          iv_req    = gc_req_susp ).
  ENDMETHOD.

  METHOD release_all.
    DATA lt_before TYPE tt_tbtco.

    " All jobs in status 'Z' (suspended by BTCTRNS1 or by an upgrade)
    SELECT jobname, jobcount, status, sdldate, sdltime
      FROM tbtco
      INTO TABLE @lt_before
      WHERE status = @gc_st_susp.
    IF lt_before IS INITIAL.
      add_result( iv_req     = gc_req_rele
                  iv_result  = gc_res_skip
                  iv_message = `No suspended ('Z') jobs found; nothing to release` ).
      RETURN.
    ENDIF.

    IF mv_test = abap_true.
      LOOP AT lt_before INTO DATA(ls_job).
        add_result( iv_jobname  = ls_job-jobname
                    iv_jobcount = ls_job-jobcount
                    iv_old      = ls_job-status
                    iv_req      = gc_req_rele
                    iv_result   = gc_res_ok
                    iv_message  = `Test run: BTCTRNS2 would release this job ('Z' -> Released)` ).
      ENDLOOP.
      RETURN.
    ENDIF.

    mv_program_output = run_standard_program( iv_suspend = abap_false ).
    compare_after_submit( it_before = lt_before
                          iv_action = gc_act_rele
                          iv_old    = gc_st_susp
                          iv_new    = gc_st_rel
                          iv_req    = gc_req_rele ).
  ENDMETHOD.

  METHOD run_standard_program.
    DATA lt_list  TYPE STANDARD TABLE OF abaplist.
    DATA lt_ascii TYPE STANDARD TABLE OF char255.

    IF iv_suspend = abap_true.
      SUBMIT btctrns1 EXPORTING LIST TO MEMORY AND RETURN.
    ELSE.
      SUBMIT btctrns2 EXPORTING LIST TO MEMORY AND RETURN.
    ENDIF.

    " Capture the list output of the standard report for the ALV header
    CALL FUNCTION 'LIST_FROM_MEMORY'
      TABLES
        listobject = lt_list
      EXCEPTIONS
        not_found  = 1
        OTHERS     = 2.
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.
    CALL FUNCTION 'LIST_TO_ASCI'
      TABLES
        listasci           = lt_ascii
        listobject         = lt_list
      EXCEPTIONS
        empty_list         = 1
        list_index_invalid = 2
        OTHERS             = 3.
    IF sy-subrc = 0.
      LOOP AT lt_ascii INTO DATA(lv_line).
        CONDENSE lv_line.
        IF lv_line IS NOT INITIAL AND lv_line CN '-|'.
          rv_text = COND #( WHEN rv_text IS INITIAL
                            THEN CONV string( lv_line )
                            ELSE |{ rv_text } / { lv_line }| ).
        ENDIF.
      ENDLOOP.
    ENDIF.
    CALL FUNCTION 'LIST_FREE_MEMORY'
      TABLES
        listobject = lt_list.
  ENDMETHOD.

  METHOD compare_after_submit.
    DATA lt_after TYPE tt_tbtco_sorted.

    " Re-read the status of every job in the snapshot (read-only)
    IF it_before IS NOT INITIAL.
      SELECT jobname, jobcount, status, sdldate, sdltime
        FROM tbtco
        INTO TABLE @lt_after
        FOR ALL ENTRIES IN @it_before
        WHERE jobname  = @it_before-jobname
          AND jobcount = @it_before-jobcount.
    ENDIF.

    LOOP AT it_before INTO DATA(ls_before).
      READ TABLE lt_after INTO DATA(ls_after)
           WITH TABLE KEY jobname  = ls_before-jobname
                          jobcount = ls_before-jobcount.
      IF sy-subrc <> 0.
        add_result( iv_jobname  = ls_before-jobname
                    iv_jobcount = ls_before-jobcount
                    iv_old      = ls_before-status
                    iv_req      = iv_req
                    iv_result   = gc_res_skip
                    iv_message  = `Job no longer exists` ).
      ELSEIF ls_after-status = iv_new.
        DATA(lv_msg) = COND string( WHEN iv_action = gc_act_susp
                                    THEN `Suspended by BTCTRNS1 (Released -> 'Z')`
                                    ELSE `Released by BTCTRNS2 ('Z' -> Released)` ).
        IF write_log( iv_action     = iv_action
                      iv_mode       = gc_mode_all
                      iv_method     = gc_meth_trns
                      iv_jobname    = ls_before-jobname
                      iv_jobcount   = ls_before-jobcount
                      iv_old        = iv_old
                      iv_new        = iv_new
                      iv_created_on = ls_before-sdldate
                      iv_created_at = ls_before-sdltime
                      iv_message    = lv_msg ) = abap_false.
          lv_msg = |{ lv_msg }; the log entry failed|.
        ENDIF.
        add_result( iv_jobname  = ls_before-jobname
                    iv_jobcount = ls_before-jobcount
                    iv_old      = iv_old
                    iv_req      = iv_req
                    iv_result   = gc_res_ok
                    iv_message  = lv_msg ).
      ELSE.
        add_result( iv_jobname  = ls_before-jobname
                    iv_jobcount = ls_before-jobcount
                    iv_old      = ls_before-status
                    iv_req      = iv_req
                    iv_result   = gc_res_skip
                    iv_message  = |Not changed by the standard report (current status '{ ls_after-status }')| ).
      ENDIF.
    ENDLOOP.
    COMMIT WORK.
  ENDMETHOD.
ENDCLASS.

" -----------------------------------------------------------------------
" ALV output with summary
" -----------------------------------------------------------------------
CLASS lcl_report DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS display IMPORTING io_service  TYPE REF TO lcl_job_service
                                    iv_title    TYPE string
                                    iv_show_row TYPE abap_bool.

  PRIVATE SECTION.
    CLASS-DATA gt_result TYPE tt_result.

    CLASS-METHODS set_texts IMPORTING io_columns TYPE REF TO cl_salv_columns_table
                                      iv_name    TYPE lvc_fname
                                      iv_short   TYPE scrtext_s
                                      iv_long    TYPE scrtext_l.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.
  METHOD display.
    DATA lo_alv  TYPE REF TO cl_salv_table.
    DATA lv_ok   TYPE i.
    DATA lv_skip TYPE i.
    DATA lv_err  TYPE i.

    gt_result = io_service->mt_result.
    LOOP AT gt_result INTO DATA(ls_result).
      CASE ls_result-result.
        WHEN gc_res_ok. lv_ok = lv_ok + 1.
        WHEN gc_res_skip. lv_skip = lv_skip + 1.
        WHEN OTHERS. lv_err = lv_err + 1.
      ENDCASE.
    ENDLOOP.
    DATA(lv_summary) =
      |Total rows: { lines( gt_result ) }   | &&
      |{ COND string( WHEN io_service->mv_test = abap_true THEN `Would change` ELSE `Changed` ) }: { lv_ok }   | &&
      |Skipped: { lv_skip }   Errors: { lv_err }|.

    TRY.
        cl_salv_table=>factory( IMPORTING r_salv_table = lo_alv
                                CHANGING  t_table      = gt_result ).
      CATCH cx_salv_msg INTO DATA(lx_salv).
        DATA(lv_text) = lx_salv->get_text( ).
        MESSAGE lv_text TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
    ENDTRY.

    lo_alv->get_functions( )->set_all( abap_true ).
    lo_alv->get_display_settings( )->set_striped_pattern( abap_true ).
    lo_alv->get_display_settings( )->set_list_header( CONV #( iv_title ) ).

    DATA(lo_columns) = lo_alv->get_columns( ).
    lo_columns->set_optimize( abap_true ).
    TRY.
        DATA(lo_icon) = CAST cl_salv_column_table( lo_columns->get_column( 'ICON' ) ).
        lo_icon->set_icon( if_salv_c_bool_sap=>true ).
        lo_columns->get_column( 'ROW_NO' )->set_visible(
                                             COND #( WHEN iv_show_row = abap_true
                                                     THEN if_salv_c_bool_sap=>true
                                                     ELSE if_salv_c_bool_sap=>false ) ).
      CATCH cx_salv_not_found.
    ENDTRY.
    set_texts( io_columns = lo_columns
               iv_name    = 'ICON'
               iv_short   = 'Light'
               iv_long    = 'Result light' ).
    set_texts( io_columns = lo_columns
               iv_name    = 'ROW_NO'
               iv_short   = 'Row'
               iv_long    = 'Excel row' ).
    set_texts( io_columns = lo_columns
               iv_name    = 'OLD_STATUS'
               iv_short   = 'Old stat.'
               iv_long    = 'Old status' ).
    set_texts( io_columns = lo_columns
               iv_name    = 'NEW_STATUS'
               iv_short   = 'New stat.'
               iv_long    = 'New status' ). "
    set_texts( io_columns = lo_columns
               iv_name    = 'REQ_STATUS'
               iv_short   = 'Requested'
               iv_long    = 'Requested status' ).
    set_texts( io_columns = lo_columns
               iv_name    = 'RESULT'
               iv_short   = 'Result'
               iv_long    = 'Result' ).
    set_texts( io_columns = lo_columns
               iv_name    = 'MESSAGE'
               iv_short   = 'Message'
               iv_long    = 'Message' ).

    " Header with the summary line
    DATA(lo_grid) = NEW cl_salv_form_layout_grid( ).
    lo_grid->create_header_information( row    = 1
                                        column = 1
                                        text   = iv_title ).
    lo_grid->create_text( row    = 2
                          column = 1
                          text   = lv_summary ).
    lo_grid->create_text( row    = 3
                          column = 1
                          text   = |Run ID: { io_service->mv_run_id }   | &&
                                   |{ COND string( WHEN io_service->mv_test = abap_true
                                                   THEN `TEST RUN - nothing was changed`
                                                   ELSE `LIVE RUN` ) }| ).
    IF io_service->mv_program_output IS NOT INITIAL.
      lo_grid->create_text( row    = 4
                            column = 1
                            text   = |Standard report output: { io_service->mv_program_output }| ).
    ENDIF.
    lo_alv->set_top_of_list( lo_grid ).

    MESSAGE lv_summary TYPE 'S'.
    lo_alv->display( ).
  ENDMETHOD.

  METHOD set_texts.
    TRY.
        DATA(lo_column) = io_columns->get_column( iv_name ).
        lo_column->set_short_text( iv_short ).
        lo_column->set_medium_text( CONV scrtext_m( iv_long ) ).
        lo_column->set_long_text( iv_long ).
      CATCH cx_salv_not_found.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.


" -----------------------------------------------------------------------
" Application flow
" -----------------------------------------------------------------------
CLASS lcl_app DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS run.
ENDCLASS.


CLASS lcl_app IMPLEMENTATION.
  METHOD run.
    DATA lv_title TYPE string.
    DATA lt_rows  TYPE tt_xls_row.

    IF ( rb_xls = abap_true OR rb_xlsus = abap_true ) AND sy-batch = abap_true. "
      MESSAGE 'The Excel upload needs a dialog session; it cannot run in background'(e02)
              TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    DATA(lo_service) = NEW lcl_job_service( iv_test = p_test
                                            iv_user = p_user
                                            it_excl = s_excl[]
                                            it_rjob = s_rjob[] ).

    TRY.
        CASE abap_true.
          WHEN rb_xls.
            lv_title = `Process Excel list (selective)`.
            lt_rows = lcl_excel=>read( CONV #( p_file ) ).
            IF lt_rows IS INITIAL.
              RAISE EXCEPTION TYPE lcx_error
                EXPORTING
                  iv_text = `The Excel file contains no data rows`.
            ENDIF.
            IF line_exists( lt_rows[ status = gc_req_rele ] ).
              lo_service->check_authority( iv_actvt = gc_actvt_rele
                                           iv_scope = gc_mode_sel ).
            ENDIF.
            IF        line_exists( lt_rows[ status = gc_req_susp ] )
               OR NOT line_exists( lt_rows[ status = gc_req_rele ] ).
              lo_service->check_authority( iv_actvt = gc_actvt_susp
                                           iv_scope = gc_mode_sel ).
            ENDIF.
            lo_service->process_excel( lt_rows ).
            " Begin of change
          WHEN rb_xlsus.
            lv_title = `Excel: suspend / exclude / release (BP_UPGRADE_BEGIN)`.
            lcl_excel=>read_excel_suspend( EXPORTING iv_file     = CONV #( p_file )
                                           IMPORTING et_rows     = DATA(lt_srows)
                                                     et_rejected = DATA(lt_rej) ).
            IF lt_srows IS INITIAL AND lt_rej IS INITIAL.
              RAISE EXCEPTION TYPE lcx_error
                EXPORTING
                  iv_text = `The Excel file contains no data rows`.
            ENDIF.
            lo_service->process_excel_suspend( it_rows     = lt_srows
                                               it_rejected = lt_rej ).
          WHEN rb_rsel.
            lv_title = `Release suspended jobs (selective)`.
            lo_service->check_authority( iv_actvt = gc_actvt_rele
                                         iv_scope = gc_mode_sel ).
            lo_service->release_by_name_list( ). "
          WHEN rb_sall.
            lv_title = `Suspend all jobs (BTCTRNS1)`.
            lo_service->check_authority( iv_actvt = gc_actvt_susp
                                         iv_scope = gc_mode_all ).
            lo_service->suspend_all( ).
          WHEN rb_rall.
            lv_title = `Release all jobs (BTCTRNS2)`.
            lo_service->check_authority( iv_actvt = gc_actvt_rele
                                         iv_scope = gc_mode_all ).
            lo_service->release_all( ).
        ENDCASE.
      CATCH lcx_error INTO DATA(lx_error).
        DATA(lv_text) = lx_error->get_text( ).
        MESSAGE lv_text TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
    ENDTRY.

    IF p_test = abap_true.
      lv_title = |{ lv_title } - TEST RUN|.
    ENDIF.
    lcl_report=>display( io_service  = lo_service
                         iv_title    = lv_title
                         iv_show_row = rb_xls ).
  ENDMETHOD.
ENDCLASS.

" -----------------------------------------------------------------------
" Events
" -----------------------------------------------------------------------

INITIALIZATION.
  pb_tmpl = 'Download Excel template'(p01).

AT SELECTION-SCREEN OUTPUT.
  LOOP AT SCREEN.
    CASE screen-group1.
      WHEN 'FIL'.
        screen-active = COND #( WHEN rb_xls = abap_true OR rb_xlsus = abap_true THEN '1' ELSE '0' ). "
      WHEN 'SEL'.
        screen-active = COND #( WHEN rb_xls = abap_true OR rb_rsel = abap_true
                                THEN '1'
                                ELSE '0' ).
      WHEN 'REL'.
        screen-active = COND #( WHEN rb_rsel = abap_true THEN '1' ELSE '0' ).
      WHEN OTHERS.
        CONTINUE.
    ENDCASE.
    MODIFY SCREEN.
  ENDLOOP.
  " Hidden fields must not act on the run
  IF rb_sall = abap_true OR rb_rall = abap_true OR rb_xlsus = abap_true. "
    CLEAR: s_excl,
           s_excl[],
           p_user.
  ENDIF.
  IF rb_rsel = abap_false.
    CLEAR: s_rjob,
           s_rjob[].
  ENDIF.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_file.
  lcl_excel=>f4_file( CHANGING cv_file = p_file ).

AT SELECTION-SCREEN.
  CASE sscrfields-ucomm.
    WHEN 'TMPL'.
      lcl_excel=>download_template( iv_susp = rb_xlsus ). "
    WHEN 'ONLI' OR 'PRIN' OR 'SJOB'.
      IF ( rb_xls = abap_true OR rb_xlsus = abap_true ) AND p_file IS INITIAL. "
        MESSAGE 'Enter the path of the Excel file'(e01) TYPE 'E'.
      ENDIF.
  ENDCASE.

START-OF-SELECTION.
  lcl_app=>run( ).