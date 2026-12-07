*&---------------------------------------------------------------------*
*& Report  ZSD_MASS_SO_UPLOAD
*& Περιγραφή : Μαζική δημιουργία παραγγελίας πώλησης ανταλλακτικών
*&             (όπως VA01) από αρχείο Excel.
*&             Στήλη A = κωδικός υλικού, στήλη B = ποσότητα.
*&             Τα στοιχεία επικεφαλίδας (τύπος, περιοχή πωλήσεων,
*&             πελάτης) δίνονται στην οθόνη επιλογών.
*& Δημιουργός  : Dimitris Kyriakou (SAP ABAP Developer)
*& Ημερομηνία: 07.12.2026
*& Ticket     : TC #3568
*&---------------------------------------------------------------------*
REPORT zsd_mass_so_upload.

INCLUDE <icon>.

*----------------------------------------------------------------------*
* ΔΗΛΩΣΕΙΣ
*----------------------------------------------------------------------*
* Μία γραμμή όπως διαβάστηκε από το Excel (κείμενο, χωρίς μετατροπές)
TYPES: BEGIN OF ty_raw,
         excel_row TYPE i,
         material  TYPE char50,
         quantity  TYPE char50,
       END OF ty_raw.

* Μία γραμμή του ALV αποτελεσμάτων (μία ανά γραμμή του Excel)
TYPES: BEGIN OF ty_output,
         status    TYPE icon_d,
         excel_row TYPE i,
         matnr     TYPE mara-matnr,
         maktx     TYPE makt-maktx,
         kwmeng    TYPE vbap-kwmeng,
         vrkme     TYPE vbap-vrkme,
         posnr     TYPE vbap-posnr,
         vbeln     TYPE vbak-vbeln,
         message   TYPE bapi_msg,
       END OF ty_output.

* Μία θέση της παραγγελίας (οι διπλοί κωδικοί έχουν ήδη ενωθεί)
TYPES: BEGIN OF ty_order_item,
         posnr  TYPE vbap-posnr,
         matnr  TYPE mara-matnr,
         kwmeng TYPE vbap-kwmeng,
       END OF ty_order_item.

CONSTANTS:
  gc_status_error   TYPE icon_d VALUE icon_led_red,    "Λάθος
  gc_status_warning TYPE icon_d VALUE icon_led_yellow, "Προσοχή
  gc_status_ok      TYPE icon_d VALUE icon_led_green,  "Εντάξει
  gc_role_sold_to   TYPE parvw VALUE 'AG',            "Εντολέας
  gc_role_ship_to   TYPE parvw VALUE 'WE',            "Παραλήπτης
  gc_first_schedule TYPE etenr VALUE '0001',          "1η γραμμή επιμερισμού
  gc_posnr_step     TYPE vbap-posnr VALUE '000010',   "Βήμα αρίθμησης θέσεων
  gc_col_material   TYPE i VALUE 1,                   "Στήλη A
  gc_col_quantity   TYPE i VALUE 2,                   "Στήλη B
  gc_max_rows       TYPE i VALUE 9999,                "Μέγιστες γραμμές Excel
  gc_msg_error      TYPE bapi_mtype VALUE 'E',
  gc_msg_abort      TYPE bapi_mtype VALUE 'A',
  gc_insert         TYPE updkz_d VALUE 'I',
  gc_param_item     TYPE bapi_param VALUE 'SALES_ITEM_IN',
  gc_augru_stock    TYPE augru VALUE 'S01',          "Order reason: 01 Stock Order
  gc_msgid_v4       TYPE symsgid VALUE 'V4',          "Γενικό μήνυμα
  gc_msgno_not_saved TYPE symsgno VALUE '219',        "«δεν αποθηκεύτηκε»
  gc_msgno_error_in  TYPE symsgno VALUE '248'.        "«Error in SALES_ITEM_IN»

DATA: gt_raw    TYPE STANDARD TABLE OF ty_raw,
      gt_output TYPE STANDARD TABLE OF ty_output,
      gt_items  TYPE STANDARD TABLE OF ty_order_item,
      go_alv    TYPE REF TO cl_salv_table.

*----------------------------------------------------------------------*
* ΟΘΟΝΗ ΕΠΙΛΟΓΩΝ
*----------------------------------------------------------------------*
SELECTION-SCREEN BEGIN OF BLOCK b01 WITH FRAME TITLE gv_b01.
PARAMETERS: p_file  TYPE localfile OBLIGATORY,
            cb_head AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN END OF BLOCK b01.

SELECTION-SCREEN BEGIN OF BLOCK b02 WITH FRAME TITLE gv_b02.
PARAMETERS: p_auart TYPE vbak-auart OBLIGATORY,
            p_vkorg TYPE vbak-vkorg OBLIGATORY,
            p_vtweg TYPE vbak-vtweg OBLIGATORY,
            p_spart TYPE vbak-spart OBLIGATORY,
            p_kunnr TYPE kna1-kunnr OBLIGATORY,
            p_kunwe TYPE kna1-kunnr,
            p_werks TYPE vbap-werks,
            p_bstkd TYPE vbkd-bstkd,
            p_vdatu TYPE vbak-vdatu OBLIGATORY DEFAULT sy-datum,
            p_zterm TYPE vbkd-zterm,
            p_augru TYPE vbak-augru DEFAULT gc_augru_stock.
SELECTION-SCREEN END OF BLOCK b02.

SELECTION-SCREEN BEGIN OF BLOCK b03 WITH FRAME TITLE gv_b03.
PARAMETERS: cb_test AS CHECKBOX DEFAULT 'X'.
SELECTION-SCREEN END OF BLOCK b03.

*----------------------------------------------------------------------*
* ΑΡΧΙΚΟΠΟΙΗΣΗ
*----------------------------------------------------------------------*
INITIALIZATION.
  PERFORM set_selection_texts.

*----------------------------------------------------------------------*
* ΕΛΕΓΧΟΙ ΟΘΟΝΗΣ
*----------------------------------------------------------------------*
AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_file.
  PERFORM f4_file CHANGING p_file.

AT SELECTION-SCREEN.
  PERFORM check_customer.

*----------------------------------------------------------------------*
* ΚΥΡΙΟ ΠΡΟΓΡΑΜΜΑ
*----------------------------------------------------------------------*
START-OF-SELECTION.
  PERFORM read_excel.
  PERFORM convert_lines.
  PERFORM check_materials.
  PERFORM build_order_items.
  PERFORM create_sales_order.

END-OF-SELECTION.
  IF gt_output IS INITIAL.
    RETURN.
  ENDIF.
  PERFORM display_alv.

*----------------------------------------------------------------------*
* FORMs
*----------------------------------------------------------------------*

*&---------------------------------------------------------------------*
*& Κείμενα οθόνης επιλογών μέσα από τον κώδικα (αντί για SE38 →
*& Text elements), ώστε το πρόγραμμα να είναι αυτόνομο.
*& - Τίτλοι πλαισίων: οι μεταβλητές gv_b01..gv_b03 δημιουργούνται
*&   αυτόματα από το SAP επειδή δηλώθηκαν στο FRAME TITLE.
*& - Κείμενα παραμέτρων: το SAP κρατάει για κάθε παράμετρο ένα κρυφό
*&   πεδίο %_<ΠΑΡΑΜΕΤΡΟΣ>_%_APP_%-TEXT με το κείμενο που φαίνεται
*&   αριστερά της. Αν προστεθεί νέα παράμετρος, προσθέτουμε γραμμή εδώ.
*& Τα text symbols στον κώδικα γράφονται ως 'κείμενο'(nnn): αν δεν
*& υπάρχει το TEXT-nnn στο SE38, το SAP δείχνει το κείμενο του κώδικα.
*&---------------------------------------------------------------------*
FORM set_selection_texts.

  gv_b01 = 'Excel file'.
  gv_b02 = 'Order data'.
  gv_b03 = 'Execution'.

  %_p_file_%_app_%-text  = 'Excel file'.
  %_cb_head_%_app_%-text = 'First row is header'.
  %_p_auart_%_app_%-text = 'Sales Doc. Type'.
  %_p_vkorg_%_app_%-text = 'Sales Organization'.
  %_p_vtweg_%_app_%-text = 'Distribution Channel'.
  %_p_spart_%_app_%-text = 'Division'.
  %_p_kunnr_%_app_%-text = 'Sold-To Party'.
  %_p_kunwe_%_app_%-text = 'Ship-To Party'.
  %_p_werks_%_app_%-text = 'Deliver.Plant'.
  %_p_bstkd_%_app_%-text = 'PO Number'.
  %_p_vdatu_%_app_%-text = 'Req. deliv.date'.
  %_p_zterm_%_app_%-text = 'Payment terms'.
  %_p_augru_%_app_%-text = 'Order reason'.
  %_cb_test_%_app_%-text = 'Test run'.

ENDFORM.

*&---------------------------------------------------------------------*
*& Παράθυρο επιλογής αρχείου Excel από τον υπολογιστή του χρήστη
*&---------------------------------------------------------------------*
FORM f4_file CHANGING cv_file TYPE localfile.

  DATA: lt_files TYPE filetable,
        lv_rc    TYPE i.

  CALL METHOD cl_gui_frontend_services=>file_open_dialog
    EXPORTING
      file_filter             = cl_gui_frontend_services=>filetype_excel
    CHANGING
      file_table              = lt_files
      rc                      = lv_rc
    EXCEPTIONS
      OTHERS                  = 1.
  IF sy-subrc <> 0.
    RETURN.
  ENDIF.

  READ TABLE lt_files INTO DATA(ls_file) INDEX 1.
  IF sy-subrc = 0.
    cv_file = ls_file-filename.
  ENDIF.

ENDFORM.

*&---------------------------------------------------------------------*
*& Έλεγχος ότι ο πελάτης (εντολέας) είναι ανοιγμένος στην περιοχή
*& πωλήσεων της οθόνης, ώστε να μην φτάσουμε στο BAPI για να το μάθουμε
*&---------------------------------------------------------------------*
FORM check_customer.

  DATA: lv_kunnr TYPE knvv-kunnr.

  IF p_kunnr IS INITIAL OR p_vkorg IS INITIAL.
    RETURN.
  ENDIF.

  SELECT SINGLE kunnr FROM knvv INTO @lv_kunnr
    WHERE kunnr = @p_kunnr
      AND vkorg = @p_vkorg
      AND vtweg = @p_vtweg
      AND spart = @p_spart.
  IF sy-subrc <> 0.
    MESSAGE 'Customer is not defined in this sales area'(003) TYPE 'E'.
  ENDIF.

ENDFORM.

*&---------------------------------------------------------------------*
*& Ανάγνωση των στηλών A και B του Excel στον πίνακα gt_raw
*& Το ALSM διαβάζει το αρχείο μέσω του Excel του υπολογιστή (OLE),
*& άρα δουλεύει μόνο σε foreground και θέλει εγκατεστημένο Excel.
*&---------------------------------------------------------------------*
FORM read_excel.

  DATA: lt_cells     TYPE STANDARD TABLE OF alsmex_tabline,
        ls_raw       TYPE ty_raw,
        lv_filename  TYPE rlgrap-filename,
        lv_begin_row TYPE i,
        lv_last_row  TYPE i,
        lv_col       TYPE i.

  lv_filename = p_file.

* Αν η 1η γραμμή είναι επικεφαλίδες στηλών, ξεκινάμε από τη 2η
  IF cb_head = abap_true.
    lv_begin_row = 2.
  ELSE.
    lv_begin_row = 1.
  ENDIF.

  CALL FUNCTION 'ALSM_EXCEL_TO_INTERNAL_TABLE'
    EXPORTING
      filename                = lv_filename
      i_begin_col             = gc_col_material
      i_begin_row             = lv_begin_row
      i_end_col               = gc_col_quantity
      i_end_row               = gc_max_rows
    TABLES
      intern                  = lt_cells
    EXCEPTIONS
      inconsistent_parameters = 1
      upload_ole              = 2
      OTHERS                  = 3.
  IF sy-subrc <> 0.
    MESSAGE 'Error reading the Excel file'(002) TYPE 'S' DISPLAY LIKE 'E'.
    LEAVE LIST-PROCESSING.
  ENDIF.

  IF lt_cells IS INITIAL.
    MESSAGE 'No lines found in the Excel file'(001) TYPE 'S' DISPLAY LIKE 'E'.
    LEAVE LIST-PROCESSING.
  ENDIF.

* Το ALSM γυρίζει ένα κελί ανά γραμμή του πίνακα (γραμμή, στήλη, τιμή).
* Τα μαζεύουμε σε μία γραμμή ανά γραμμή του Excel.
* Τα κενά κελιά δεν επιστρέφονται, άρα οι κενές γραμμές πέφτουν μόνες τους.
  SORT lt_cells BY row col.

  LOOP AT lt_cells INTO DATA(ls_cell).

*   Αλλαγή γραμμής Excel: κρατάμε την προηγούμενη και ξεκινάμε νέα
    IF ls_cell-row <> lv_last_row.
      IF lv_last_row IS NOT INITIAL.
        APPEND ls_raw TO gt_raw.
      ENDIF.
      CLEAR ls_raw.
      lv_last_row = ls_cell-row.
*     Το ALSM μετράει από τη γραμμή έναρξης, εμείς θέλουμε τον
*     πραγματικό αριθμό γραμμής του Excel για να τον δει ο χρήστης
      ls_raw-excel_row = ls_cell-row + lv_begin_row - 1.
    ENDIF.

    lv_col = ls_cell-col.
    CASE lv_col.
      WHEN gc_col_material.
        ls_raw-material = ls_cell-value.
      WHEN gc_col_quantity.
        ls_raw-quantity = ls_cell-value.
    ENDCASE.

  ENDLOOP.

  IF lv_last_row IS NOT INITIAL.
    APPEND ls_raw TO gt_raw.
  ENDIF.

ENDFORM.

*&---------------------------------------------------------------------*
*& Μετατροπή κάθε γραμμής Excel σε κωδικό υλικού SAP και ποσότητα,
*& με τους πρώτους απλούς ελέγχους (κενό υλικό, λάθος ποσότητα)
*&---------------------------------------------------------------------*
FORM convert_lines.

  DATA: ls_output   TYPE ty_output,
        lv_material TYPE char50,
        lv_qty_ok   TYPE abap_bool.

  LOOP AT gt_raw INTO DATA(ls_raw).

    CLEAR ls_output.
    ls_output-excel_row = ls_raw-excel_row.
    ls_output-status    = gc_status_ok.

*   Κωδικός υλικού: χωρίς κενά και με κεφαλαία, όπως στο SAP
    lv_material = ls_raw-material.
    CONDENSE lv_material.
    TRANSLATE lv_material TO UPPER CASE.

    IF lv_material IS INITIAL.
      PERFORM set_error USING 'Material number is empty'(004) CHANGING ls_output.
      APPEND ls_output TO gt_output.
      CONTINUE.
    ENDIF.

*   Εσωτερική μορφή υλικού (π.χ. αριθμητικοί κωδικοί με μηδενικά μπροστά)
    CALL FUNCTION 'CONVERSION_EXIT_MATN1_INPUT'
      EXPORTING
        input        = lv_material
      IMPORTING
        output       = ls_output-matnr
      EXCEPTIONS
        length_error = 1
        OTHERS       = 2.
    IF sy-subrc <> 0.
      CONCATENATE 'Invalid material number:'(005) lv_material INTO ls_output-message
        SEPARATED BY space.
      ls_output-status = gc_status_error.
      APPEND ls_output TO gt_output.
      CONTINUE.
    ENDIF.

*   Ποσότητα
    PERFORM convert_quantity USING    ls_raw-quantity
                             CHANGING ls_output-kwmeng
                                      lv_qty_ok.
    IF lv_qty_ok = abap_false.
      PERFORM set_error USING 'Invalid quantity'(006) CHANGING ls_output.
    ELSEIF ls_output-kwmeng <= 0.
      PERFORM set_error USING 'Quantity must be greater than 0'(007) CHANGING ls_output.
    ENDIF.

    APPEND ls_output TO gt_output.

  ENDLOOP.

ENDFORM.

*&---------------------------------------------------------------------*
*& Μετατροπή του κειμένου ποσότητας του Excel σε αριθμό.
*& Με ελληνικές ρυθμίσεις το Excel δίνει π.χ. «1.250,5»: αν υπάρχει
*& κόμμα, το θεωρούμε υποδιαστολή και σβήνουμε τις τελείες χιλιάδων.
*&---------------------------------------------------------------------*
FORM convert_quantity USING    iv_text TYPE clike
                      CHANGING cv_qty  TYPE vbap-kwmeng
                               cv_ok   TYPE abap_bool.

  DATA: lv_text TYPE char50.

  CLEAR cv_qty.
  cv_ok = abap_false.

  lv_text = iv_text.
  CONDENSE lv_text NO-GAPS.
  IF lv_text IS INITIAL.
    RETURN.
  ENDIF.

  FIND ',' IN lv_text.
  IF sy-subrc = 0.
    REPLACE ALL OCCURRENCES OF '.' IN lv_text WITH ``.
    REPLACE ALL OCCURRENCES OF ',' IN lv_text WITH '.'.
  ENDIF.

  TRY.
      cv_qty = lv_text.
      cv_ok  = abap_true.
    CATCH cx_sy_conversion_no_number cx_sy_conversion_overflow.
      cv_ok = abap_false.
  ENDTRY.

ENDFORM.

*&---------------------------------------------------------------------*
*& Έλεγχος υλικών στη βάση: υπάρχει, δεν είναι για διαγραφή, έχει
*& όψη πωλήσεων στην περιοχή της παραγγελίας και (αν δόθηκε) εργοστάσιο.
*& Ξεχωριστά SELECT με FOR ALL ENTRIES γιατί κάθε πίνακας δίνει
*& διαφορετικό μήνυμα λάθους και έτσι ο έλεγχος διαβάζεται ένα-ένα.
*&---------------------------------------------------------------------*
FORM check_materials.

  TYPES: BEGIN OF ty_matnr,
           matnr TYPE mara-matnr,
         END OF ty_matnr.

  DATA: lt_matnr TYPE STANDARD TABLE OF ty_matnr,
        ls_matnr TYPE ty_matnr.

* Μοναδικοί κωδικοί από τις γραμμές που πέρασαν τους πρώτους ελέγχους
  LOOP AT gt_output INTO DATA(ls_output) WHERE status <> gc_status_error.
    ls_matnr-matnr = ls_output-matnr.
    APPEND ls_matnr TO lt_matnr.
  ENDLOOP.

  IF lt_matnr IS INITIAL.
    RETURN.
  ENDIF.

  SORT lt_matnr BY matnr.
  DELETE ADJACENT DUPLICATES FROM lt_matnr COMPARING matnr.

* Γενικά στοιχεία υλικού
  SELECT matnr, lvorm, meins FROM mara
    INTO TABLE @DATA(lt_mara)
    FOR ALL ENTRIES IN @lt_matnr
    WHERE matnr = @lt_matnr-matnr.
  SORT lt_mara BY matnr.

* Όψη πωλήσεων για την οργάνωση πωλήσεων / κανάλι της παραγγελίας
  SELECT matnr, lvorm, vrkme FROM mvke
    INTO TABLE @DATA(lt_mvke)
    FOR ALL ENTRIES IN @lt_matnr
    WHERE matnr = @lt_matnr-matnr
      AND vkorg = @p_vkorg
      AND vtweg = @p_vtweg.
  SORT lt_mvke BY matnr.

* Εργοστάσιο παράδοσης: μόνο αν ο χρήστης το έδωσε, αλλιώς το SAP το
* βρίσκει μόνο του (info record πελάτη-υλικού → KNVV-VWERK → MVKE-DWERK)
  IF p_werks IS NOT INITIAL.
    SELECT matnr, lvorm FROM marc
      INTO TABLE @DATA(lt_marc)
      FOR ALL ENTRIES IN @lt_matnr
      WHERE matnr = @lt_matnr-matnr
        AND werks = @p_werks.
    SORT lt_marc BY matnr.
  ENDIF.

* Περιγραφές στη γλώσσα του χρήστη
  SELECT matnr, maktx FROM makt
    INTO TABLE @DATA(lt_makt)
    FOR ALL ENTRIES IN @lt_matnr
    WHERE matnr = @lt_matnr-matnr
      AND spras = @sy-langu.
  SORT lt_makt BY matnr.

  LOOP AT gt_output ASSIGNING FIELD-SYMBOL(<fs_output>)
       WHERE status <> gc_status_error.

*   Περιγραφή (αν δεν υπάρχει, απλά μένει κενή)
    READ TABLE lt_makt INTO DATA(ls_makt)
      WITH KEY matnr = <fs_output>-matnr BINARY SEARCH.
    IF sy-subrc = 0.
      <fs_output>-maktx = ls_makt-maktx.
    ENDIF.

*   Υπάρχει το υλικό;
    READ TABLE lt_mara INTO DATA(ls_mara)
      WITH KEY matnr = <fs_output>-matnr BINARY SEARCH.
    IF sy-subrc <> 0.
      PERFORM set_error USING 'Material does not exist'(008) CHANGING <fs_output>.
      CONTINUE.
    ENDIF.
    IF ls_mara-lvorm = abap_true.
      PERFORM set_error USING 'Material is flagged for deletion'(009) CHANGING <fs_output>.
      CONTINUE.
    ENDIF.
    <fs_output>-vrkme = ls_mara-meins.

*   Έχει όψη πωλήσεων;
    READ TABLE lt_mvke INTO DATA(ls_mvke)
      WITH KEY matnr = <fs_output>-matnr BINARY SEARCH.
    IF sy-subrc <> 0 OR ls_mvke-lvorm = abap_true.
      PERFORM set_error USING 'Material has no sales view for this sales org/channel'(010) CHANGING <fs_output>.
      CONTINUE.
    ENDIF.
*   Μονάδα πώλησης: αν έχει δική της στην όψη πωλήσεων, αυτή υπερισχύει
    IF ls_mvke-vrkme IS NOT INITIAL.
      <fs_output>-vrkme = ls_mvke-vrkme.
    ENDIF.

*   Υπάρχει στο εργοστάσιο; (μόνο αν δόθηκε εργοστάσιο)
    IF p_werks IS NOT INITIAL.
      READ TABLE lt_marc INTO DATA(ls_marc)
        WITH KEY matnr = <fs_output>-matnr BINARY SEARCH.
      IF sy-subrc <> 0 OR ls_marc-lvorm = abap_true.
        PERFORM set_error USING 'Material does not exist in the delivering plant'(011) CHANGING <fs_output>.
        CONTINUE.
      ENDIF.
    ENDIF.

  ENDLOOP.

ENDFORM.

*&---------------------------------------------------------------------*
*& Δημιουργία θέσεων παραγγελίας (10, 20, 30...) από τις σωστές γραμμές.
*& Αν ο ίδιος κωδικός υπάρχει δύο φορές στο Excel, οι ποσότητες
*& ενώνονται σε μία θέση και η διπλή γραμμή σημαδεύεται κίτρινη.
*&---------------------------------------------------------------------*
FORM build_order_items.

  DATA: ls_item       TYPE ty_order_item,
        lv_posnr      TYPE vbap-posnr,
        lv_posnr_text TYPE char6.

  LOOP AT gt_output ASSIGNING FIELD-SYMBOL(<fs_output>)
       WHERE status <> gc_status_error.

*   Υπάρχει ήδη θέση με αυτό το υλικό; Τότε προσθέτουμε την ποσότητα
    READ TABLE gt_items ASSIGNING FIELD-SYMBOL(<fs_item>)
      WITH KEY matnr = <fs_output>-matnr.
    IF sy-subrc = 0.
      <fs_item>-kwmeng   = <fs_item>-kwmeng + <fs_output>-kwmeng.
      <fs_output>-posnr  = <fs_item>-posnr.
      <fs_output>-status = gc_status_warning.
      lv_posnr_text = <fs_item>-posnr.
      SHIFT lv_posnr_text LEFT DELETING LEADING '0'.
      CONCATENATE 'Duplicate material - quantity added to item'(012) lv_posnr_text INTO <fs_output>-message
        SEPARATED BY space.
      CONTINUE.
    ENDIF.

*   Νέα θέση
    lv_posnr = lv_posnr + gc_posnr_step.
    CLEAR ls_item.
    ls_item-posnr  = lv_posnr.
    ls_item-matnr  = <fs_output>-matnr.
    ls_item-kwmeng = <fs_output>-kwmeng.
    APPEND ls_item TO gt_items.

    <fs_output>-posnr = lv_posnr.

  ENDLOOP.

ENDFORM.

*&---------------------------------------------------------------------*
*& Δημιουργία της παραγγελίας με BAPI_SALESORDER_CREATEFROMDAT2.
*& Αν έστω και μία γραμμή του Excel έχει λάθος, ΔΕΝ δημιουργούμε
*& παραγγελία, ώστε ο χρήστης να διορθώσει το αρχείο και να το ξανατρέξει
*& (αλλιώς θα έμενε μισή παραγγελία και θα έπρεπε να βρει τι λείπει).
*&---------------------------------------------------------------------*
FORM create_sales_order.

  DATA: ls_header       TYPE bapisdhd1,
        ls_headerx      TYPE bapisdhd1x,
        lt_bapi_items   TYPE STANDARD TABLE OF bapisditm,
        ls_bapi_item    TYPE bapisditm,
        lt_bapi_itemsx  TYPE STANDARD TABLE OF bapisditmx,
        ls_bapi_itemx   TYPE bapisditmx,
        lt_partners     TYPE STANDARD TABLE OF bapiparnr,
        ls_partner      TYPE bapiparnr,
        lt_schedules    TYPE STANDARD TABLE OF bapischdl,
        ls_schedule     TYPE bapischdl,
        lt_schedulesx   TYPE STANDARD TABLE OF bapischdlx,
        ls_schedulex    TYPE bapischdlx,
        lt_return       TYPE bapiret2_t,
        lv_vbeln        TYPE bapivbeln-vbeln,
        lv_testrun      TYPE bapiflag-bapiflag,
        lv_has_error    TYPE abap_bool,
        lv_message      TYPE bapi_msg.

* Αν υπάρχει γραμμή με λάθος, σταματάμε εδώ
  READ TABLE gt_output TRANSPORTING NO FIELDS
    WITH KEY status = gc_status_error.
  IF sy-subrc = 0.
    MESSAGE 'The file contains errors - sales order not created'(013) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  IF gt_items IS INITIAL.
    MESSAGE 'No lines found in the Excel file'(001) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

* --- Επικεφαλίδα ---
  ls_header-doc_type   = p_auart.
  ls_header-sales_org  = p_vkorg.
  ls_header-distr_chan = p_vtweg.
  ls_header-division   = p_spart.
  ls_header-req_date_h = p_vdatu.
  ls_header-purch_no_c = p_bstkd.

  ls_headerx-updateflag = gc_insert.
  ls_headerx-doc_type   = abap_true.
  ls_headerx-sales_org  = abap_true.
  ls_headerx-distr_chan = abap_true.
  ls_headerx-division   = abap_true.
  ls_headerx-req_date_h = abap_true.
  ls_headerx-purch_no_c = abap_true.

* Payment terms, Order reason: μόνο αν δόθηκαν στην οθόνη.
* Αν στείλουμε 'X' με κενή τιμή, το BAPI σβήνει την πρόταση που φέρνει
* το SAP από τον πελάτη (π.χ. τους όρους πληρωμής του Z015).
  IF p_zterm IS NOT INITIAL.
    ls_header-pmnttrms  = p_zterm.
    ls_headerx-pmnttrms = abap_true.
  ENDIF.
  IF p_augru IS NOT INITIAL.
    ls_header-ord_reason  = p_augru.
    ls_headerx-ord_reason = abap_true.
  ENDIF.

* --- Συνεργάτες: εντολέας πάντα, παραλήπτης μόνο αν δόθηκε ---
* (αν δεν δοθεί, το SAP φέρνει τον παραλήπτη από τον πελάτη)
  ls_partner-partn_role = gc_role_sold_to.
  ls_partner-partn_numb = p_kunnr.
  APPEND ls_partner TO lt_partners.

  IF p_kunwe IS NOT INITIAL.
    CLEAR ls_partner.
    ls_partner-partn_role = gc_role_ship_to.
    ls_partner-partn_numb = p_kunwe.
    APPEND ls_partner TO lt_partners.
  ENDIF.

* --- Θέσεις και γραμμές επιμερισμού ---
* Η ποσότητα μπαίνει στη γραμμή επιμερισμού (REQ_QTY) και όχι στη θέση.
* Αν μπει μόνο στη θέση, η παραγγελία βγαίνει με μηδενική ποσότητα.
  LOOP AT gt_items INTO DATA(ls_item).

    CLEAR: ls_bapi_item, ls_bapi_itemx, ls_schedule, ls_schedulex.

    ls_bapi_item-itm_number = ls_item-posnr.
    ls_bapi_item-material   = ls_item-matnr.
    ls_bapi_item-plant      = p_werks.
    APPEND ls_bapi_item TO lt_bapi_items.

    ls_bapi_itemx-itm_number = ls_item-posnr.
    ls_bapi_itemx-updateflag = gc_insert.
    ls_bapi_itemx-material   = abap_true.
    IF p_werks IS NOT INITIAL.
      ls_bapi_itemx-plant = abap_true.
    ENDIF.
    APPEND ls_bapi_itemx TO lt_bapi_itemsx.

    ls_schedule-itm_number = ls_item-posnr.
    ls_schedule-sched_line = gc_first_schedule.
    ls_schedule-req_qty    = ls_item-kwmeng.
    ls_schedule-req_date   = p_vdatu.
    APPEND ls_schedule TO lt_schedules.

    ls_schedulex-itm_number = ls_item-posnr.
    ls_schedulex-sched_line = gc_first_schedule.
    ls_schedulex-updateflag = gc_insert.
    ls_schedulex-req_qty    = abap_true.
    ls_schedulex-req_date   = abap_true.
    APPEND ls_schedulex TO lt_schedulesx.

  ENDLOOP.

* Δοκιμαστική εκτέλεση: το BAPI κάνει όλους τους ελέγχους χωρίς να σώσει
  lv_testrun = cb_test.

  CALL FUNCTION 'BAPI_SALESORDER_CREATEFROMDAT2'
    EXPORTING
      order_header_in     = ls_header
      order_header_inx    = ls_headerx
      testrun             = lv_testrun
    IMPORTING
      salesdocument       = lv_vbeln
    TABLES
      return              = lt_return
      order_items_in      = lt_bapi_items
      order_items_inx     = lt_bapi_itemsx
      order_partners      = lt_partners
      order_schedules_in  = lt_schedules
      order_schedules_inx = lt_schedulesx.

* Υπάρχει λάθος (E) ή διακοπή (A) στα μηνύματα του BAPI;
  LOOP AT lt_return TRANSPORTING NO FIELDS
       WHERE type = gc_msg_error OR type = gc_msg_abort.
    lv_has_error = abap_true.
    EXIT.
  ENDLOOP.

  IF lv_has_error = abap_true.
    CALL FUNCTION 'BAPI_TRANSACTION_ROLLBACK'.
    PERFORM map_bapi_errors USING lt_return.
    MESSAGE 'Sales order not created'(016) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

* Δοκιμαστική εκτέλεση χωρίς λάθη: τίποτα δεν σώζεται
  IF cb_test = abap_true.
    CALL FUNCTION 'BAPI_TRANSACTION_ROLLBACK'.
    PERFORM set_result USING space 'Test run completed without errors'(014).
    MESSAGE 'Test run completed without errors'(014) TYPE 'S'.
    RETURN.
  ENDIF.

* Κανονική εκτέλεση: αποθήκευση
  CALL FUNCTION 'BAPI_TRANSACTION_COMMIT'
    EXPORTING
      wait = abap_true.

  PERFORM set_result USING lv_vbeln 'Sales order created:'(015).

  CONCATENATE 'Sales order created:'(015) lv_vbeln INTO lv_message SEPARATED BY space.
  MESSAGE lv_message TYPE 'S'.

ENDFORM.

*&---------------------------------------------------------------------*
*& Μεταφορά των λαθών του BAPI στις γραμμές του ALV.
*& Το BAPI γυρίζει δύο είδη λαθών:
*& - γενικά, που λένε μόνο ΠΟΥ έγινε το λάθος: «Error in SALES_ITEM_IN
*&   000010» (V4 248) και «Sales document was not changed» (V4 219)
*& - τα πραγματικά, που λένε ΤΙ πήγε στραβά (π.χ. λείπει κατηγορία
*&   θέσης, εργοστάσιο κλπ). Αυτά συνήθως ΔΕΝ έχουν PARAMETER/ROW.
*& Δείχνουμε τα πραγματικά. Αν έχουν θέση, πάνε στη γραμμή του υλικού,
*& αλλιώς σε όλες τις γραμμές. Τα γενικά μόνο αν δεν υπάρχει τίποτα άλλο.
*&---------------------------------------------------------------------*
FORM map_bapi_errors USING it_return TYPE bapiret2_t.

  DATA: lv_general_message TYPE bapi_msg,
        lv_generic_message TYPE bapi_msg,
        lv_is_generic      TYPE abap_bool.

  LOOP AT it_return INTO DATA(ls_return)
       WHERE type = gc_msg_error OR type = gc_msg_abort.

*   Γενικό μήνυμα; Το κρατάμε στην άκρη μόνο για την περίπτωση
*   που δεν έρθει κανένα πραγματικό
    lv_is_generic = abap_false.
    IF ls_return-id = gc_msgid_v4.
      IF ls_return-number = gc_msgno_not_saved
         OR ls_return-number = gc_msgno_error_in.
        lv_is_generic = abap_true.
      ENDIF.
    ENDIF.
    IF lv_is_generic = abap_true.
      PERFORM append_text USING ls_return-message
                          CHANGING lv_generic_message.
      CONTINUE.
    ENDIF.

*   Πραγματικό λάθος με θέση: στη γραμμή του υλικού
    IF ls_return-parameter = gc_param_item AND ls_return-row > 0.
      READ TABLE gt_items INTO DATA(ls_item) INDEX ls_return-row.
      IF sy-subrc = 0.
        LOOP AT gt_output ASSIGNING FIELD-SYMBOL(<fs_output>)
             WHERE posnr = ls_item-posnr.
          PERFORM add_error USING ls_return-message CHANGING <fs_output>.
        ENDLOOP.
        CONTINUE.
      ENDIF.
    ENDIF.

*   Πραγματικό λάθος χωρίς θέση: θα πάει σε όλες τις γραμμές
    PERFORM append_text USING ls_return-message
                        CHANGING lv_general_message.

  ENDLOOP.

* Κανένα πραγματικό λάθος; Δείχνουμε τουλάχιστον τα γενικά
  IF lv_general_message IS INITIAL.
    READ TABLE gt_output TRANSPORTING NO FIELDS
      WITH KEY status = gc_status_error.
    IF sy-subrc <> 0.
      lv_general_message = lv_generic_message.
    ENDIF.
  ENDIF.

* Τα λάθη χωρίς θέση γράφονται σε όλες τις γραμμές
  IF lv_general_message IS NOT INITIAL.
    LOOP AT gt_output ASSIGNING <fs_output>.
      PERFORM add_error USING lv_general_message CHANGING <fs_output>.
    ENDLOOP.
  ENDIF.

* Ό,τι γραμμή έμεινε χωρίς λάθος, απλά δεν μπήκε στην παραγγελία
  LOOP AT gt_output ASSIGNING <fs_output>
       WHERE status <> gc_status_error.
    <fs_output>-status  = gc_status_warning.
    <fs_output>-message = 'Sales order not created'(016).
  ENDLOOP.

ENDFORM.

*&---------------------------------------------------------------------*
*& Προσθέτει ένα μήνυμα λάθους σε γραμμή του ALV, κρατώντας όσα
*& μηνύματα είχε ήδη (χωρισμένα με « / »)
*&---------------------------------------------------------------------*
FORM add_error USING    iv_message TYPE clike
               CHANGING cs_output  TYPE ty_output.

  cs_output-status = gc_status_error.
  PERFORM append_text USING iv_message CHANGING cs_output-message.

ENDFORM.

*&---------------------------------------------------------------------*
*& Κολλάει ένα κείμενο στο τέλος ενός άλλου, με « / » ανάμεσα
*&---------------------------------------------------------------------*
FORM append_text USING    iv_text   TYPE clike
                 CHANGING cv_target TYPE bapi_msg.

  IF cv_target IS INITIAL.
    cv_target = iv_text.
  ELSE.
    CONCATENATE cv_target iv_text INTO cv_target SEPARATED BY ` / `.
  ENDIF.

ENDFORM.

*&---------------------------------------------------------------------*
*& Αποτέλεσμα επιτυχίας σε όλες τις γραμμές.
*& Οι κίτρινες (διπλοί κωδικοί) κρατάνε το μήνυμά τους.
*&---------------------------------------------------------------------*
FORM set_result USING iv_vbeln   TYPE clike
                      iv_message TYPE clike.

  LOOP AT gt_output ASSIGNING FIELD-SYMBOL(<fs_output>).
    <fs_output>-vbeln = iv_vbeln.
    IF <fs_output>-status = gc_status_ok.
      <fs_output>-message = iv_message.
    ENDIF.
  ENDLOOP.

ENDFORM.

*&---------------------------------------------------------------------*
*& Σημαδεύει μία γραμμή ως λάθος με το μήνυμα που δίνεται
*&---------------------------------------------------------------------*
FORM set_error USING    iv_message TYPE clike
               CHANGING cs_output  TYPE ty_output.

  cs_output-status  = gc_status_error.
  cs_output-message = iv_message.

ENDFORM.

*&---------------------------------------------------------------------*
*& Εμφάνιση αποτελεσμάτων σε ALV (μία γραμμή ανά γραμμή Excel)
*&---------------------------------------------------------------------*
FORM display_alv.

  TRY.
      cl_salv_table=>factory(
        IMPORTING
          r_salv_table = go_alv
        CHANGING
          t_table      = gt_output ).
    CATCH cx_salv_msg.
      RETURN.
  ENDTRY.

  PERFORM set_functions.
  PERFORM set_columns.

  go_alv->display( ).

ENDFORM.

*&---------------------------------------------------------------------*
*& Κουμπιά του ALV (ταξινόμηση, φίλτρο, export σε Excel κλπ)
*&---------------------------------------------------------------------*
FORM set_functions.

  DATA: lo_functions TYPE REF TO cl_salv_functions_list.

  lo_functions = go_alv->get_functions( ).
  lo_functions->set_all( abap_true ).

ENDFORM.

*&---------------------------------------------------------------------*
*& Στήλες του ALV: πλάτος, εικονίδιο κατάστασης, κείμενα
*&---------------------------------------------------------------------*
FORM set_columns.

  DATA: lo_columns TYPE REF TO cl_salv_columns_table,
        lo_column  TYPE REF TO cl_salv_column_table.

  lo_columns = go_alv->get_columns( ).
  lo_columns->set_optimize( abap_true ).

* Η στήλη κατάστασης δείχνει φανάρι (κόκκινο / κίτρινο / πράσινο)
  TRY.
      lo_column ?= lo_columns->get_column( 'STATUS' ).
      lo_column->set_icon( if_salv_c_bool_sap=>true ).
    CATCH cx_salv_not_found.
  ENDTRY.

  PERFORM set_column_text USING lo_columns 'STATUS'    'Status'(017).
  PERFORM set_column_text USING lo_columns 'EXCEL_ROW' 'Excel row'(018).
  PERFORM set_column_text USING lo_columns 'MESSAGE'   'Message'(019).

ENDFORM.

*&---------------------------------------------------------------------*
*& Ίδιο κείμενο σε short / medium / long τίτλο μιας στήλης
*&---------------------------------------------------------------------*
FORM set_column_text USING io_columns TYPE REF TO cl_salv_columns_table
                           iv_name    TYPE clike
                           iv_text    TYPE clike.

  DATA: lo_column TYPE REF TO cl_salv_column,
        lv_name   TYPE lvc_fname,
        lv_short  TYPE scrtext_s,
        lv_medium TYPE scrtext_m,
        lv_long   TYPE scrtext_l.

  lv_name   = iv_name.
  lv_short  = iv_text.
  lv_medium = iv_text.
  lv_long   = iv_text.

  TRY.
      lo_column = io_columns->get_column( lv_name ).
    CATCH cx_salv_not_found.
      RETURN.
  ENDTRY.

  lo_column->set_short_text( lv_short ).
  lo_column->set_medium_text( lv_medium ).
  lo_column->set_long_text( lv_long ).

ENDFORM.
