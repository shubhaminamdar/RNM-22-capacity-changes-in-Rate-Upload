# ZLOG_RATE_UPLOAD_E_P – Cursor Change Analysis (SCARAT21 / SCARAT22 Upload Fix)

**Date:** 06.04.2026
**Program:** `ZLOG_RATE_UPLOAD_E_P` → Include `ZLOG_RATE_UPLOAD_E_P_CLS`
**Scenario:** p_scen = `G`
**Charge Code:** KSCHL = `YP01`

---

## Requirement Summary

Scale Values 21 and 22 (fields `SCARAT21` and `SCARAT22`) were not being uploaded for
Scenario G / KSCHL YP01. The program worked correctly for slab 1 through slab 20.

**Root Cause:**

The `fill_def_scale` FORM (ELSE branch – non E/O scenarios) handles page navigation for the
BDC scale entry screen `SAPLWMMB 6000`. When the slab index satisfies `lw_sclvl MOD 7 = 1`
(i.e., first slab of a new page: slabs 1, 8, 15, **22**, 29 …), the FORM navigates to the
next page using the `=POSI` BDC action which requires a characteristic value in `Y_CHAR_VAL`.

For **1D scale conditions** such as YP01 (freight rate, no position characteristic),
`gt_vfscah_2` has no entry so `lw_val_tmp` remains empty. Passing empty `Y_CHAR_VAL` with
`=POSI` causes BDC to fail at scale page 4 (slab 22+), preventing SCARAT21 and SCARAT22
from being uploaded.

The fix replaces the unconditional `=POSI` call with a conditional:
- **2D scale** (`lw_val_tmp` populated): keep existing `=POSI` navigation unchanged.
- **1D scale / YP01** (`lw_val_tmp` empty): use `=P+` (Page Down) to scroll to the next slab page.

---

## Pre-Requisite – ZLOG_COLM_MAP Configuration

> **This table change must be done BEFORE transporting the code change.**

Add the following rows in customizing table `ZLOG_COLM_MAP` for scenario `G`.
`ZCOLNO` must match the Excel upload template column letter for slabs 21 and 22.

| ZSCENR | ZCOLNO | ZFIELD | ZDESER |
|--------|--------|--------|--------|
| G | `<col for slab 21>` | `SCARAT21` | Rate Slab 21 |
| G | `<col for slab 22>` | `SCARAT22` | Rate Slab 22 |

If KSCHL YP01 has both min and max flags (`lw_indi = 1`), also add:

| ZSCENR | ZCOLNO | ZFIELD | ZDESER |
|--------|--------|--------|--------|
| G | `<col>` | `SCAMIN21` | Min Value Slab 21 |
| G | `<col>` | `SCAMAX21` | Max Value Slab 21 |
| G | `<col>` | `SCAMIN22` | Min Value Slab 22 |
| G | `<col>` | `SCAMAX22` | Max Value Slab 22 |

---

## Marker Convention

All Cursor-generated code sections are wrapped with:
```
"<<< CURSOR GENERATED CODE – BEGIN: [description] >>>
"<<< CURSOR GENERATED CODE – END: [description] >>>
```

---

## Entries Already Present in Code (No Change Needed)

The following PERFORM entries for SCARAT21 and SCARAT22 are **already present** in all
`CASE lw_indi` WHEN blocks. No modification required here.

| WHEN case | lw_indi | SCARAT21 BDC field | SCARAT22 BDC field |
|-----------|---------|--------------------|--------------------|
| `WHEN '1'` (min + rate + max) | 1 | `'SCARAT21' 'VL02(07)'` | `'SCARAT22' 'VL02(01)'` |
| `WHEN '2'` (rate + max) | 2 | `'SCARAT21' 'VL01(07)'` | `'SCARAT22' 'VL01(01)'` |
| `WHEN '3'` (min + rate) | 3 | `'SCARAT21' 'VL02(07)'` | `'SCARAT22' 'VL02(01)'` |
| `WHEN '4'` (rate only – **typical for YP01**) | 4 | `'SCARAT21' 'VL01(07)'` | `'SCARAT22' 'VL01(01)'` |

---

## Section-by-Section Changes

---

### Change 1 – Fix Page Navigation for 1D Scale (SCARAT22 / slab 22+)

**Include:** `ZLOG_RATE_UPLOAD_E_P_CLS`
**Location:** `FORM fill_def_scale` → ELSE branch (p_scen ≠ 'E' and ≠ 'O') →
inside `IF ( lw_sclvl GE 8 AND p_chng IS NOT INITIAL ) OR ( lw_sclvl MOD 7 = 1 ).`
→ after the inner `ENDIF.` that closes the `IF sy-subrc = 0.` block for `gt_vfscah_2`.

**Search anchor** (find this block in the FORM):
```abap
*    IF ( p_chng IS INITIAL OR p_scen NE 'G' )
*     OR ( lw_sclvl MOD 7 = 1 AND lw_sclvl GT 1 ).

      PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
      PERFORM bdc_field       USING 'BDC_OKCODE'
                                    '=POSI'.
```

**Old code** (remove entire block lines ~4829–4848):
```abap
*    IF ( p_chng IS INITIAL OR p_scen NE 'G' )
*     OR ( lw_sclvl MOD 7 = 1 AND lw_sclvl GT 1 ).

      PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
      PERFORM bdc_field       USING 'BDC_OKCODE'
                                    '=POSI'.
      PERFORM bdc_field       USING 'BDC_CURSOR'
                                    'VL01(01)'.
      PERFORM bdc_dynpro      USING 'SAPLWMMB' '0200'.
      PERFORM bdc_field       USING 'BDC_CURSOR'
                                    'Y_CHAR_VAL'.
      PERFORM bdc_field       USING 'BDC_OKCODE'
                                    '=ENTR'.
*    PERFORM bdc_field       USING 'X_CHAR_VAL'
*                                  'AMOUNT'.
      PERFORM bdc_field       USING 'Y_CHAR_VAL' lw_val_tmp."lw_scaval_9.
      PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
      PERFORM bdc_field       USING 'BDC_OKCODE'
                                    '/00'.
*      ENDIF.
```

**New code** (replace with):
```abap
"<<< CURSOR GENERATED CODE – BEGIN: Change 1 – Fix SCARAT21/SCARAT22 page nav for p_scen=G / KSCHL=YP01 (06.04.2026) >>>
*     REASON: For 1D scale conditions (e.g. YP01), gt_vfscah_2 has no entry so
*     lw_val_tmp remains empty. Calling =POSI with empty Y_CHAR_VAL causes BDC
*     to fail at scale page 4 (slab 22+). Use =P+ (Page Down) for 1D scales.
      IF lw_val_tmp IS NOT INITIAL.
*       2D scale: navigate to position via characteristic value (existing logic unchanged)
        PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
        PERFORM bdc_field       USING 'BDC_OKCODE'
                                      '=POSI'.
        PERFORM bdc_field       USING 'BDC_CURSOR'
                                      'VL01(01)'.
        PERFORM bdc_dynpro      USING 'SAPLWMMB' '0200'.
        PERFORM bdc_field       USING 'BDC_CURSOR'
                                      'Y_CHAR_VAL'.
        PERFORM bdc_field       USING 'BDC_OKCODE'
                                      '=ENTR'.
        PERFORM bdc_field       USING 'Y_CHAR_VAL' lw_val_tmp.
        PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
        PERFORM bdc_field       USING 'BDC_OKCODE'
                                      '/00'.
      ELSE.
*       1D scale (e.g. KSCHL=YP01, p_scen=G): scroll to next slab page using Page Down
        PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
        PERFORM bdc_field       USING 'BDC_OKCODE'
                                      '=P+'.
        PERFORM bdc_dynpro      USING 'SAPLWMMB' '6000'.
        PERFORM bdc_field       USING 'BDC_OKCODE'
                                      '/00'.
      ENDIF.
"<<< CURSOR GENERATED CODE – END: Change 1 – Fix SCARAT21/SCARAT22 page nav for p_scen=G / KSCHL=YP01 >>>
```

---

## Context: Cursor Generated Code Already Present (Previous Session)

The following blocks were added in the previous Cursor session (CD: 8087816, 18.02.2026).
They handle the **re-upload path** (`p_chng = 'X'` AND `p_scen = 'G'`) via FM
`zcl_log_rate_upload=>upload_rate`. These blocks are **unchanged** by the current fix.

**Variable declarations** (in `METHOD upload_to_bdc`):
```abap
" BEGIN: Cursor Generated Code - Purpose: Variables for FM Z_SCM_RATE_UPLOAD_TEST - CD:8087364
DATA: lw_fm_input    TYPE zhdr_item1,
      lw_fm_item     TYPE zrfq_itm1,
      lv_scarat_fld  TYPE char10,
      lv_scamin_fld  TYPE char10,
      lv_scamax_fld  TYPE char10,
      lv_srlno_str   TYPE string,
      lv_scale_idx   TYPE i,
      lw_structure   TYPE gty_upload,  "Added By SN Das
      lo_descr       TYPE REF TO cl_abap_structdescr,  "Added By SN Das
      lv_count       TYPE i.  "Added By SN Das
" END: Cursor Generated Code
```

**Dynamic SCARAT{N} loop** for p_chng='X' / p_scen='G' (already handles any slab count
including 21 and 22, provided ZLOG_COLM_MAP entries are present):
```abap
* BEGIN: Cursor Generated Code
* Author: SN Das / Date: 18.02.2026 / CD: 8087816
      IF p_chng = 'X' AND p_scen EQ 'G'.
        LOOP AT gt_upload_temp ASSIGNING <lfs_upload>.
          ...
          DO lv_count TIMES.
            CONCATENATE 'SCARAT' lv_srlno_str INTO lv_scarat_fld.
            READ TABLE gt_colm_map WITH KEY zfield = lv_scarat_fld BINARY SEARCH.
            IF sy-subrc = 0 AND gw_colm_map-zcolno IS NOT INITIAL.
              ... " reads SCARAT, SCAMIN, SCAMAX and appends to FM item table
            ELSE.
              EXIT. " No more scale columns mapped
            ENDIF.
          ENDDO.
          APPEND lw_fm_input TO lt_rate_input.
        ENDLOOP.
        CALL METHOD zcl_log_rate_upload=>upload_rate
          EXPORTING it_input = lt_rate_input[]
          IMPORTING et_return = lt_ret[].
        EXIT.
      ENDIF.
* END: Cursor Generated Code
```

> **Note:** Once ZLOG_COLM_MAP is updated with SCARAT21/SCARAT22, this loop automatically
> processes slabs 21 and 22 — no further code change needed here.

---

## Change Summary Table

| # | Type | Location | Description |
|---|------|----------|-------------|
| 1 | Code change | `FORM fill_def_scale` (ELSE branch, ~line 4829) | Replace unconditional `=POSI` nav with conditional: `=POSI` for 2D scales, `=P+` for 1D scales (YP01) |
| — | Config change | `ZLOG_COLM_MAP` table, ZSCENR = `G` | Add `SCARAT21`, `SCARAT22` (and `SCAMIN21/22`, `SCAMAX21/22` if applicable) pointing to new Excel columns |
| — | No change | `WHEN '4'` block – `PERFORM fill_def_scale` calls | `SCARAT21 'VL01(07)'` and `SCARAT22 'VL01(01)'` already present |
| — | No change | Cursor Generated Code – dynamic DO loop | Already handles SCARAT{N} dynamically; works once ZLOG_COLM_MAP is updated |

---

## ABAP Coding Guidelines Compliance (NetWeaver 7.31)

| Rule | Status |
|------|--------|
| No inline declarations (`DATA(...)`) | ✅ Not used in new code |
| No `NEW`, `VALUE`, `CORRESPONDING` constructors | ✅ Not used |
| No string templates `\|...\|` | ✅ Not used |
| No `@variable` host variables | ✅ Not applicable (no DB statement added) |
| CLEAR/REFRESH before use | ✅ N/A – no new tables added |
| Naming conventions (`lt_`, `lw_`, `lv_`, `lc_`) | ✅ Existing variables reused |
