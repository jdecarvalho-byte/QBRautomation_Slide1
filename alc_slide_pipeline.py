"""
ALC Performance Slide (Slide 1) — Automated Population
Runs in Darwin (Trino). Populates GSA_QBR_Automated.pptx template.

Table 36 (Shape 8) — 13 rows x 10 cols:
┌──────────────────────────────────────────────────────────────┐
│ TABELA 1: Originating ALC Performance (rows 2-6)            │
│ Row 2: HEP       — % Renewed as HEP + RIG                   │
│ Row 3: MYD→MYD   — % Renewed as MYD + RIG                   │
│ Row 4: SYD→MYD   — % Upgrade to MYD + RIG                   │
│ Row 5: SYD→SYD   — % Renewed as SYD (vazio no template)     │
│ Row 6: Overall ALC Originating RIG (só cols 5, 7, 9)        │
├──────────────────────────────────────────────────────────────┤
│ TABELA 2: Discount Deals as % of Total (rows 8-12)          │
│ Row 8:  MYD→MYD  — % Discount + QoQ                         │
│ Row 9:  SYD→MYD  — % Discount + QoQ                         │
│ Row 10: SYD      — % Discount + QoQ                          │
│ Row 11: TAE MYD                                              │
│ Row 12: Overall MYD                                          │
├──────────────────────────────────────────────────────────────┤
│ Cols: 4-5 = Total | 6-7 = NAMER | 8-9 = EMEAL               │
│ Even cols (4,6,8) = % Renewals ou % Discounted               │
│ Odd cols  (5,7,9) = RIG ou QoQ Change                        │
└──────────────────────────────────────────────────────────────┘
"""

import pandas as pd
from pptx import Presentation
from pptx.util import Pt
# from trino.dbapi import connect  # descomentar no Darwin

# ============================================================
# PARAMETROS — ajuste a cada quarter
# ============================================================
CURRENT_FY = 2026
CURRENT_FQ = "FY2026-Q2"
PRIOR_FY = 2025
PRIOR_FQ = "FY2025-Q2"

TEMPLATE_PATH = "GSA_QBR_Automated.pptx"
OUTPUT_PATH = "GSA_QBR_Automated_output.pptx"

SLIDE_INDEX = 0
TABLE_NAME = "Table 36"


# ============================================================
# QUERY SIMPLIFICADA
# ============================================================
QUERY = f"""
WITH
base AS (
    SELECT
        a.opportunity_urn,
        a.originating_opportunity_urn,
        a.fiscal_year,
        a.fiscal_quarter,
        a.plan_opp_type,
        a.ep_bucket,
        a.opportunity_stage_name,
        a.contract_term_months,
        SUM(COALESCE(a.field_booking_fx_neutral_current_year_amount_usd, 0)) AS field_bookings,
        SUM(a.field_booking_amount_usd_yearly) AS field_booking_yearly,
        SUM(a.renewal_target_amount_fx_neutral) AS renewal_target,
        CASE
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region IN ('EMEA','LATAM') THEN 'EMEAL'
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region = 'NAMER' THEN 'NAMER'
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region = 'APAC' THEN 'APAC'
            ELSE a.sales_org
        END AS region
    FROM u_salesbi.xlob_bookings a
    WHERE UPPER(a.field_corp_flag) = 'FIELD'
        AND a.fiscal_year IN ({CURRENT_FY}, {PRIOR_FY})
        AND a.fiscal_quarter IN ('{CURRENT_FQ}', '{PRIOR_FQ}')
        AND (UPPER(a.opportunity_stage_name) LIKE '%CLOSED%WON%'
             OR UPPER(a.opportunity_stage_name) LIKE '%CLOSED%DISENGAGED%')
        AND a.is_bookable = TRUE
        AND a.plan_opp_type IN ('LAE','TAE','Renewals')
        AND a.opportunity_lob IN ('LTS','LLS')
    GROUP BY 1,2,3,4,5,6,7,8,
        CASE
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region IN ('EMEA','LATAM') THEN 'EMEAL'
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region = 'NAMER' THEN 'NAMER'
            WHEN a.sales_org = 'GSA' AND a.top_level_sales_region = 'APAC' THEN 'APAC'
            ELSE a.sales_org
        END
),

orig_ranked AS (
    SELECT
        a.opportunity_urn AS opp_urn_orig,
        a.ep_bucket AS ep_bucket_orig,
        a.contract_term_months AS term_orig,
        ROW_NUMBER() OVER (
            PARTITION BY a.opportunity_urn
            ORDER BY SUM(a.field_booking_fx_neutral_current_year_amount_usd) DESC
        ) AS rn
    FROM u_salesbi.xlob_bookings a
    WHERE a.opportunity_urn IN (
            SELECT DISTINCT originating_opportunity_urn
            FROM base
            WHERE originating_opportunity_urn IS NOT NULL
        )
        AND a.fiscal_year BETWEEN 2018 AND {CURRENT_FY}
        AND UPPER(a.field_corp_flag) = 'FIELD'
        AND a.opportunity_stage_name = 'Closed Won'
        AND a.opportunity_lob IN ('LTS','LLS')
    GROUP BY 1,2,3
),

orig AS (
    SELECT * FROM orig_ranked WHERE rn = 1
),

classified AS (
    SELECT
        b.*,
        CASE
            WHEN COALESCE(o.term_orig, 0) > 12
                 AND COALESCE(o.ep_bucket_orig, 'Non EP') NOT IN ('Non EP','Downgrade EP')
                THEN 'HEP'
            WHEN COALESCE(o.term_orig, 0) > 12
                 AND COALESCE(b.contract_term_months, 0) > 12
                THEN 'MYD_MYD'
            WHEN COALESCE(o.term_orig, 0) <= 12
                 AND COALESCE(b.contract_term_months, 0) > 12
                THEN 'SYD_MYD'
            WHEN COALESCE(o.term_orig, 0) <= 12
                 AND COALESCE(b.contract_term_months, 0) <= 12
                THEN 'SYD_SYD'
            ELSE 'Other'
        END AS slide_row,
        CASE WHEN COALESCE(b.contract_term_months, 0) > 12 THEN 'MYD' ELSE 'SYD' END AS current_length,
        CASE WHEN COALESCE(o.term_orig, 0) > 12 THEN 'MYD' ELSE 'SYD' END AS orig_length
    FROM base b
    LEFT JOIN orig o ON b.originating_opportunity_urn = o.opp_urn_orig
),

discount_raw AS (
    SELECT
        opportunity_urn,
        SUM(total_per_year_list_price_fx_neutral)
            - SUM(total_per_year_sales_price_fx_neutral) AS discount_amt
    FROM (
        SELECT
            opportunity_urn,
            total_per_year_list_price_fx_neutral,
            total_per_year_sales_price_fx_neutral,
            ROW_NUMBER() OVER (
                PARTITION BY opportunity_urn
                ORDER BY CAST(start_date AS timestamp(6))
            ) AS rn
        FROM u_salesbi.saas_opportunity_line_item
        WHERE opportunity_urn IN (SELECT opportunity_urn FROM base)
            AND start_date > CURRENT_DATE - INTERVAL '10' YEAR
    ) x
    WHERE rn = 1
    GROUP BY 1
),

final AS (
    SELECT
        c.*,
        CASE
            WHEN c.opportunity_stage_name LIKE '%Disengaged%' OR c.field_bookings = 0 THEN 0
            WHEN COALESCE(d.discount_amt, 0) >= 1 THEN 1
            ELSE 0
        END AS discount_flag
    FROM classified c
    LEFT JOIN discount_raw d ON c.opportunity_urn = d.opportunity_urn
)

SELECT * FROM final
"""


# ============================================================
# CELL MAPPING
# ============================================================
REGION_COLS = {
    'Total': (4, 5),
    'NAMER': (6, 7),
    'EMEAL': (8, 9),
}

T1_ROW_MAP = {
    'HEP':     2,
    'MYD_MYD': 3,
    'SYD_MYD': 4,
    'SYD_SYD': 5,
}
OVERALL_RIG_ROW = 6

T2_ROW_MAP = {
    'MYD_MYD': 8,
    'SYD_MYD': 9,
    'SYD':     10,
    'TAE_MYD': 11,
    'Overall': 12,
}


# ============================================================
# FORMATTERS
# ============================================================
def fmt_pct(val):
    return f"{val:.0%}"

def fmt_ppt(val):
    ppt = round(val * 100)
    return f"{ppt}ppt"

def fmt_rig(val):
    return f"{val:.2f}"

def fmt_pct_qoq(curr_pct, prior_pct):
    diff = curr_pct - prior_pct
    return f"{fmt_pct(curr_pct)} ({fmt_ppt(diff)})"

def fmt_rig_qoq(curr_rig, prior_rig):
    diff = curr_rig - prior_rig
    return f"{fmt_rig(curr_rig)} ({fmt_ppt(diff)})"


# ============================================================
# AGGREGAÇÕES
# ============================================================
def compute_metrics(df):
    regions = ['Total', 'NAMER', 'EMEAL']
    t1_rows = ['HEP', 'MYD_MYD', 'SYD_MYD', 'SYD_SYD']

    metrics = {'table1': {}, 'table2': {}, 'overall_rig': {}}

    for region in regions:
        # --- TABELA 1 ---
        metrics['table1'][region] = {}
        renewals = df[df['plan_opp_type'] == 'Renewals']

        for q_label, q_val in [('current', CURRENT_FQ), ('prior', PRIOR_FQ)]:
            rdf = renewals[renewals['fiscal_quarter'] == q_val]
            if region != 'Total':
                rdf = rdf[rdf['region'] == region]

            total_count = len(rdf)

            for row_key in t1_rows:
                row_df = rdf[rdf['slide_row'] == row_key]
                pct = len(row_df) / total_count if total_count > 0 else 0
                rig = (row_df['field_booking_yearly'].sum()
                       / row_df['renewal_target'].sum()
                       if row_df['renewal_target'].sum() > 0 else 0)

                metrics['table1'][region].setdefault(row_key, {})
                metrics['table1'][region][row_key][q_label] = {'pct': pct, 'rig': rig}

            # Overall RIG
            overall_rig = (rdf['field_booking_yearly'].sum()
                          / rdf['renewal_target'].sum()
                          if rdf['renewal_target'].sum() > 0 else 0)
            metrics['overall_rig'].setdefault(region, {})
            metrics['overall_rig'][region][q_label] = overall_rig

        # --- TABELA 2 ---
        metrics['table2'][region] = {}

        disc_filters = {
            'MYD_MYD': lambda d: d[(d['orig_length'] == 'MYD') & (d['current_length'] == 'MYD')],
            'SYD_MYD': lambda d: d[(d['orig_length'] == 'SYD') & (d['current_length'] == 'MYD')],
            'SYD':     lambda d: d[d['current_length'] == 'SYD'],
            'TAE_MYD': lambda d: d[(d['plan_opp_type'].isin(['LAE','TAE'])) & (d['current_length'] == 'MYD')],
            'Overall': lambda d: d[d['current_length'] == 'MYD'],
        }

        for row_key, filt in disc_filters.items():
            pcts = {}
            for q_label, q_val in [('current', CURRENT_FQ), ('prior', PRIOR_FQ)]:
                qdf = df[df['fiscal_quarter'] == q_val]
                if region != 'Total':
                    qdf = qdf[qdf['region'] == region]

                row_df = filt(qdf)
                total = len(row_df)
                pcts[q_label] = row_df['discount_flag'].sum() / total if total > 0 else 0

            metrics['table2'][region][row_key] = {
                'pct_disc': pcts['current'],
                'qoq': pcts['current'] - pcts['prior'],
            }

    return metrics


# ============================================================
# POPULATE SLIDE
# ============================================================
def set_cell_text(table, row, col, text):
    """Substitui texto preservando formatação do 1º run."""
    cell = table.cell(row, col)
    para = cell.text_frame.paragraphs[0]
    if para.runs:
        para.runs[0].text = str(text)
        for extra in para.runs[1:]:
            extra.text = ""
    else:
        para.text = str(text)


def populate_slide(template_path, output_path, metrics):
    prs = Presentation(template_path)
    slide = prs.slides[SLIDE_INDEX]

    tbl = None
    for shape in slide.shapes:
        if shape.has_table and shape.name == TABLE_NAME:
            tbl = shape.table
            break

    if tbl is None:
        raise ValueError(f"'{TABLE_NAME}' not found in slide {SLIDE_INDEX}")

    # Tabela 1: Originating ALC Performance
    for region, (pct_col, rig_col) in REGION_COLS.items():
        for row_key, row_idx in T1_ROW_MAP.items():
            data = metrics['table1'][region].get(row_key, {})
            curr = data.get('current', {})
            prior = data.get('prior', {})

            if curr and prior:
                set_cell_text(tbl, row_idx, pct_col, fmt_pct_qoq(curr['pct'], prior['pct']))
                set_cell_text(tbl, row_idx, rig_col, fmt_rig_qoq(curr['rig'], prior['rig']))
            else:
                set_cell_text(tbl, row_idx, pct_col, "")
                set_cell_text(tbl, row_idx, rig_col, "")

        # Overall RIG (row 6, só coluna RIG)
        curr_rig = metrics['overall_rig'][region].get('current', 0)
        prior_rig = metrics['overall_rig'][region].get('prior', 0)
        set_cell_text(tbl, OVERALL_RIG_ROW, rig_col, fmt_rig_qoq(curr_rig, prior_rig))

    # Tabela 2: Discount Deals
    for region, (pct_col, qoq_col) in REGION_COLS.items():
        for row_key, row_idx in T2_ROW_MAP.items():
            data = metrics['table2'][region].get(row_key, {})
            if data:
                set_cell_text(tbl, row_idx, pct_col, fmt_pct(data['pct_disc']))
                set_cell_text(tbl, row_idx, qoq_col, fmt_ppt(data['qoq']))
            else:
                set_cell_text(tbl, row_idx, pct_col, "-")
                set_cell_text(tbl, row_idx, qoq_col, "-")

    prs.save(output_path)
    print(f"Slide salvo: {output_path}")


# ============================================================
# MAIN
# ============================================================
if __name__ == "__main__":
    # --- No Darwin, descomentar: ---
    # conn = connect(host='...', port=443, catalog='hive', schema='u_dcoe')
    # df = pd.read_sql(QUERY, conn)
    # metrics = compute_metrics(df)
    # populate_slide(TEMPLATE_PATH, OUTPUT_PATH, metrics)

    print("Script pronto. No Darwin:")
    print("1. Descomentar a conexão Trino")
    print("2. Ajustar CURRENT_FQ / PRIOR_FQ")
    print("3. Rodar: python alc_slide_pipeline.py")
