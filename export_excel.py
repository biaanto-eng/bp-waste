"""
Export R3_BP_2601_cog.ipynb model to Excel with formulas.
Sheet 1 (Parametri): all input parameters as values.
Sheet 2 (Calcoli): all derived variables as Excel formulas referencing Sheet 1.
Base scenario only. Rows = variables, Cols = Anno 1..10.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ============================================================
# STYLES
# ============================================================
header_font = Font(bold=True, size=12)
section_font = Font(bold=True, size=11, color="FFFFFF")
section_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
param_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
num_fmt_int = '#,##0'
num_fmt_dec = '#,##0.000'
num_fmt_pct = '0.00%'
thin_border = Border(
    bottom=Side(style='thin', color='B0B0B0')
)

N = 10  # n_periodi
YEAR_COLS = list(range(2, 12))  # columns B..K = years 1..10
# Column A = labels (col 1)

def col(year_idx):
    """Return column letter for year index 0..9 → B..K"""
    return get_column_letter(YEAR_COLS[year_idx])

def cell_ref(sheet_name, row, year_idx):
    """Return absolute cell reference like Parametri!B5"""
    return f"'{sheet_name}'!{col(year_idx)}{row}"

def pref(row, yi):
    """Shortcut for Parametri cell ref"""
    return cell_ref('Parametri', row, yi)

def cref(row, yi):
    """Shortcut for Calcoli cell ref"""
    return cell_ref('Calcoli', row, yi)


# ============================================================
# SHEET 1: PARAMETRI
# ============================================================
ws1 = wb.active
ws1.title = "Parametri"
ws1.column_dimensions['A'].width = 45
for i in range(10):
    ws1.column_dimensions[col(i)].width = 14

row = 1

def write_section(ws, r, title):
    ws.cell(row=r, column=1, value=title).font = section_font
    for c in range(1, 12):
        ws.cell(row=r, column=c).fill = section_fill
    return r + 1

def write_header_row(ws, r):
    ws.cell(row=r, column=1, value="Parametro").font = header_font
    for i in range(10):
        ws.cell(row=r, column=YEAR_COLS[i], value=f"Anno {i+1}").font = header_font
    return r + 1

def write_param(ws, r, name, values, fmt=num_fmt_int):
    """Write a parameter row. values can be scalar, list of 10, or will be repeated."""
    ws.cell(row=r, column=1, value=name)
    if isinstance(values, (int, float)):
        ws.cell(row=r, column=2, value=values).number_format = fmt
    elif hasattr(values, '__len__'):
        for i, v in enumerate(values):
            ws.cell(row=r, column=YEAR_COLS[i], value=v).number_format = fmt
    return r + 1

def write_scalar(ws, r, name, value, fmt=num_fmt_int):
    ws.cell(row=r, column=1, value=name)
    ws.cell(row=r, column=2, value=value).number_format = fmt
    return r + 1

# --- Header ---
row = write_header_row(ws1, row)

# ===================== GENERALI =====================
row = write_section(ws1, row, "GENERALI")
R_N_PERIODI = row; row = write_scalar(ws1, row, "n_periodi", 10)
R_PI = row; row = write_scalar(ws1, row, "pi (tasso inflazione)", 0.02, num_fmt_pct)

# ===================== SCENARIO (BASE) =====================
row = write_section(ws1, row, "SCENARIO (BASE)")
# scenario base: [0, 0, 0.5, 0.85, 0.85, ...]
scen_base = [0, 0, 0.5, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85]
R_SCENARIO = row; row = write_param(ws1, row, "scenario (apprendimento)", scen_base, num_fmt_dec)
# inflation base: (1+pi)^t
inflation_base = [(1+0.02)**t for t in range(10)]
R_INFLATION = row; row = write_param(ws1, row, "inflazione cumulata", inflation_base, num_fmt_dec)

# ===================== CAPACITA =====================
row = write_section(ws1, row, "CAPACITA")
R_AUT_UMIDI = row; row = write_param(ws1, row, "autorizzato_umidi (ton/anno)", [50000]*10)
R_AUT_VERDE = row; row = write_param(ws1, row, "autorizzato_verde (ton/anno)", [18000]*10)
R_QUOTA_VS = row; row = write_param(ws1, row, "quota_VS", [0.1]*10, num_fmt_dec)
R_QUOTA_PPFR = row; row = write_param(ws1, row, "quota_PPFR", [0.2]*10, num_fmt_dec)
R_QUOTA_VU = row; row = write_param(ws1, row, "quota_VU", [0.7]*10, num_fmt_dec)
R_QUOTA_US = row; row = write_param(ws1, row, "quota_US", [0.1]*10, num_fmt_dec)
R_QUOTA_UU = row; row = write_param(ws1, row, "quota_UU", [0.9]*10, num_fmt_dec)

# ===================== CALENDARIO =====================
row = write_section(ws1, row, "CALENDARIO")
R_GG_LAV_SETT = row; row = write_scalar(ws1, row, "giorni_lavoro_settimana", 5)
R_FESTE = row; row = write_scalar(ws1, row, "feste", 11)
R_CHIUSURE = row; row = write_scalar(ws1, row, "chiusure", 0)
R_FERMI = row; row = write_scalar(ws1, row, "fermi", 10)
R_ORE_TURNO = row; row = write_scalar(ws1, row, "ore_effettive_turno", 7)
R_TURNI = row; row = write_scalar(ws1, row, "turni_giorno", 1)
R_TON_ORA = row; row = write_scalar(ws1, row, "ton_ora", 30)
# derived but simple enough to put here
gg_lav = 365/7*5 - 11 - 0 - 10
R_GG_LAV_ANNO = row; row = write_scalar(ws1, row, "giorni_lavoro_anno", int(gg_lav))

# ===================== PROCESSO =====================
row = write_section(ws1, row, "PROCESSO (ipotesi Cesaro)")
R_PERC_PERCOLAMENTO = row; row = write_param(ws1, row, "perc_percolamento", [0.03]*10, num_fmt_dec)
R_PERC_IMPURITA = row; row = write_param(ws1, row, "perc_impurita_umidi", [0.07]*10, num_fmt_dec)
R_TRASCINAMENTO = row; row = write_param(ws1, row, "trascinamento", [3]*10, num_fmt_dec)
R_PROD_DIGESTATO = row; row = write_param(ws1, row, "produzione_specifica_digestato (ton/ton)", [0.808]*10, num_fmt_dec)
R_PROD_BIOGAS = row; row = write_param(ws1, row, "produzione_specifica_biogas (nmc/ton)", [160]*10, num_fmt_dec)
R_ACT_PERDITA = row; row = write_param(ws1, row, "ACT_perc_perdita", [0.275]*10, num_fmt_dec)
R_AIA_PERDITA = row; row = write_param(ws1, row, "AIA_perc_perdita", [0.195]*10, num_fmt_dec)
R_CEL_PERDITA = row; row = write_param(ws1, row, "CEL_perc_perdita", [0.2]*10, num_fmt_dec)
R_VX_IMPURITA = row; row = write_param(ws1, row, "VX_perc_impurita", [0.03]*10, num_fmt_dec)
R_VX_STRUTTURANTE = row; row = write_param(ws1, row, "VX_perc_strutturante", [0.623]*10, num_fmt_dec)
R_EFF_METANO = row; row = write_param(ws1, row, "efficienza_recupero_metano", [0.93]*10, num_fmt_dec)

# ===================== ENERGIA (ipotesi) =====================
row = write_section(ws1, row, "ENERGIA (ipotesi consumi)")
# PT
R_ASS_PT_CARROPONTE = row; row = write_param(ws1, row, "ASS_PT_Carroponte (kW)", [33.75]*10, num_fmt_dec)
R_OG_PT_CARROPONTE = row; row = write_param(ws1, row, "OG_PT_Carroponte (h/g)", [20*s for s in scen_base], num_fmt_dec)
R_GA_PT_CARROPONTE = row; row = write_param(ws1, row, "GA_PT_Carroponte (g/a)", [365]*10)
R_ASS_PT_RESTO = row; row = write_param(ws1, row, "ASS_PT_Resto (kW)", [216.225]*10, num_fmt_dec)
R_OG_PT_RESTO = row; row = write_param(ws1, row, "OG_PT_Resto (h/g)", [9*s for s in scen_base], num_fmt_dec)
R_GA_PT_RESTO = row; row = write_param(ws1, row, "GA_PT_Resto (g/a)", [365]*10)
# AD
R_ASS_AD = row; row = write_param(ws1, row, "ASS_AD_PF1500C (kW)", [42*2]*10, num_fmt_dec)
R_OG_AD = row; row = write_param(ws1, row, "OG_AD (h/g)", [24]*10, num_fmt_dec)
R_GA_AD = row; row = write_param(ws1, row, "GA_AD (g/a)", [365]*10)
# COMP
R_ASS_AERAULICA = row; row = write_param(ws1, row, "ASS_Aeraulica (kW)", [129.5+90.65+47.25+270+4]*10, num_fmt_dec)
R_ASS_MIXVAG = row; row = write_param(ws1, row, "ASS_MixVag (kW)", [136.5+10.6+84.861]*10, num_fmt_dec)
R_ASS_ACCESSORI = row; row = write_param(ws1, row, "ASS_Accessori (kW)", [11.5]*10, num_fmt_dec)
R_OG_AERAULICA = row; row = write_param(ws1, row, "OG_Aeraulica (h/g)", [24*s for s in scen_base], num_fmt_dec)
R_OG_MIXVAG = row; row = write_param(ws1, row, "OG_MixVag (h/g)", [10*s for s in scen_base], num_fmt_dec)
R_OG_ACCESSORI = row; row = write_param(ws1, row, "OG_Accessori (h/g)", [10*s for s in scen_base], num_fmt_dec)
R_GA_AERAULICA = row; row = write_param(ws1, row, "GA_Aeraulica (g/a)", [365]*10)
R_GA_MIXVAG = row; row = write_param(ws1, row, "GA_MixVag (g/a)", [255]*10)
R_GA_ACCESSORI = row; row = write_param(ws1, row, "GA_Accessori (g/a)", [365]*10)
# GAS (upgrading - disabled in notebook, OG=0)
R_ASS_GAS = row; row = write_param(ws1, row, "ASS_GAS (kW)", [8+280+51+7]*10, num_fmt_dec)
R_OG_GAS = row; row = write_param(ws1, row, "OG_GAS (h/g)", [0*s for s in scen_base], num_fmt_dec)
R_GA_GAS = row; row = write_param(ws1, row, "GA_GAS (g/a)", [365]*10)
# PALE
R_CONV_LT_KWH = row; row = write_param(ws1, row, "conversione_lt_kwh", [3.8]*10, num_fmt_dec)
R_DIESEL_LT = row; row = write_param(ws1, row, "diesel_teorico_litri", [50000*s for s in scen_base], num_fmt_dec)
# Cogeneratore
R_VAL_CAL_BIOGAS = row; row = write_param(ws1, row, "valore_calorico_biogas (kWh/nmc)", [5.8]*10, num_fmt_dec)
R_EFF_TERMICA = row; row = write_param(ws1, row, "efficienza_termica", [0.45]*10, num_fmt_dec)
R_EFF_ELETTRICA = row; row = write_param(ws1, row, "efficienza_elettrica", [0.4]*10, num_fmt_dec)

# ===================== PREZZI VENDITA =====================
row = write_section(ws1, row, "PREZZI VENDITA (eur/ton o eur/MWh)")
R_SELL_UMIDISPEC = row; row = write_param(ws1, row, "SELL_UmidiSpec", [150]*10)
R_SELL_VERDISPEC = row; row = write_param(ws1, row, "SELL_VerdiSpec", [50]*10)
R_SELL_UMIDIURB = row; row = write_param(ws1, row, "SELL_UmidiUrb", [130]*10)
R_SELL_VERDIURB = row; row = write_param(ws1, row, "SELL_VerdiUrb", [40]*10)
R_SELL_COMPOST = row; row = write_param(ws1, row, "SELL_compost", [5]*10)
R_SELL_METALLI = row; row = write_param(ws1, row, "SELL_metalli", [200]*10)
R_SELL_METANO = row; row = write_param(ws1, row, "SELL_metano (eur/MWh)", [50]*10)
R_SELL_ENEL = row; row = write_param(ws1, row, "SELL_enel (eur/MWh)", [100]*10)
R_SELL_TEE = row; row = write_param(ws1, row, "SELL_tee (eur/MWh)", [0]*10)

# ===================== PREZZI ACQUISTO =====================
row = write_section(ws1, row, "PREZZI ACQUISTO & LAVORO")
R_RAL_OPERAI = row; row = write_param(ws1, row, "RAL_operai", [40000]*10)
R_RAL_IMPIEGATI = row; row = write_param(ws1, row, "RAL_impiegati", [40000]*10)
R_RAL_QUADRI = row; row = write_param(ws1, row, "RAL_quadri", [70000]*10)
R_RAL_DIRIGENTI = row; row = write_param(ws1, row, "RAL_dirigenti", [100000]*10)
R_BUY_ENEL = row; row = write_param(ws1, row, "BUY_enel (eur/MWh)", [240]*10)
R_BUY_ACQUA = row; row = write_param(ws1, row, "BUY_acqua (eur/ton)", [1.2]*10, num_fmt_dec)
R_BUY_GASOLIO = row; row = write_param(ws1, row, "BUY_gasolio (eur/kl)", [800]*10)
R_BUY_CHEMICALS = row; row = write_param(ws1, row, "BUY_chemicals (eur/ton)", [1200]*10)
R_BUY_SMALTIMENTI = row; row = write_param(ws1, row, "BUY_smaltimenti (eur/ton)", [200]*10)

# ===================== CAPEX - RATE DI ALLOCAZIONE =====================
row = write_section(ws1, row, "CAPEX - RATE ALLOCAZIONE & IMPORTI (keur)")
# rate arrays (base scenario)
rate_terreno = [1,0,0,0,0,0,0,0,0,0]
rate_costruzioni = [0.6,0.4,0,0,0,0,0,0,0,0]
rate_impianti = [0.3,0.4,0.3,0,0,0,0,0,0,0]
rate_enel = [0,0.5,0.5,0,0,0,0,0,0,0]
rate_imprevisti = [0.5,0.5,0,0,0,0,0,0,0,0]

# Terreni e fabbricati
R_RATE_TERRENO = row; row = write_param(ws1, row, "rate_terreno", rate_terreno, num_fmt_dec)
R_SFI_TERRENO_INUTILIZZATO = row; row = write_scalar(ws1, row, "sfi_terreno_inutilizzato (importo)", 450)
R_SFI_TERRENO_UTILIZZATO = row; row = write_scalar(ws1, row, "sfi_terreno_utilizzato (importo)", 500)
R_RATE_COSTRUZIONI = row; row = write_param(ws1, row, "rate_costruzioni", rate_costruzioni, num_fmt_dec)
R_SFI_VIABILITA = row; row = write_scalar(ws1, row, "sfi_terreno_viabilita (importo)", 100)
R_SFI_CAPANNONI = row; row = write_scalar(ws1, row, "sfi_capannoni (importo)", 2500)
R_SFI_UFFICI = row; row = write_scalar(ws1, row, "sfi_uffici (importo)", 200)
R_SFI_TETTOIA_COMPOST = row; row = write_scalar(ws1, row, "sfi_tettoia_compost (importo)", 130)
R_SFI_TETTOIA_SOVVALLI = row; row = write_scalar(ws1, row, "sfi_tettoia_sovvalli (importo)", 20)

# Impianti e macchinari
R_RATE_IMPIANTI = row; row = write_param(ws1, row, "rate_impianti", rate_impianti, num_fmt_dec)
R_SFI_PESA = row; row = write_scalar(ws1, row, "sfi_pesa (importo)", 20)
R_RATE_PESA = row; row = write_param(ws1, row, "rate_pesa", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_OOEM_MAC = row; row = write_scalar(ws1, row, "sfi_ooem_MAC (importo)", 5000)
R_SFI_OOEM_DIG = row; row = write_scalar(ws1, row, "sfi_ooem_DIG (importo)", 8500)
R_SFI_OOEM_AER = row; row = write_scalar(ws1, row, "sfi_ooem_AER (importo)", 4500)
R_RATE_ENEL = row; row = write_param(ws1, row, "rate_enel", rate_enel, num_fmt_dec)
R_SFI_OOEM_COG = row; row = write_scalar(ws1, row, "sfi_ooem_COG (importo)", 1800)
R_SFI_OOEM_ENEL = row; row = write_scalar(ws1, row, "sfi_ooem_enel (importo)", 240)
R_SFI_CABINA = row; row = write_scalar(ws1, row, "sfi_cabina_enel (importo)", 40)
R_SFI_ALLACCIO = row; row = write_scalar(ws1, row, "sfi_allaccio_enel (importo)", 140)
# 15%
R_SFI_BIOFILTRI = row; row = write_scalar(ws1, row, "sfi_biofiltri (importo)", 107)
R_RATE_BIOFILTRI = row; row = write_param(ws1, row, "rate_biofiltri", [0.5,0.5,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_FITO = row; row = write_scalar(ws1, row, "sfi_fito (importo)", 30)
R_RATE_FITO = row; row = write_param(ws1, row, "rate_fito", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_DESOLFORATORE = row; row = write_scalar(ws1, row, "sfi_desolforatore (importo)", 200)
R_RATE_DESOLF = row; row = write_param(ws1, row, "rate_desolforatore", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
# 20%
R_SFI_IMP_EL = row; row = write_scalar(ws1, row, "sfi_imp_el (importo)", 200)
R_RATE_IMP_EL = row; row = write_param(ws1, row, "rate_imp_el", [0.5,0.5,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_ANTINCENDIO = row; row = write_scalar(ws1, row, "sfi_imp_antincendio (importo)", 50)
R_RATE_ANTINCENDIO = row; row = write_param(ws1, row, "rate_antincendio", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
# 30%
R_SFI_TELESORV = row; row = write_scalar(ws1, row, "sfi_telesorveglianza (importo)", 20)

# Attrezzature e altri beni
R_SFI_ORD_UFFICIO = row; row = write_scalar(ws1, row, "sfi_ordinarie_ufficio (importo)", 5)
R_RATE_ORD_UFFICIO = row; row = write_param(ws1, row, "rate_ordinarie_ufficio", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_ARREDI = row; row = write_scalar(ws1, row, "sfi_arredi_uffici (importo)", 15)
R_RATE_ARREDI = row; row = write_param(ws1, row, "rate_arredi", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_APPARECCHI = row; row = write_scalar(ws1, row, "sfi_apparecchi (importo)", 250)
R_RATE_APPARECCHI = row; row = write_param(ws1, row, "rate_apparecchi", [0,0.8,0.2,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_CASSONI = row; row = write_scalar(ws1, row, "sfi_cassoni (importo)", 35)
R_RATE_CASSONI = row; row = write_param(ws1, row, "rate_cassoni", [0,0,1,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_PC = row; row = write_scalar(ws1, row, "sfi_pc (importo)", 10)
R_RATE_PC = row; row = write_param(ws1, row, "rate_pc", [0,1,0,0,0,0,0,0,0,0], num_fmt_dec)
R_SFI_PALE = row; row = write_scalar(ws1, row, "sfi_pale (importo)", 400)
R_RATE_PALE = row; row = write_param(ws1, row, "rate_pale", [0,0.5,0.5,0,0,0,0,0,0,0], num_fmt_dec)

# Immateriali
R_SFI_RI_POLIBA = row; row = write_param(ws1, row, "sfi_RI_Poliba (keur/anno)", [200]*10)

# Imprevisti
R_RATE_IMPREVISTI = row; row = write_param(ws1, row, "rate_imprevisti", rate_imprevisti, num_fmt_dec)
R_SFI_IMPREVISTI = row; row = write_scalar(ws1, row, "sfi_imprevisti (importo)", 1000)

# Coefficienti ammortamento
row = write_section(ws1, row, "COEFFICIENTI AMMORTAMENTO")
R_AMM_000 = row; row = write_scalar(ws1, row, "coeff_amm terreni 0%", 0.0, num_fmt_pct)
R_AMM_030 = row; row = write_scalar(ws1, row, "coeff_amm fabbricati 3%", 0.03, num_fmt_pct)
R_AMM_100_FAB = row; row = write_scalar(ws1, row, "coeff_amm costruzioni leggere 10%", 0.10, num_fmt_pct)
R_AMM_075 = row; row = write_scalar(ws1, row, "coeff_amm carico/scarico 7.5%", 0.075, num_fmt_pct)
R_AMM_100_IMP = row; row = write_scalar(ws1, row, "coeff_amm impianti specifici 10%", 0.10, num_fmt_pct)
R_AMM_150_IMP = row; row = write_scalar(ws1, row, "coeff_amm emissioni 15%", 0.15, num_fmt_pct)
R_AMM_200_IMP = row; row = write_scalar(ws1, row, "coeff_amm impianti generici 20%", 0.20, num_fmt_pct)
R_AMM_300 = row; row = write_scalar(ws1, row, "coeff_amm sicurezza 30%", 0.30, num_fmt_pct)
R_AMM_120 = row; row = write_scalar(ws1, row, "coeff_amm ufficio 12%", 0.12, num_fmt_pct)
R_AMM_150_ARR = row; row = write_scalar(ws1, row, "coeff_amm arredamento 15%", 0.15, num_fmt_pct)
R_AMM_150_ATT = row; row = write_scalar(ws1, row, "coeff_amm attrezzature 15%", 0.15, num_fmt_pct)
R_AMM_200_CPU = row; row = write_scalar(ws1, row, "coeff_amm computer 20%", 0.20, num_fmt_pct)
R_AMM_200_TRA = row; row = write_scalar(ws1, row, "coeff_amm trasporto 20%", 0.20, num_fmt_pct)
R_AMM_200_RIC = row; row = write_scalar(ws1, row, "coeff_amm ricerca 20%", 0.20, num_fmt_pct)
R_AMM_150_IMPR = row; row = write_scalar(ws1, row, "coeff_amm imprevisti 15%", 0.15, num_fmt_pct)

# ===================== LAVORO ULA =====================
row = write_section(ws1, row, "LAVORO (ULA)")
# A1 produzione
R_ULA_A1_OP = row; row = write_param(ws1, row, "ULA_A1_operai", [0,0,3,5,5,5,5,5,5,5])
R_ULA_A1_IMP = row; row = write_param(ws1, row, "ULA_A1_impiegati", [0,0,1,1,1,1,1,1,1,1])
R_ULA_A1_QU = row; row = write_param(ws1, row, "ULA_A1_quadri", [0,0,1,1,1,1,1,1,1,1])
R_ULA_A1_DIR = row; row = write_param(ws1, row, "ULA_A1_dirigenti", [0]*10)
# A3 commerciale
R_ULA_A3_OP = row; row = write_param(ws1, row, "ULA_A3_operai", [0]*10)
R_ULA_A3_IMP = row; row = write_param(ws1, row, "ULA_A3_impiegati", [0]*10)
R_ULA_A3_QU = row; row = write_param(ws1, row, "ULA_A3_quadri", [0,0,1,1,1,1,1,1,1,1])
R_ULA_A3_DIR = row; row = write_param(ws1, row, "ULA_A3_dirigenti", [0]*10)
# A2 generale
R_ULA_A2_OP = row; row = write_param(ws1, row, "ULA_A2_operai", [0]*10)
R_ULA_A2_IMP = row; row = write_param(ws1, row, "ULA_A2_impiegati", [0,0,1,1,1,1,1,1,1,1])
R_ULA_A2_QU = row; row = write_param(ws1, row, "ULA_A2_quadri", [0]*10)
R_ULA_A2_DIR = row; row = write_param(ws1, row, "ULA_A2_dirigenti", [0,0,1,1,1,1,1,1,1,1])

# ===================== COSTI FISSI =====================
row = write_section(ws1, row, "COSTI FISSI (keur/anno, valori nominali)")
R_MANUT_FABB = row; row = write_param(ws1, row, "CDV_manutenzioni_fabbricati", [0,0,0,12,12,12,12,12,12,12])
R_MANUT_AEROB = row; row = write_param(ws1, row, "CDV_manutenzioni_aerobico", [0,0,0,16,16,16,16,16,16,16])
R_MANUT_ANAEROB = row; row = write_param(ws1, row, "CDV_manutenzioni_anaerobico", [0,0,0,96,96,96,96,96,96,96])
R_MANUT_COG = row; row = write_param(ws1, row, "CDV_manutenzioni_cogenerazione", [0,0,0,100,100,100,100,100,100,100])
R_MANUT_ALTRE = row; row = write_param(ws1, row, "CDV_manutenzioni_altre", [0,0,0,200,200,200,200,200,200,200])
R_QTY_ANALISI = row; row = write_scalar(ws1, row, "qty_analisi (keur)", 40)
R_CDV_CONSULENZE = row; row = write_param(ws1, row, "CDV_ConsulenzeIndli (eur/anno)", [0,0,12000,12000,12000,12000,12000,12000,12000,12000])
R_CDV_RACCOLTA = row; row = write_param(ws1, row, "CDV_raccolta_PPFR (keur)", [50]*10)

# MKT
R_MKT_TRASPORTO = row; row = write_scalar(ws1, row, "MKT_trasporto_base (keur)", 25)
R_MKT_RAPPR = row; row = write_param(ws1, row, "MKT_rappresentanza (eur/anno)", [0,50000,50000,50000,50000,50000,50000,50000,50000,50000])

# GEN
R_GEN_COLLEGIO = row; row = write_param(ws1, row, "GEN_CollegioSindacale (eur/anno)", [0,24000,24000,24000,24000,24000,24000,24000,24000,24000])
R_GEN_AMMINISTRATORE = row; row = write_param(ws1, row, "GEN_Amministratore (eur/anno)", [24000,50000,50000,50000,50000,50000,50000,50000,50000,50000])
R_GEN_ASS_RCTRCO = row; row = write_param(ws1, row, "GEN_assic_RCTRCO (eur/anno)", [0,15000,15000,15000,15000,15000,15000,15000,15000,15000])
R_GEN_ASS_RCINQ = row; row = write_param(ws1, row, "GEN_assic_RCinquinamento (eur/anno)", [0,20000,20000,20000,20000,20000,20000,20000,20000,20000])
R_GEN_ASS_ALLRISK = row; row = write_param(ws1, row, "GEN_assic_AllRisk (eur/anno)", [100000]*10)
R_GEN_ASS_BI = row; row = write_param(ws1, row, "GEN_assic_BusinessInterruption (eur/anno)", [0,0,90000,90000,90000,90000,90000,90000,90000,90000])
R_GEN_GUARDIANIA = row; row = write_param(ws1, row, "GEN_Guardiania (eur/anno)", [70000]*10)
R_GEN_UFFICIO = row; row = write_param(ws1, row, "GEN_Ufficio (eur/anno)", [3000]*10)
R_GEN_CONSULENZE = row; row = write_param(ws1, row, "GEN_Consulenze (eur/anno)", [50000]*10)
R_GEN_PULIZIA = row; row = write_param(ws1, row, "GEN_Pulizia (eur/anno)", [10000]*10)
R_GEN_FIDEJUSSIONI = row; row = write_param(ws1, row, "GEN_Fidejussioni (eur/anno)", [15000]*10)
R_GEN_MISCELLANEE = row; row = write_param(ws1, row, "GEN_Miscellanee (eur/anno)", [60000]*10)

# ACC
R_ACC_MANUT_STRAORD = row; row = write_param(ws1, row, "ACC_manutenzioni_straordinarie (keur)", [0,0,70,70,70,70,70,70,70,70])
R_DIV_IMU = row; row = write_param(ws1, row, "DIV_IMU (keur nominale)", [40]*10)

# ===================== POST-MONEY =====================
row = write_section(ws1, row, "POST-MONEY")
R_EMISSIONI_DEB = row; row = write_param(ws1, row, "emissioni_deb_extra (keur)", [7500,7500,0,0,0,0,0,0,0,0])
R_DURATE = row; row = write_param(ws1, row, "durate_emissioni (anni)", [7,7,0,0,0,0,0,0,0,0])
R_PREAMMORT = row; row = write_param(ws1, row, "preammortamento (anni)", [2,2,0,0,0,0,0,0,0,0])
R_TASSI = row; row = write_param(ws1, row, "tassi_emissioni", [0.07,0.07,0,0,0,0,0,0,0,0], num_fmt_pct)
R_AUMENTO_CAP = row; row = write_param(ws1, row, "aumento_capitale (keur)", [3000,2000,0,0,0,0,0,0,0,0])
R_ALIQ_IRAP = row; row = write_scalar(ws1, row, "aliquota_irap", 0.0482, num_fmt_pct)
R_ALIQ_IRES = row; row = write_scalar(ws1, row, "aliquota_ires", 0.24, num_fmt_pct)
R_FINESTRA_TEMP = row; row = write_scalar(ws1, row, "finestra_temporale (anni)", 3)
R_RATE_CCK = row; row = write_scalar(ws1, row, "rate_CCK (contributo c/impianti)", 0.4, num_fmt_dec)
R_RATE_CCE = row; row = write_scalar(ws1, row, "rate_CCE (ZES)", 0.4, num_fmt_dec)

LAST_PARAM_ROW = row

# ============================================================
# SHEET 2: CALCOLI
# ============================================================
ws2 = wb.create_sheet("Calcoli")
ws2.column_dimensions['A'].width = 50
for i in range(10):
    ws2.column_dimensions[col(i)].width = 16

row = 1
row = write_header_row(ws2, row)

# Helper to write a formula row
def write_formula_row(ws, r, name, formulas, fmt=num_fmt_int):
    """formulas: list of 10 formula strings (one per year)"""
    ws.cell(row=r, column=1, value=name)
    for i, f in enumerate(formulas):
        c = ws.cell(row=r, column=YEAR_COLS[i])
        c.value = f
        c.number_format = fmt
    return r + 1

# Shorthand: param cell ref for year i
def P(r, i):
    """Parametri sheet cell reference for row r, year i"""
    return f"Parametri!{col(i)}{r}"

def C(r, i):
    """Calcoli sheet cell reference for row r, year i"""
    return f"{col(i)}{r}"

# ===================== BILANCIO DI MASSA =====================
row = write_section(ws2, row, "BILANCIO DI MASSA (ton/anno)")

# PT_IN = autorizzato_umidi * scenario
R_PT_IN = row
row = write_formula_row(ws2, row, "PT_IN (input umidi)",
    [f"={P(R_AUT_UMIDI,i)}*{P(R_SCENARIO,i)}" for i in range(10)])

R_PT_OUT_PERCOLATO = row
row = write_formula_row(ws2, row, "PT_OUT_percolato",
    [f"={P(R_PERC_PERCOLAMENTO,i)}*{C(R_PT_IN,i)}" for i in range(10)])

R_PT_SCOLATO = row
row = write_formula_row(ws2, row, "PT_scolato",
    [f"={C(R_PT_IN,i)}-{C(R_PT_OUT_PERCOLATO,i)}" for i in range(10)])

R_PT_OUT_IMP = row
row = write_formula_row(ws2, row, "PT_OUT_impurita",
    [f"={P(R_PERC_IMPURITA,i)}*{P(R_TRASCINAMENTO,i)}*{C(R_PT_SCOLATO,i)}" for i in range(10)])

R_PT_OUT_PRETRATTATO = row
row = write_formula_row(ws2, row, "PT_OUT_pretrattato",
    [f"={C(R_PT_SCOLATO,i)}-{C(R_PT_OUT_IMP,i)}+{C(R_PT_OUT_PERCOLATO,i)}" for i in range(10)])

# AD
R_AD_IN_UMIDO = row
row = write_formula_row(ws2, row, "AD_IN_umido",
    [f"={C(R_PT_OUT_PRETRATTATO,i)}" for i in range(10)])

R_AD_IN_VERDI = row
row = write_formula_row(ws2, row, "AD_IN_verdi (a compensazione)",
    [f"={C(R_PT_IN,i)}-{C(R_AD_IN_UMIDO,i)}" for i in range(10)])

R_AD_IN = row
row = write_formula_row(ws2, row, "AD_IN",
    [f"={C(R_AD_IN_UMIDO,i)}+{C(R_AD_IN_VERDI,i)}" for i in range(10)])

R_AD_OUT_DIGESTATO = row
row = write_formula_row(ws2, row, "AD_OUT_digestato",
    [f"={P(R_PROD_DIGESTATO,i)}*{C(R_AD_IN,i)}" for i in range(10)])

R_AD_OUT_BIOGAS = row
row = write_formula_row(ws2, row, "AD_OUT_biogas_peso",
    [f"={C(R_AD_IN,i)}-{C(R_AD_OUT_DIGESTATO,i)}" for i in range(10)])

# COMPOSTAGGIO
R_MX_IN_DIGESTATO = row
row = write_formula_row(ws2, row, "MX_IN_digestato",
    [f"={C(R_AD_OUT_DIGESTATO,i)}" for i in range(10)])

R_MX_IN_VERDI = row
row = write_formula_row(ws2, row, "MX_IN_verdi (50/50)",
    [f"={C(R_MX_IN_DIGESTATO,i)}" for i in range(10)])

R_COMP_IN = row
row = write_formula_row(ws2, row, "COMP_IN",
    [f"={C(R_MX_IN_DIGESTATO,i)}+{C(R_MX_IN_VERDI,i)}" for i in range(10)])

R_ACT_OUT_PERDITA = row
row = write_formula_row(ws2, row, "ACT_OUT_perdita",
    [f"={P(R_ACT_PERDITA,i)}*{C(R_COMP_IN,i)}" for i in range(10)])

R_ACT_OUT_STAB = row
row = write_formula_row(ws2, row, "ACT_OUT_stabilizzato",
    [f"={C(R_COMP_IN,i)}-{C(R_ACT_OUT_PERDITA,i)}" for i in range(10)])

R_AIA_OUT_PERDITA = row
row = write_formula_row(ws2, row, "AIA_OUT_perdita",
    [f"={P(R_AIA_PERDITA,i)}*{C(R_ACT_OUT_STAB,i)}" for i in range(10)])

R_AIA_OUT_MATURATO = row
row = write_formula_row(ws2, row, "AIA_OUT_maturato",
    [f"={C(R_ACT_OUT_STAB,i)}-{C(R_AIA_OUT_PERDITA,i)}" for i in range(10)])

R_VX_OUT_PLASTICHE = row
row = write_formula_row(ws2, row, "VX_OUT_plastiche",
    [f"={P(R_VX_IMPURITA,i)}*{C(R_AIA_OUT_MATURATO,i)}" for i in range(10)])

R_VX_OUT_VERDI = row
row = write_formula_row(ws2, row, "VX_OUT_verdi (strutturante)",
    [f"={P(R_VX_STRUTTURANTE,i)}*{C(R_AIA_OUT_MATURATO,i)}" for i in range(10)])

R_VX_OUT_COMPOST = row
row = write_formula_row(ws2, row, "VX_OUT_compost (OUTPUT_compost)",
    [f"={C(R_AIA_OUT_MATURATO,i)}-{C(R_VX_OUT_PLASTICHE,i)}-{C(R_VX_OUT_VERDI,i)}" for i in range(10)])

# SOVVALLI
R_CEL_IN = row
row = write_formula_row(ws2, row, "CEL_IN (sovvalli)",
    [f"={C(R_PT_OUT_IMP,i)}+{C(R_VX_OUT_PLASTICHE,i)}" for i in range(10)])

R_CEL_OUT_PERDITA = row
row = write_formula_row(ws2, row, "CEL_OUT_perdita",
    [f"={P(R_CEL_PERDITA,i)}*{C(R_CEL_IN,i)}" for i in range(10)])

R_CEL_OUT_SOVVALLI = row
row = write_formula_row(ws2, row, "CEL_OUT_sovvalli (OUTPUT_rifiuti)",
    [f"=(1-{P(R_CEL_PERDITA,i)})*{C(R_CEL_IN,i)}" for i in range(10)])

# RICIRCOLO
R_FABB_VERDE = row
row = write_formula_row(ws2, row, "fabbisogno_verde_fresco",
    [f"={C(R_AD_IN_VERDI,i)}+{C(R_MX_IN_VERDI,i)}-{C(R_VX_OUT_VERDI,i)}" for i in range(10)])

# TOTALI INPUT/OUTPUT
R_INPUT_UMIDI = row
row = write_formula_row(ws2, row, "INPUT_umidi",
    [f"={C(R_PT_IN,i)}" for i in range(10)])

R_INPUT_VERDI = row
row = write_formula_row(ws2, row, "INPUT_verdi",
    [f"={C(R_FABB_VERDE,i)}" for i in range(10)])

R_OUTPUT_BIOGAS = row
row = write_formula_row(ws2, row, "OUTPUT_biogas",
    [f"={C(R_AD_OUT_BIOGAS,i)}" for i in range(10)])

R_OUTPUT_COMPOST = row
row = write_formula_row(ws2, row, "OUTPUT_compost",
    [f"={C(R_VX_OUT_COMPOST,i)}" for i in range(10)])

R_OUTPUT_PERDITE = row
row = write_formula_row(ws2, row, "OUTPUT_perdite",
    [f"={C(R_ACT_OUT_PERDITA,i)}+{C(R_AIA_OUT_PERDITA,i)}+{C(R_CEL_OUT_PERDITA,i)}" for i in range(10)])

R_OUTPUT_RIFIUTI = row
row = write_formula_row(ws2, row, "OUTPUT_rifiuti",
    [f"={C(R_CEL_OUT_SOVVALLI,i)}" for i in range(10)])

# ===================== ENERGIA =====================
row = write_section(ws2, row, "ENERGIA (MWh/anno)")

# PT consumi
R_MWHA_PT = row
row = write_formula_row(ws2, row, "MWhA_PT",
    [f"=({P(R_ASS_PT_CARROPONTE,i)}*{P(R_OG_PT_CARROPONTE,i)}*{P(R_GA_PT_CARROPONTE,i)}+{P(R_ASS_PT_RESTO,i)}*{P(R_OG_PT_RESTO,i)}*{P(R_GA_PT_RESTO,i)})/1000" for i in range(10)], num_fmt_dec)

R_MWHA_AD = row
row = write_formula_row(ws2, row, "MWhA_AD",
    [f"={P(R_ASS_AD,i)}*{P(R_OG_AD,i)}*{P(R_GA_AD,i)}*{P(R_SCENARIO,i)}/1000" for i in range(10)], num_fmt_dec)

R_MWHA_COMP = row
row = write_formula_row(ws2, row, "MWhA_COMP",
    [f"=({P(R_ASS_AERAULICA,i)}*{P(R_OG_AERAULICA,i)}*{P(R_GA_AERAULICA,i)}+{P(R_ASS_MIXVAG,i)}*{P(R_OG_MIXVAG,i)}*{P(R_GA_MIXVAG,i)}+{P(R_ASS_ACCESSORI,i)}*{P(R_OG_ACCESSORI,i)}*{P(R_GA_ACCESSORI,i)})/1000" for i in range(10)], num_fmt_dec)

R_MWHA_GAS = row
row = write_formula_row(ws2, row, "MWhA_GAS",
    [f"={P(R_ASS_GAS,i)}*{P(R_OG_GAS,i)}*{P(R_GA_GAS,i)}/1000" for i in range(10)], num_fmt_dec)

R_MWHA_PALE = row
row = write_formula_row(ws2, row, "MWhA_PALE",
    [f"={P(R_DIESEL_LT,i)}*{P(R_CONV_LT_KWH,i)}/1000" for i in range(10)], num_fmt_dec)

R_MWHA_TOT = row
row = write_formula_row(ws2, row, "MWhA_TOT (consumi totali)",
    [f"={C(R_MWHA_PT,i)}+{C(R_MWHA_AD,i)}+{C(R_MWHA_COMP,i)}+{C(R_MWHA_GAS,i)}+{C(R_MWHA_PALE,i)}" for i in range(10)], num_fmt_dec)

# Cogeneratore
R_COG_IN = row
row = write_formula_row(ws2, row, "COG_IN_nmc (biogas)",
    [f"={P(R_PROD_BIOGAS,i)}*{C(R_INPUT_UMIDI,i)}" for i in range(10)])

R_MWHA_PROD = row
row = write_formula_row(ws2, row, "MWhA_PROD (produzione elettrica)",
    [f"={P(R_VAL_CAL_BIOGAS,i)}*{P(R_EFF_ELETTRICA,i)}*{C(R_COG_IN,i)}/1000" for i in range(10)], num_fmt_dec)

R_MWHA_NET = row
row = write_formula_row(ws2, row, "MWhA_NET (netto)",
    [f"={C(R_MWHA_PROD,i)}-{C(R_MWHA_TOT,i)}" for i in range(10)], num_fmt_dec)

# ===================== CAPEX ALLOCATO =====================
row = write_section(ws2, row, "CAPEX ALLOCATO (keur)")

# Helper: write an allocated asset row = rate[i] * amount
def write_alloc_row(ws, r, name, rate_row, amount_row, use_rate_terreno=False):
    """Generate formulas: =Parametri!rate_row_col * Parametri!amount_row_B"""
    formulas = [f"={P(rate_row,i)}*{P(amount_row,0)}" for i in range(10)]
    return write_formula_row(ws, r, name, formulas)

# Terreni (rate_terreno)
R_ALLOC_TERRENO_INUT = row
row = write_alloc_row(ws2, row, "alloc_terreno_inutilizzato", R_RATE_TERRENO, R_SFI_TERRENO_INUTILIZZATO)
R_ALLOC_TERRENO_UTIL = row
row = write_alloc_row(ws2, row, "alloc_terreno_utilizzato", R_RATE_TERRENO, R_SFI_TERRENO_UTILIZZATO)

# Fabbricati (rate_costruzioni)
R_ALLOC_VIABILITA = row
row = write_alloc_row(ws2, row, "alloc_viabilita", R_RATE_COSTRUZIONI, R_SFI_VIABILITA)
R_ALLOC_CAPANNONI = row
row = write_alloc_row(ws2, row, "alloc_capannoni", R_RATE_COSTRUZIONI, R_SFI_CAPANNONI)
R_ALLOC_UFFICI = row
row = write_alloc_row(ws2, row, "alloc_uffici", R_RATE_COSTRUZIONI, R_SFI_UFFICI)
R_ALLOC_TETTOIA_COMP = row
row = write_alloc_row(ws2, row, "alloc_tettoia_compost", R_RATE_COSTRUZIONI, R_SFI_TETTOIA_COMPOST)
R_ALLOC_TETTOIA_SOVV = row
row = write_alloc_row(ws2, row, "alloc_tettoia_sovvalli", R_RATE_COSTRUZIONI, R_SFI_TETTOIA_SOVVALLI)

# Impianti (rate_impianti)
R_ALLOC_PESA = row
row = write_alloc_row(ws2, row, "alloc_pesa", R_RATE_PESA, R_SFI_PESA)
R_ALLOC_MAC = row
row = write_alloc_row(ws2, row, "alloc_ooem_MAC", R_RATE_IMPIANTI, R_SFI_OOEM_MAC)
R_ALLOC_DIG = row
row = write_alloc_row(ws2, row, "alloc_ooem_DIG", R_RATE_IMPIANTI, R_SFI_OOEM_DIG)
R_ALLOC_AER = row
row = write_alloc_row(ws2, row, "alloc_ooem_AER", R_RATE_IMPIANTI, R_SFI_OOEM_AER)
R_ALLOC_COG = row
row = write_alloc_row(ws2, row, "alloc_ooem_COG", R_RATE_ENEL, R_SFI_OOEM_COG)
R_ALLOC_ENEL = row
row = write_alloc_row(ws2, row, "alloc_ooem_enel", R_RATE_ENEL, R_SFI_OOEM_ENEL)
R_ALLOC_CABINA = row
row = write_alloc_row(ws2, row, "alloc_cabina_enel", R_RATE_ENEL, R_SFI_CABINA)
R_ALLOC_ALLACCIO = row
row = write_alloc_row(ws2, row, "alloc_allaccio_enel", R_RATE_ENEL, R_SFI_ALLACCIO)

# 15% emissioni
R_ALLOC_BIOFILTRI = row
row = write_alloc_row(ws2, row, "alloc_biofiltri", R_RATE_BIOFILTRI, R_SFI_BIOFILTRI)
R_ALLOC_FITO = row
row = write_alloc_row(ws2, row, "alloc_fito", R_RATE_FITO, R_SFI_FITO)
R_ALLOC_DESOLF = row
row = write_alloc_row(ws2, row, "alloc_desolforatore", R_RATE_DESOLF, R_SFI_DESOLFORATORE)

# 20% generici
R_ALLOC_IMP_EL = row
row = write_alloc_row(ws2, row, "alloc_imp_el", R_RATE_IMP_EL, R_SFI_IMP_EL)
R_ALLOC_ANTINCENDIO = row
row = write_alloc_row(ws2, row, "alloc_antincendio", R_RATE_ANTINCENDIO, R_SFI_ANTINCENDIO)

# 30% sicurezza
R_ALLOC_TELESORV = row
row = write_alloc_row(ws2, row, "alloc_telesorveglianza", R_RATE_TERRENO, R_SFI_TELESORV)

# Attrezzature
R_ALLOC_ORD_UFF = row
row = write_alloc_row(ws2, row, "alloc_ordinarie_ufficio", R_RATE_ORD_UFFICIO, R_SFI_ORD_UFFICIO)
R_ALLOC_ARREDI = row
row = write_alloc_row(ws2, row, "alloc_arredi", R_RATE_ARREDI, R_SFI_ARREDI)
R_ALLOC_APPARECCHI = row
row = write_alloc_row(ws2, row, "alloc_apparecchi", R_RATE_APPARECCHI, R_SFI_APPARECCHI)
R_ALLOC_CASSONI = row
row = write_alloc_row(ws2, row, "alloc_cassoni", R_RATE_CASSONI, R_SFI_CASSONI)
R_ALLOC_PC = row
row = write_alloc_row(ws2, row, "alloc_pc", R_RATE_PC, R_SFI_PC)
R_ALLOC_PALE = row
row = write_alloc_row(ws2, row, "alloc_pale", R_RATE_PALE, R_SFI_PALE)

# Immateriali
R_ALLOC_RI = row
row = write_formula_row(ws2, row, "alloc_RI_Poliba",
    [f"={P(R_SFI_RI_POLIBA,i)}" for i in range(10)])

# Imprevisti
R_ALLOC_IMPREVISTI = row
row = write_alloc_row(ws2, row, "alloc_imprevisti", R_RATE_IMPREVISTI, R_SFI_IMPREVISTI)

# CAPEX totali
R_CAPEX = row
capex_alloc_rows = [R_ALLOC_TERRENO_INUT, R_ALLOC_TERRENO_UTIL, R_ALLOC_VIABILITA,
                    R_ALLOC_CAPANNONI, R_ALLOC_UFFICI, R_ALLOC_TETTOIA_COMP, R_ALLOC_TETTOIA_SOVV,
                    R_ALLOC_PESA, R_ALLOC_MAC, R_ALLOC_DIG, R_ALLOC_AER,
                    R_ALLOC_COG, R_ALLOC_ENEL, R_ALLOC_CABINA, R_ALLOC_ALLACCIO,
                    R_ALLOC_BIOFILTRI, R_ALLOC_FITO, R_ALLOC_DESOLF,
                    R_ALLOC_IMP_EL, R_ALLOC_ANTINCENDIO, R_ALLOC_TELESORV,
                    R_ALLOC_ORD_UFF, R_ALLOC_ARREDI, R_ALLOC_APPARECCHI,
                    R_ALLOC_CASSONI, R_ALLOC_PC, R_ALLOC_PALE,
                    R_ALLOC_RI, R_ALLOC_IMPREVISTI]
row = write_formula_row(ws2, row, "CAPEX totale",
    [f"={'+'.join(C(r,i) for r in capex_alloc_rows)}" for i in range(10)])

# ===================== AMMORTAMENTI =====================
row = write_section(ws2, row, "AMMORTAMENTI (keur/anno)")

# Depreciation helper: for each asset group, we need:
#   1. IL (imm. lorda cumulata) = cumsum of allocation
#   2. AMM (ammortamento annuo) = IF(scenario=0, 0, IF(first_year_with_investment, coeff*0.5*alloc, MIN(coeff*cumsum_alloc, cumsum_alloc - cumsum_amm_prev)))
#   3. IN (imm. netta) = IL - cumsum(AMM)
#
# The notebook's logic: depreciation starts only when scenario > 0.
# First year of depreciation for each tranche: half rate.
# We simplify by treating each asset GROUP as a single cumulative investment.

def write_depreciation_block(ws, r, group_name, alloc_row, coeff_row):
    """
    Write depreciation block tracking each tranche (year of investment) separately.
    For each tranche t_inv (year when investment happens):
      - AMM starts at the first year where scenario > 0 AND t >= t_inv
      - First depreciation year: half rate
      - Subsequent years: full rate, capped at remaining book value
    Then AMM_total = sum of all tranche AMMs.

    Rows written:
      IL (cumulative gross)
      AMM_tranche_0 .. AMM_tranche_9 (one per year, hidden if alloc=0 at that year)
      AMM (total = sum of tranches)
      IN (net = IL - cumAMM)
    Returns (r_il, r_amm, r_in, next_row)
    """
    r_il = r
    # IL = cumulative sum of allocations
    formulas_il = []
    for i in range(10):
        if i == 0:
            formulas_il.append(f"={C(alloc_row, 0)}")
        else:
            formulas_il.append(f"={C(r_il, i-1)}+{C(alloc_row, i)}")
    r = write_formula_row(ws, r, f"  IL_{group_name}", formulas_il)

    # Write one tranche row per investment year
    tranche_rows = []
    for t_inv in range(10):
        r_tranche = r
        tranche_rows.append(r_tranche)
        coeff = P(coeff_row, 0)
        alloc_t = C(alloc_row, t_inv)  # investment amount for this tranche

        formulas = []
        for i in range(10):
            sc = P(R_SCENARIO, i)
            if i < t_inv:
                # Before investment year: no depreciation
                formulas.append(f"=0")
            else:
                # cumAMM for THIS tranche up to previous year
                if i == 0 or i == t_inv:
                    cum_prev = "0"
                else:
                    cum_prev = f"SUM({col(max(0,t_inv))}{r_tranche}:{col(i-1)}{r_tranche})"
                remaining = f"MAX(0,{alloc_t}-{cum_prev})"

                # Find first depreciation year: first year where scenario > 0 AND year >= t_inv
                # We need to check if this is the first year of depreciation for this tranche
                # First dep year = first t where scenario[t] > 0 and t >= t_inv
                if i == 0:
                    is_first = f"{sc}>0"
                elif i == t_inv:
                    is_first = f"{sc}>0"
                else:
                    # It's the first year if scenario[i]>0 AND all prior scenario[t_inv..i-1]=0
                    # Simplified: it's the first year if scenario[i]>0 AND cumAMM_prev=0
                    is_first = f"AND({sc}>0,{cum_prev}=0)"

                f = (f"=IF({sc}=0,0,"
                     f"IF({is_first},"
                     f"MIN({coeff}*{alloc_t}*0.5,{remaining}),"
                     f"MIN({coeff}*{alloc_t},{remaining})))")
                formulas.append(f)
        r = write_formula_row(ws, r, f"    tranche_yr{t_inv+1}_{group_name}", formulas)

    # AMM total = sum of all tranches
    r_amm = r
    formulas_amm = []
    for i in range(10):
        parts = [C(tr, i) for tr in tranche_rows]
        formulas_amm.append(f"={'+'.join(parts)}")
    r = write_formula_row(ws, r, f"  AMM_{group_name}", formulas_amm)

    r_in = r
    # IN = IL - cumsum(AMM)
    formulas_in = []
    for i in range(10):
        cum_amm = f"SUM({col(0)}{r_amm}:{col(i)}{r_amm})"
        formulas_in.append(f"={C(r_il,i)}-{cum_amm}")
    r = write_formula_row(ws, r, f"  IN_{group_name}", formulas_in)

    return r_il, r_amm, r_in, r

# Define depreciation groups: (name, alloc_row, coeff_row, is_industrial)
depr_groups = [
    # Terreni e fabbricati
    ("ind_000 (terreni ind)", R_ALLOC_TERRENO_UTIL, R_AMM_000, True),  # actually sfi_TERRENI_ind is empty, but terreno_utilizzato is in EDIFICI
    ("non_000 (terreni non-ind)", R_ALLOC_TERRENO_INUT, R_AMM_000, False),
    ("ind_030 (fabbricati ind)", R_ALLOC_CAPANNONI, R_AMM_030, True),  # capannoni + viabilita + terreno_utilizzato
    ("non_030 (fabbricati non-ind)", R_ALLOC_UFFICI, R_AMM_030, False),
    ("ind_100_fab (costr. leggere ind)", R_ALLOC_TETTOIA_COMP, R_AMM_100_FAB, True),
    # Impianti
    ("ind_075 (carico/scarico)", R_ALLOC_PESA, R_AMM_075, True),
    # We need combined rows for groups with multiple assets
    # For simplicity, we'll handle combined groups after individual allocations
]

# For groups with multiple assets, we need combined allocation rows first.
# Let's create combined allocation rows for multi-asset groups.

# sfi_ind_030 = terreno_utilizzato + viabilita + capannoni
R_ALLOC_IND_030 = row
row = write_formula_row(ws2, row, "alloc_ind_030 (fabbricati industriali)",
    [f"={C(R_ALLOC_TERRENO_UTIL,i)}+{C(R_ALLOC_VIABILITA,i)}+{C(R_ALLOC_CAPANNONI,i)}" for i in range(10)])

# sfi_ind_100_fab = tettoia_compost + tettoia_sovvalli
R_ALLOC_IND_100_FAB = row
row = write_formula_row(ws2, row, "alloc_ind_100_fab (costr. leggere)",
    [f"={C(R_ALLOC_TETTOIA_COMP,i)}+{C(R_ALLOC_TETTOIA_SOVV,i)}" for i in range(10)])

# sfi_ind_100_imp = MAC + DIG + AER + COG + enel + cabina + allaccio
R_ALLOC_IND_100_IMP = row
row = write_formula_row(ws2, row, "alloc_ind_100_imp (impianti specifici)",
    [f"={C(R_ALLOC_MAC,i)}+{C(R_ALLOC_DIG,i)}+{C(R_ALLOC_AER,i)}+{C(R_ALLOC_COG,i)}+{C(R_ALLOC_ENEL,i)}+{C(R_ALLOC_CABINA,i)}+{C(R_ALLOC_ALLACCIO,i)}" for i in range(10)])

# sfi_ind_150_imp = biofiltri + fito + desolforatore
R_ALLOC_IND_150_IMP = row
row = write_formula_row(ws2, row, "alloc_ind_150_imp (emissioni)",
    [f"={C(R_ALLOC_BIOFILTRI,i)}+{C(R_ALLOC_FITO,i)}+{C(R_ALLOC_DESOLF,i)}" for i in range(10)])

# sfi_ind_200_imp = imp_el + antincendio
R_ALLOC_IND_200_IMP = row
row = write_formula_row(ws2, row, "alloc_ind_200_imp (generici)",
    [f"={C(R_ALLOC_IMP_EL,i)}+{C(R_ALLOC_ANTINCENDIO,i)}" for i in range(10)])

# sfi_ind_150_att = apparecchi + cassoni
R_ALLOC_IND_150_ATT = row
row = write_formula_row(ws2, row, "alloc_ind_150_att (attrezzature)",
    [f"={C(R_ALLOC_APPARECCHI,i)}+{C(R_ALLOC_CASSONI,i)}" for i in range(10)])

# Now write depreciation blocks for each group
# Format: (group_name, alloc_row, coeff_row)
dep_definitions = [
    # Terreni (0%)
    ("ind_000", R_ALLOC_TERRENO_UTIL, R_AMM_000),  # sfi_TERRENI_ind is empty in notebook
    ("non_000", R_ALLOC_TERRENO_INUT, R_AMM_000),
    # Fabbricati (3%)
    ("ind_030", R_ALLOC_IND_030, R_AMM_030),
    ("non_030", R_ALLOC_UFFICI, R_AMM_030),
    # Costruzioni leggere (10%)
    ("ind_100_fab", R_ALLOC_IND_100_FAB, R_AMM_100_FAB),
    # Carico/scarico (7.5%)
    ("ind_075", R_ALLOC_PESA, R_AMM_075),
    # Impianti specifici (10%)
    ("ind_100_imp", R_ALLOC_IND_100_IMP, R_AMM_100_IMP),
    # Emissioni (15%)
    ("ind_150_imp", R_ALLOC_IND_150_IMP, R_AMM_150_IMP),
    # Generici (20%)
    ("ind_200_imp", R_ALLOC_IND_200_IMP, R_AMM_200_IMP),
    # Sicurezza (30%) - non-industrial
    ("non_300", R_ALLOC_TELESORV, R_AMM_300),
    # Ufficio (12%) - non-industrial
    ("non_120", R_ALLOC_ORD_UFF, R_AMM_120),
    # Arredamento (15%) - non-industrial
    ("non_150_arr", R_ALLOC_ARREDI, R_AMM_150_ARR),
    # Attrezzature (15%) - industrial
    ("ind_150_att", R_ALLOC_IND_150_ATT, R_AMM_150_ATT),
    # Computer (20%) - non-industrial
    ("non_200_cpu", R_ALLOC_PC, R_AMM_200_CPU),
    # Trasporto (20%) - industrial
    ("ind_200_tra", R_ALLOC_PALE, R_AMM_200_TRA),
    # Ricerca (20%) - industrial/immateriali
    ("ind_ric", R_ALLOC_RI, R_AMM_200_RIC),
    # Imprevisti (15%)
    ("ind_imp", R_ALLOC_IMPREVISTI, R_AMM_150_IMPR),
]

dep_rows = {}  # name -> (r_il, r_amm, r_in)
for name, alloc_r, coeff_r in dep_definitions:
    r_il, r_amm, r_in, row = write_depreciation_block(ws2, row, name, alloc_r, coeff_r)
    dep_rows[name] = (r_il, r_amm, r_in)

# ===================== AMMORTAMENTI AGGREGATI =====================
row = write_section(ws2, row, "AMMORTAMENTI AGGREGATI (keur/anno)")

# AMM_MAT_ind = sum of all industrial material AMMs
ind_mat_amm_names = ["ind_000", "ind_030", "ind_100_fab", "ind_075", "ind_100_imp",
                     "ind_150_imp", "ind_200_imp", "ind_150_att", "ind_200_tra"]
R_AMM_MAT_IND = row
row = write_formula_row(ws2, row, "AMM_MAT_ind",
    [f"={'+'.join(C(dep_rows[n][1], i) for n in ind_mat_amm_names)}" for i in range(10)])

non_mat_amm_names = ["non_000", "non_030", "non_300", "non_120", "non_150_arr", "non_200_cpu"]
R_AMM_MAT_NON = row
row = write_formula_row(ws2, row, "AMM_MAT_non",
    [f"={'+'.join(C(dep_rows[n][1], i) for n in non_mat_amm_names)}" for i in range(10)])

R_AMM_IMM = row
row = write_formula_row(ws2, row, "AMM_IMM (immateriali)",
    [f"={C(dep_rows['ind_ric'][1], i)}" for i in range(10)])

R_AMM_IMP_AGG = row
row = write_formula_row(ws2, row, "AMM_IMP (imprevisti)",
    [f"={C(dep_rows['ind_imp'][1], i)}" for i in range(10)])

R_AMM_TOT = row
row = write_formula_row(ws2, row, "AMM totale",
    [f"={C(R_AMM_MAT_IND,i)}+{C(R_AMM_MAT_NON,i)}+{C(R_AMM_IMM,i)}+{C(R_AMM_IMP_AGG,i)}" for i in range(10)])

# ===================== VENDITE =====================
row = write_section(ws2, row, "VENDITE (keur)")

R_FATT_WM_UMIDISPEC = row
row = write_formula_row(ws2, row, "FATT_WM_UmidiSpec",
    [f"={P(R_SELL_UMIDISPEC,i)}*{P(R_INFLATION,i)}*{P(R_QUOTA_US,i)}*{C(R_INPUT_UMIDI,i)}/1000" for i in range(10)])

R_FATT_WM_UMIDIURB = row
row = write_formula_row(ws2, row, "FATT_WM_UmidiUrb",
    [f"={P(R_SELL_UMIDIURB,i)}*{P(R_INFLATION,i)}*{P(R_QUOTA_UU,i)}*{C(R_INPUT_UMIDI,i)}/1000" for i in range(10)])

R_FATT_WM_UMIDI = row
row = write_formula_row(ws2, row, "FATT_WM_Umidi",
    [f"={C(R_FATT_WM_UMIDISPEC,i)}+{C(R_FATT_WM_UMIDIURB,i)}" for i in range(10)])

R_FATT_WM_VERDISPEC = row
row = write_formula_row(ws2, row, "FATT_WM_VerdiSpec",
    [f"={P(R_SELL_VERDISPEC,i)}*{P(R_INFLATION,i)}*{P(R_QUOTA_VS,i)}*{C(R_INPUT_VERDI,i)}/1000" for i in range(10)])

R_FATT_WM_VERDIURB = row
row = write_formula_row(ws2, row, "FATT_WM_VerdiUrb",
    [f"={P(R_SELL_VERDIURB,i)}*{P(R_INFLATION,i)}*{P(R_QUOTA_VU,i)}*{C(R_INPUT_VERDI,i)}/1000" for i in range(10)])

R_FATT_WM_VERDI = row
row = write_formula_row(ws2, row, "FATT_WM_Verdi",
    [f"={C(R_FATT_WM_VERDISPEC,i)}+{C(R_FATT_WM_VERDIURB,i)}" for i in range(10)])

R_FATT_WM = row
row = write_formula_row(ws2, row, "FATT_WM totale",
    [f"={C(R_FATT_WM_UMIDI,i)}+{C(R_FATT_WM_VERDI,i)}" for i in range(10)])

R_FATT_EOW_COMPOST = row
row = write_formula_row(ws2, row, "FATT_EOW_compost",
    [f"={P(R_SELL_COMPOST,i)}*{P(R_INFLATION,i)}*{C(R_OUTPUT_COMPOST,i)}/1000" for i in range(10)])

R_FATT_EOW_ENEL = row
row = write_formula_row(ws2, row, "FATT_EOW_enel",
    [f"={P(R_SELL_ENEL,i)}*{P(R_INFLATION,i)}*{C(R_MWHA_NET,i)}/1000" for i in range(10)])

R_FATT_EOW_TEE = row
row = write_formula_row(ws2, row, "FATT_EOW_tee",
    [f"={P(R_SELL_TEE,i)}*{P(R_INFLATION,i)}*{C(R_MWHA_NET,i)}/(11.63*1000)" for i in range(10)])

R_FATT_EOW = row
row = write_formula_row(ws2, row, "FATT_EOW totale",
    [f"={C(R_FATT_EOW_COMPOST,i)}+{C(R_FATT_EOW_ENEL,i)}+{C(R_FATT_EOW_TEE,i)}" for i in range(10)])

R_VENDITE = row
row = write_formula_row(ws2, row, "VENDITE",
    [f"={C(R_FATT_WM,i)}+{C(R_FATT_EOW,i)}" for i in range(10)])

# ===================== COSTO DEL VENDUTO =====================
row = write_section(ws2, row, "COSTO DEL VENDUTO (keur)")

R_CDV_RIFIUTI = row
row = write_formula_row(ws2, row, "CDV_Rifiuti (smaltimenti)",
    [f"={P(R_BUY_SMALTIMENTI,i)}*{P(R_INFLATION,i)}*{C(R_OUTPUT_RIFIUTI,i)}/1000" for i in range(10)])

R_CDV_ENEL = row
row = write_formula_row(ws2, row, "CDV_Enel", [f"=0" for _ in range(10)])

R_CDV_ACQUA = row
row = write_formula_row(ws2, row, "CDV_Acqua",
    [f"=0" for _ in range(10)])  # AD_IN_acqua = 0 in notebook

R_CDV_CHEMICALS = row
row = write_formula_row(ws2, row, "CDV_Chemicals",
    [f"={P(R_BUY_CHEMICALS,i)}*{P(R_INFLATION,i)}*30*{P(R_SCENARIO,i)}/1000" for i in range(10)])

R_CDV_RACCOLTA_CALC = row
# R_CDV_RACCOLTA is the Parametri row (set earlier at line 312)
row = write_formula_row(ws2, row, "CDV_raccolta_PPFR",
    [f"={P(R_CDV_RACCOLTA,i)}" for i in range(10)])

R_CDV_BENI = row
row = write_formula_row(ws2, row, "CDV_BENI",
    [f"={C(R_CDV_ACQUA,i)}+{C(R_CDV_CHEMICALS,i)}+{C(R_CDV_RACCOLTA_CALC,i)}" for i in range(10)])

# Manutenzioni
R_CDV_MANUT = row
row = write_formula_row(ws2, row, "CDV_Manutenzioni",
    [f"=({P(R_MANUT_FABB,i)}+{P(R_MANUT_AEROB,i)}+{P(R_MANUT_ANAEROB,i)}+{P(R_MANUT_COG,i)}+{P(R_MANUT_ALTRE,i)})*{P(R_INFLATION,i)}" for i in range(10)])

R_CDV_ANALISI = row
row = write_formula_row(ws2, row, "CDV_Analisi",
    [f"={P(R_QTY_ANALISI,0)}*{P(R_INFLATION,i)}*{P(R_SCENARIO,i)}" for i in range(10)])

R_CDV_LAVEX = row
row = write_formula_row(ws2, row, "CDV_LAVEX",
    [f"={C(R_CDV_MANUT,i)}+{C(R_CDV_ANALISI,i)}" for i in range(10)])

R_CDV_CONSULENZE_CALC = row
row = write_formula_row(ws2, row, "CDV_ConsulenzeIndli",
    [f"={P(R_CDV_CONSULENZE,i)}*{P(R_INFLATION,i)}/1000" for i in range(10)])

# Personale A1
R_CDV_RAL_A1_OP = row
row = write_formula_row(ws2, row, "CDV_RAL_A1_operai",
    [f"={P(R_RAL_OPERAI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A1_OP,i)}/1000" for i in range(10)])

R_CDV_RAL_A1_IMP = row
row = write_formula_row(ws2, row, "CDV_RAL_A1_impiegati",
    [f"={P(R_RAL_IMPIEGATI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A1_IMP,i)}/1000" for i in range(10)])

R_CDV_RAL_A1_QU = row
row = write_formula_row(ws2, row, "CDV_RAL_A1_quadri",
    [f"={P(R_RAL_QUADRI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A1_QU,i)}/1000" for i in range(10)])

R_CDV_RAL_A1_DIR = row
row = write_formula_row(ws2, row, "CDV_RAL_A1_dirigenti",
    [f"={P(R_RAL_DIRIGENTI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A1_DIR,i)}/1000" for i in range(10)])

R_CDV_RAL_A1 = row
row = write_formula_row(ws2, row, "CDV_RAL_A1",
    [f"={C(R_CDV_RAL_A1_OP,i)}+{C(R_CDV_RAL_A1_IMP,i)}+{C(R_CDV_RAL_A1_QU,i)}+{C(R_CDV_RAL_A1_DIR,i)}" for i in range(10)])

R_TFR_A1 = row
row = write_formula_row(ws2, row, "TFR_A1",
    [f"={C(R_CDV_RAL_A1,i)}/13.5" for i in range(10)], num_fmt_dec)

R_CDV = row
row = write_formula_row(ws2, row, "CDV totale",
    [f"={C(R_CDV_RIFIUTI,i)}+{C(R_CDV_ENEL,i)}+{C(R_CDV_BENI,i)}+{C(R_CDV_LAVEX,i)}+{C(R_CDV_CONSULENZE_CALC,i)}+{C(R_CDV_RAL_A1,i)}" for i in range(10)])

# ===================== COSTI DI VENDITA (MKT) =====================
row = write_section(ws2, row, "COSTI DI VENDITA (keur)")

R_MKT_RAL_A3_OP = row
row = write_formula_row(ws2, row, "MKT_RAL_A3_operai",
    [f"={P(R_RAL_OPERAI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A3_OP,i)}/1000" for i in range(10)])
R_MKT_RAL_A3_IMP = row
row = write_formula_row(ws2, row, "MKT_RAL_A3_impiegati",
    [f"={P(R_RAL_IMPIEGATI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A3_IMP,i)}/1000" for i in range(10)])
R_MKT_RAL_A3_QU = row
row = write_formula_row(ws2, row, "MKT_RAL_A3_quadri",
    [f"={P(R_RAL_QUADRI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A3_QU,i)}/1000" for i in range(10)])
R_MKT_RAL_A3_DIR = row
row = write_formula_row(ws2, row, "MKT_RAL_A3_dirigenti",
    [f"={P(R_RAL_DIRIGENTI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A3_DIR,i)}/1000" for i in range(10)])

R_MKT_RAL_A3 = row
row = write_formula_row(ws2, row, "MKT_RAL_A3",
    [f"={C(R_MKT_RAL_A3_OP,i)}+{C(R_MKT_RAL_A3_IMP,i)}+{C(R_MKT_RAL_A3_QU,i)}+{C(R_MKT_RAL_A3_DIR,i)}" for i in range(10)])

R_TFR_A3 = row
row = write_formula_row(ws2, row, "TFR_A3",
    [f"={C(R_MKT_RAL_A3,i)}/13.5" for i in range(10)], num_fmt_dec)

R_MKT_TRASPORTO_CALC = row
row = write_formula_row(ws2, row, "MKT_trasporto",
    [f"={P(R_MKT_TRASPORTO,0)}*{P(R_INFLATION,i)}*{P(R_SCENARIO,i)}" for i in range(10)])

R_MKT_RAPPR_CALC = row
row = write_formula_row(ws2, row, "MKT_rappresentanza",
    [f"={P(R_MKT_RAPPR,i)}*{P(R_INFLATION,i)}/1000" for i in range(10)])

R_MKT = row
row = write_formula_row(ws2, row, "MKT totale",
    [f"={C(R_MKT_RAL_A3,i)}+{C(R_MKT_TRASPORTO_CALC,i)}+{C(R_MKT_RAPPR_CALC,i)}" for i in range(10)])

# ===================== COSTI GENERALI =====================
row = write_section(ws2, row, "COSTI GENERALI (keur)")

R_GEN_RAL_A2_OP = row
row = write_formula_row(ws2, row, "GEN_RAL_A2_operai",
    [f"={P(R_RAL_OPERAI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A2_OP,i)}/1000" for i in range(10)])
R_GEN_RAL_A2_IMP = row
row = write_formula_row(ws2, row, "GEN_RAL_A2_impiegati",
    [f"={P(R_RAL_IMPIEGATI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A2_IMP,i)}/1000" for i in range(10)])
R_GEN_RAL_A2_QU = row
row = write_formula_row(ws2, row, "GEN_RAL_A2_quadri",
    [f"={P(R_RAL_QUADRI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A2_QU,i)}/1000" for i in range(10)])
R_GEN_RAL_A2_DIR = row
row = write_formula_row(ws2, row, "GEN_RAL_A2_dirigenti",
    [f"={P(R_RAL_DIRIGENTI,i)}*{P(R_INFLATION,i)}*{P(R_ULA_A2_DIR,i)}/1000" for i in range(10)])

R_GEN_RAL_A2 = row
row = write_formula_row(ws2, row, "GEN_RAL_A2",
    [f"={C(R_GEN_RAL_A2_OP,i)}+{C(R_GEN_RAL_A2_IMP,i)}+{C(R_GEN_RAL_A2_QU,i)}+{C(R_GEN_RAL_A2_DIR,i)}" for i in range(10)])

R_TFR_A2 = row
row = write_formula_row(ws2, row, "TFR_A2",
    [f"={C(R_GEN_RAL_A2,i)}/13.5" for i in range(10)], num_fmt_dec)

# GEN_AMM = Amministratore + CollegioSindacale
R_GEN_AMM_CALC = row
row = write_formula_row(ws2, row, "GEN_AMM (amministrativi)",
    [f"=({P(R_GEN_AMMINISTRATORE,i)}+{P(R_GEN_COLLEGIO,i)})*{P(R_INFLATION,i)}/1000" for i in range(10)])

# GEN_GEN = sum of all general costs
R_GEN_ASSICURAZIONI = row
row = write_formula_row(ws2, row, "GEN_Assicurazioni",
    [f"=({P(R_GEN_ASS_RCTRCO,i)}+{P(R_GEN_ASS_RCINQ,i)}+{P(R_GEN_ASS_ALLRISK,i)}+{P(R_GEN_ASS_BI,i)})*{P(R_INFLATION,i)}/1000" for i in range(10)])

R_GEN_GEN_CALC = row
row = write_formula_row(ws2, row, "GEN_GEN (generali)",
    [f"={C(R_GEN_ASSICURAZIONI,i)}+({P(R_GEN_GUARDIANIA,i)}+{P(R_GEN_UFFICIO,i)}+{P(R_GEN_CONSULENZE,i)}+{P(R_GEN_PULIZIA,i)}+{P(R_GEN_FIDEJUSSIONI,i)}+{P(R_GEN_MISCELLANEE,i)})*{P(R_INFLATION,i)}/1000" for i in range(10)])

R_GEN = row
row = write_formula_row(ws2, row, "GEN totale",
    [f"={C(R_GEN_RAL_A2,i)}+{C(R_GEN_AMM_CALC,i)}+{C(R_GEN_GEN_CALC,i)}" for i in range(10)])

# ===================== ACCANTONAMENTI =====================
row = write_section(ws2, row, "ACCANTONAMENTI (keur)")

R_ACC_MANUT = row
row = write_formula_row(ws2, row, "ACC_manutenzioni_straordinarie",
    [f"={P(R_ACC_MANUT_STRAORD,i)}*{P(R_INFLATION,i)}" for i in range(10)])

R_TFR = row
row = write_formula_row(ws2, row, "TFR",
    [f"={C(R_TFR_A1,i)}+{C(R_TFR_A2,i)}+{C(R_TFR_A3,i)}" for i in range(10)], num_fmt_dec)

R_ACC = row
row = write_formula_row(ws2, row, "ACC totale",
    [f"={C(R_ACC_MANUT,i)}+{C(R_TFR,i)}" for i in range(10)])

# ===================== DIVERSI PRE-MONEY =====================
row = write_section(ws2, row, "DIVERSI PRE-MONEY (keur)")

R_DIV_IMU_CALC = row
row = write_formula_row(ws2, row, "DIV_IMU",
    [f"={P(R_DIV_IMU,i)}*{P(R_INFLATION,i)}" for i in range(10)])

R_DIV_PRE = row
row = write_formula_row(ws2, row, "DIV_pre (saldo oneri diversi)",
    [f"=-{C(R_DIV_IMU_CALC,i)}" for i in range(10)])

# ===================== MARGINI PRE-MONEY =====================
row = write_section(ws2, row, "MARGINI PRE-MONEY (keur)")

R_MIAA = row
row = write_formula_row(ws2, row, "MIAA (margine ind.le ante amm.ti)",
    [f"={C(R_VENDITE,i)}-{C(R_CDV,i)}" for i in range(10)])

R_MI = row
row = write_formula_row(ws2, row, "MI (margine industriale)",
    [f"={C(R_MIAA,i)}-{C(R_AMM_MAT_IND,i)}" for i in range(10)])

R_MON = row
row = write_formula_row(ws2, row, "MON (margine operativo netto)",
    [f"={C(R_MIAA,i)}-{C(R_AMM_TOT,i)}-{C(R_MKT,i)}-{C(R_GEN,i)}-{C(R_ACC,i)}" for i in range(10)])

R_EBIT_PRE = row
row = write_formula_row(ws2, row, "EBIT_pre",
    [f"={C(R_MON,i)}+{C(R_DIV_PRE,i)}" for i in range(10)])

R_MOL = row
row = write_formula_row(ws2, row, "MOL (EBITDA ante diversi)",
    [f"={C(R_MON,i)}+{C(R_AMM_TOT,i)}+{C(R_ACC,i)}" for i in range(10)])

R_EBITDA_PRE = row
row = write_formula_row(ws2, row, "EBITDA_pre",
    [f"={C(R_MOL,i)}+{C(R_DIV_PRE,i)}" for i in range(10)])

# Valore aggiunto components
R_RAL = row
row = write_formula_row(ws2, row, "RAL (costo lavoro totale)",
    [f"={C(R_CDV_RAL_A1,i)}+{C(R_GEN_RAL_A2,i)}+{C(R_MKT_RAL_A3,i)}" for i in range(10)])

# ===================== POST-MONEY =====================
row = write_section(ws2, row, "POST-MONEY (keur)")

# CCK: 0.4 * spese_ammissibili shifted by 1 year
# spese_ammissibili = capex for years 1..3 (finestra_temporale=3), 0 otherwise
R_CCK = row
row = write_formula_row(ws2, row, "CCK (contributo c/impianti)",
    [f"=IF({i}=0,0,IF({i}<={P(R_FINESTRA_TEMP,0)},{P(R_RATE_CCK,0)}*{C(R_CAPEX,i-1)},0))" if i > 0 else "=0"
     for i in range(10)])

R_CCE = row
row = write_formula_row(ws2, row, "CCE (ZES)",
    [f"=IF({i}=0,0,IF({i}<={P(R_FINESTRA_TEMP,0)},{P(R_RATE_CCE,0)}*{C(R_CAPEX,i-1)},0))" if i > 0 else "=0"
     for i in range(10)])

R_DIV_POST = row
row = write_formula_row(ws2, row, "DIV_post (saldo diversi post-money)",
    [f"={C(R_CCK,i)}+{C(R_CCE,i)}-{C(R_DIV_IMU_CALC,i)}" for i in range(10)])

# ===================== DEBITO =====================
row = write_section(ws2, row, "SERVIZIO DEL DEBITO (keur)")

# Loan 1: 7500 at year 1, 7 years total, 2 years preammortamento, 7%
# Loan 2: 7500 at year 2, 7 years total, 2 years preammortamento, 7%
# We compute interest and principal payments using standard amortization formulas.
# For each loan:
#   Preammortamento phase (2 years): interest only = outstanding * rate
#   Ammortamento phase (5 years): PMT-based annuity, split into interest/principal

# We'll compute each loan separately then sum.

# Loan 1: emitted year 0 (Anno 1), amount 7500, 7 years, 2 preamm, 7%
R_INT_LOAN1 = row
loan1_formulas = []
for i in range(10):
    if i < 2:  # preammortamento: years 0,1
        loan1_formulas.append(f"=7500*0.07")
    elif i < 7:  # ammortamento: years 2..6 (5 years)
        # Annuity payment = P * r / (1 - (1+r)^-n) where P=7500, r=0.07, n=5
        # Interest portion decreases each year
        # We need to track remaining principal. Use helper approach.
        # For simplicity, compute via explicit formulas
        if i == 2:
            loan1_formulas.append(f"=7500*0.07")  # first amm year: interest on full principal
        else:
            # Interest = remaining_principal * rate
            # remaining_principal = 7500 - sum of prior principal payments
            # rata = PMT(0.07, 5, -7500)
            # We'll use Excel PMT function
            loan1_formulas.append(f"=(7500-SUMPRODUCT((ROW(INDIRECT(\"1:\"&{i}-2))<=({i}-2))*1,7500*0.07*0+PMT(0.07,5,-7500)-7500*0.07))*0.07")  # too complex
    else:
        loan1_formulas.append(f"=0")

# Actually, let's just compute the full amortization schedule directly in Python
# and write the values. The loan amortization is deterministic (no dependency on scenario).
# But the user wants formulas. Let's use a cleaner approach with auxiliary rows.

# Better approach: compute loan schedules with explicit rows for each loan.
# For each loan: Outstanding, Interest, Principal, Payment

# Reset row counter for this section
row -= 1  # undo the last increment

# LOAN 1: 7500 at year 0
R_LOAN1_OUTSTANDING = row + 1
R_LOAN1_INTEREST = row + 2
R_LOAN1_PRINCIPAL = row + 3
R_LOAN1_PAYMENT = row + 4

# LOAN 2: 7500 at year 1
R_LOAN2_OUTSTANDING = row + 5
R_LOAN2_INTEREST = row + 6
R_LOAN2_PRINCIPAL = row + 7
R_LOAN2_PAYMENT = row + 8

row += 1

# Loan 1
formulas = []
for i in range(10):
    if i == 0:
        formulas.append("=7500")
    elif i < 2:  # preammortamento: no principal repayment
        formulas.append(f"={C(R_LOAN1_OUTSTANDING, i-1)}")
    elif i < 7:  # ammortamento
        formulas.append(f"={C(R_LOAN1_OUTSTANDING, i-1)}-{C(R_LOAN1_PRINCIPAL, i-1)}")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 1: outstanding", formulas)

formulas = []
for i in range(10):
    if i < 7 and i >= 0:
        formulas.append(f"={C(R_LOAN1_OUTSTANDING, i)}*0.07")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 1: interessi", formulas)

formulas = []
for i in range(10):
    if i < 2:  # preammortamento: no principal
        formulas.append("=0")
    elif i < 7:
        # rata = PMT(0.07, 5, -outstanding_at_start_of_amm)
        # principal = rata - interest
        # outstanding at start of ammortamento = loan1_outstanding at year 2
        formulas.append(f"=PMT(0.07,5,-{C(R_LOAN1_OUTSTANDING, 2)})-{C(R_LOAN1_INTEREST, i)}")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 1: quota capitale", formulas)

formulas = []
for i in range(10):
    formulas.append(f"={C(R_LOAN1_INTEREST, i)}+{C(R_LOAN1_PRINCIPAL, i)}")
row = write_formula_row(ws2, row, "Prestito 1: rata", formulas)

# Loan 2 (emitted at year 1)
formulas = []
for i in range(10):
    if i < 1:
        formulas.append("=0")
    elif i == 1:
        formulas.append("=7500")
    elif i < 3:  # preammortamento: years 1,2
        formulas.append(f"={C(R_LOAN2_OUTSTANDING, i-1)}")
    elif i < 8:  # ammortamento: years 3..7
        formulas.append(f"={C(R_LOAN2_OUTSTANDING, i-1)}-{C(R_LOAN2_PRINCIPAL, i-1)}")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 2: outstanding", formulas)

formulas = []
for i in range(10):
    if i >= 1 and i < 8:
        formulas.append(f"={C(R_LOAN2_OUTSTANDING, i)}*0.07")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 2: interessi", formulas)

formulas = []
for i in range(10):
    if i < 3:
        formulas.append("=0")
    elif i < 8:
        formulas.append(f"=PMT(0.07,5,-{C(R_LOAN2_OUTSTANDING, 3)})-{C(R_LOAN2_INTEREST, i)}")
    else:
        formulas.append("=0")
row = write_formula_row(ws2, row, "Prestito 2: quota capitale", formulas)

formulas = []
for i in range(10):
    formulas.append(f"={C(R_LOAN2_INTEREST, i)}+{C(R_LOAN2_PRINCIPAL, i)}")
row = write_formula_row(ws2, row, "Prestito 2: rata", formulas)

# Totals
R_INTERESSI = row
row = write_formula_row(ws2, row, "INTERESSI totali",
    [f"={C(R_LOAN1_INTEREST, i)}+{C(R_LOAN2_INTEREST, i)}" for i in range(10)])

R_RIMBORSI = row
row = write_formula_row(ws2, row, "RIMBORSI totali",
    [f"={C(R_LOAN1_PRINCIPAL, i)}+{C(R_LOAN2_PRINCIPAL, i)}" for i in range(10)])

R_EMISSIONI_DEB_CALC = row
row = write_formula_row(ws2, row, "emissioni_debito",
    [f"={P(R_EMISSIONI_DEB, i)}" for i in range(10)])

# ===================== MARGINI POST-MONEY =====================
row = write_section(ws2, row, "MARGINI POST-MONEY (keur)")

R_EBIT_POST = row
row = write_formula_row(ws2, row, "EBIT_post",
    [f"={C(R_MON,i)}+{C(R_DIV_POST,i)}" for i in range(10)])

R_OF = row
row = write_formula_row(ws2, row, "OF (oneri finanziari)",
    [f"={C(R_INTERESSI,i)}" for i in range(10)])

R_FIN = row
row = write_formula_row(ws2, row, "FIN (saldo gestione finanziaria)",
    [f"=-{C(R_OF,i)}" for i in range(10)])

R_UC = row
row = write_formula_row(ws2, row, "UC (utile corrente)",
    [f"={C(R_EBIT_POST,i)}+{C(R_FIN,i)}" for i in range(10)])

R_TAX_REG = row
row = write_formula_row(ws2, row, "TAX_Reg (IRAP)",
    [f"=IF({C(R_UC,i)}-{C(R_RAL,i)}>0,({C(R_UC,i)}-{C(R_RAL,i)})*{P(R_ALIQ_IRAP,0)},0)" for i in range(10)])

R_TAX_STAT = row
row = write_formula_row(ws2, row, "TAX_Stat (IRES)",
    [f"=IF({C(R_UC,i)}>0,{C(R_UC,i)}*{P(R_ALIQ_IRES,0)},0)" for i in range(10)])

R_TAX = row
row = write_formula_row(ws2, row, "TAX totale",
    [f"={C(R_TAX_REG,i)}+{C(R_TAX_STAT,i)}" for i in range(10)])

R_RNR = row
row = write_formula_row(ws2, row, "RNR (risultato netto rettificato)",
    [f"={C(R_UC,i)}-{C(R_TAX,i)}" for i in range(10)])

R_EBITDA_POST = row
row = write_formula_row(ws2, row, "EBITDA_post",
    [f"={C(R_MOL,i)}+{C(R_DIV_POST,i)}" for i in range(10)])

R_AN = row
row = write_formula_row(ws2, row, "AN (autofinanziamento netto)",
    [f"={C(R_EBITDA_POST,i)}+{C(R_FIN,i)}-{C(R_TAX,i)}" for i in range(10)])

# ===================== LIQUIDITA =====================
row = write_section(ws2, row, "LIQUIDITA (keur)")

R_AUMENTO_CAP_CALC = row
row = write_formula_row(ws2, row, "aumento_capitale",
    [f"={P(R_AUMENTO_CAP, i)}" for i in range(10)])

# VNL base (before infra-group)
R_VNL_BASE = row
row = write_formula_row(ws2, row, "VNL_base (ante infragruppo)",
    [f"={C(R_AUMENTO_CAP_CALC,i)}+{C(R_EMISSIONI_DEB_CALC,i)}+{C(R_AN,i)}-{C(R_CAPEX,i)}-{C(R_RIMBORSI,i)}" for i in range(10)])

# DL_unadjusted (cumulative)
R_DL_UNADJ = row
formulas = []
for i in range(10):
    if i == 0:
        formulas.append(f"={C(R_VNL_BASE, 0)}")
    else:
        formulas.append(f"={C(R_DL_UNADJ, i-1)}+{C(R_VNL_BASE, i)}")
row = write_formula_row(ws2, row, "DL_unadjusted (cumulativo)", formulas)

# emissione_infra: where cumulative liquidity would be negative, inject financing
# emissione_infra[i] = MAX(0, -(sum(VNL_base[0..i]) + sum(emissione_infra[0..i-1])))
R_EMISSIONE_INFRA = row
formulas = []
for i in range(10):
    cum_vnl = f"SUM({col(0)}{row}:{col(i)}{row})"  # placeholder, will fix below
    if i == 0:
        formulas.append(f"=MAX(0,-{C(R_VNL_BASE,0)})")
    else:
        cum_vnl = f"SUM({col(0)}{R_VNL_BASE}:{col(i)}{R_VNL_BASE})"
        cum_infra_prev = f"SUM({col(0)}{row}:{col(i-1)}{row})"
        formulas.append(f"=MAX(0,-({cum_vnl}+{cum_infra_prev}))")
row = write_formula_row(ws2, row, "emissione_infragruppo", formulas)

# VNL final = VNL_base + emissione_infra
R_VNL = row
row = write_formula_row(ws2, row, "VNL (variazione netta liquidita)",
    [f"={C(R_VNL_BASE,i)}+{C(R_EMISSIONE_INFRA,i)}" for i in range(10)])

# DL adjusted (cumulative)
R_DL_ADJ = row
row = write_formula_row(ws2, row, "DL (disponibilita liquida)",
    [f"=SUM({col(0)}{R_VNL}:{col(i)}{R_VNL})" for i in range(10)])

# ============================================================
# SAVE
# ============================================================
output_path = r"C:\Users\bianc\Desktop\pythonism\bp_r3\BP_R3_export.xlsx"
wb.save(output_path)
print(f"File salvato: {output_path}")
print(f"Parametri: {LAST_PARAM_ROW} righe")
print(f"Calcoli: {row} righe")
