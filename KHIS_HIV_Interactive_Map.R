# =============================================================================
#  COUNTY-LEVEL HIV SERVICE PROVISION IN KENYA: INTERACTIVE MAP (KHIS / DHIS2)
#  Reporting performance of the 7 HIV service forms (Rev 2023), by county:
#    HIV Testing Services & PrEP | EMTCT | HIV & TB Treatment |
#    Medical Male Circumcision   | Post-Exposure Prophylaxis |
#    Key Populations             | Vulnerable Populations
#  Indicators : Reporting rate, Reporting rate on time, Actual reports,
#               Actual reports on time, Expected reports
#  Filters    : Service | Indicator | Reporting month (or last 12 months combined)
#  Service delivery tab (date-range filter):
#     HTS tests & positives, HIV self-test kits (MOH 643B), PrEP new / STI / seroconversion,
#     ART newly started, Currently on ART (cumulative), EMTCT testing / positives / HAART / HBV
#     Monthly counts are summed over the range; Currently on ART shows the end-month value.
#  VL & EID tab: county VL and EID indicators from the NASCOP lab scripts
#  Output     : Self-contained interactive HTML map + Excel workbook
#  NASCOP — Strategic Information
# =============================================================================


# ---- 0. PACKAGES -------------------------------------------------------------
pkgs <- c("httr2", "jsonlite", "dplyr", "tidyr", "purrr", "stringr", "tibble",
          "sf", "leaflet", "htmlwidgets", "htmltools", "openxlsx", "scales", "readxl")
options(repos = c(CRAN = "https://cloud.r-project.org"))
# Install into your personal library if the system library is not writable
user_lib <- Sys.getenv("R_LIBS_USER")
if (!dir.exists(user_lib)) dir.create(user_lib, recursive = TRUE, showWarnings = FALSE)
.libPaths(c(user_lib, .libPaths()))

new_pkgs <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
if (length(new_pkgs)) {
  message("Installing: ", paste(new_pkgs, collapse = ", "))
  install.packages(new_pkgs, lib = user_lib, dependencies = TRUE, type = getOption("pkgType"))
}
still_missing <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
if (length(still_missing)) stop("These packages failed to install: ",
                                paste(still_missing, collapse = ", "),
                                "\nRun install.packages(c('", paste(still_missing, collapse = "','"),
                                "')) and read the error it prints.")
invisible(lapply(pkgs, library, character.only = TRUE))
sf::sf_use_s2(FALSE)
`%||%` <- function(a, b) if (is.null(a)) b else a

# ---- 1. CONFIG ---------------------------------------------------------------
base_url <- "https://hiskenya.dha.go.ke"

# Credentials: leave blank -> a LOGIN POP-UP asks for username & password.
# (Optional) or fill below / set KHIS_USER, KHIS_PASS in ~/.Renviron.
my_user <- ""          # e.g. "ekirui"
my_pass <- ""          # your KHIS password
my_pat  <- ""          # optional KHIS Personal Access Token

if (file.exists("~/.Renviron")) readRenviron("~/.Renviron")
clean <- function(x) str_trim(gsub('^["\']|["\']$', "", x))   # drop stray quotes/spaces
khis_pat  <- clean(if (nzchar(my_pat))  my_pat  else Sys.getenv("KHIS_PAT"))
khis_user <- clean(if (nzchar(my_user)) my_user else Sys.getenv("KHIS_USER"))
khis_pass <-       if (nzchar(my_pass)) my_pass else clean(Sys.getenv("KHIS_PASS"))
cat("\nKHIS_USER :", if (nzchar(khis_user)) paste0("'", khis_user, "'") else "NOT SET",
    "\nKHIS_PASS :", if (nzchar(khis_pass)) paste(nchar(khis_pass), "characters") else "NOT SET",
    "\nKHIS_PAT  :", if (nzchar(khis_pat)) "set" else "not set", "\n")

# Login pop-up (RStudio); falls back to console prompt outside RStudio
ask_creds <- function(default_user = "") {
  if (!requireNamespace("rstudioapi", quietly = TRUE))
    install.packages("rstudioapi", lib = user_lib)
  has_rs <- requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable()
  if (has_rs) {
    u <- rstudioapi::showPrompt("KHIS login", "KHIS username:", default = default_user)
    p <- rstudioapi::askForPassword(paste0("KHIS password for '", u, "'"))
  } else {
    u <- readline("KHIS username: "); p <- readline("KHIS password: ")
  }
  if (is.null(u) || is.null(p) || !nzchar(u) || !nzchar(p)) stop("Login cancelled.")
  list(user = clean(u), pass = p)
}

if (!nzchar(khis_pat) && (!nzchar(khis_user) || !nzchar(khis_pass))) {
  cr <- ask_creds(khis_user); khis_user <- cr$user; khis_pass <- cr$pass
  cat("KHIS_USER :", paste0("'", khis_user, "'"), " | password:", nchar(khis_pass), "characters\n")
}


# ---- 1b. MAP SETTINGS --------------------------------------------------------
map_level   <- 2              # 2 = County, 3 = Sub-county
end_period  <- "202610"       # latest reporting month (Oct 2026)
n_months    <- 12             # months available in the time filter
rate_target <- 90             # reporting-rate target (%) shown on charts
map_title   <- "County-Level HIV Service Provision in Kenya"   # main title on the map

# All data AND county boundaries come from KHIS only (no basemap / tile services).
# Water bodies (Lake Victoria, Lake Turkana, other lakes, Indian Ocean) are drawn from
# Natural Earth physical layers (public domain, no attribution needed), downloaded once
# and cached in outputs/natural_earth. Set add_water <- FALSE to switch off.
add_water <- TRUE

# County boundary check: each KHIS county shape is compared with an independent reference map
# of Kenya's 47 counties (geoBoundaries, open data; falls back to Natural Earth). Counties whose
# KHIS shape is in the wrong place (e.g. Migori) are listed, and with fix_counties = TRUE their
# shape is replaced by the reference shape. Data still come from KHIS only.
boundary_check <- TRUE
fix_counties   <- TRUE
# Counties that ALWAYS use the reference outline (known KHIS boundary problem)
force_reference <- c("Taita Taveta")
ref_url <- paste0("https://github.com/wmgeolab/geoBoundaries/raw/main/releaseData/gbOpen/",
                  "KEN/ADM1/geoBoundaries-KEN-ADM1_simplified.geojson")

# Logos shown in the title banner (PNG files in a 'logos' folder next to this script)
logo_moh    <- "logos/moh_logo.png"      # Ministry of Health, Republic of Kenya
logo_nascop <- "logos/nascop_logo.png"   # NASCOP

# ---- VL and EID (NASCOP lab data) ---------------------------------------------
# The map reads the county indicator files written by the VL and EID county deck scripts:
#   vl_county_indicators.csv  (written by export_vl_for_map.R after county_vl_decks_baseR.R)
#   eid_county_indicators.csv (written by eid_county_decks_baseR.R)
# Leave the file names "" to use the newest copy found in the folders below.
add_lab    <- TRUE
vl_file    <- ""
eid_file   <- ""
lab_search <- c(getwd(), path.expand("~/2026/CQUIN- Data"), path.expand("~/2026/EID data"), path.expand("~/2026"))
eid_period <- ""     # e.g. "Jan - Oct 2026"; "" = taken from the EID output folder name
# Run the VL and EID analyses as PART of this script (no separate steps):
#   VL : runs the VL analysis script (county_ta_workbook_baseR*.R) and exports its county indicators
#   EID: runs eid_county_decks_baseR*.R up to the county indicators (no PowerPoint decks)
# Leave the script paths "" to use the newest copy found in lab_search.
run_lab_scripts <- TRUE

# Testing labs on the VL & EID tab (conventional labs + POC sites)
#   lab_sites.csv (in this folder) lists the sites. It is created the first time with the 15
#   conventional VL/EID labs on the NASCOP VL and EID dashboards. Add POC sites as new rows:
#     site, type = POC, services = VL;EID (or VL or EID), county, mfl_code (or khis_search)
#   Any site not in conventional_labs (below) is shown as POC.
#   Locations come from KHIS facility coordinates (by MFL code, else by name search).
#   If a site cannot be found, type its lat / lon in the file.
show_lab_sites <- TRUE
# The 15 conventional VL/EID labs in Kenya. Any other site in lab_sites.csv is treated as POC.
conventional_labs <- c(
  "MIGORI COUNTY REFERRAL HOSPITAL LAB", "KNH Nairobi", "KEMRI/Walter Reed CRC Lab, Kericho",
  "AMPATH Care Lab, Eldoret", "KISUMU CRH LAB", "KU Teaching and Referral Hospital", "Coast PGH Lab",
  "BUSIA CRH LAB", "Edarp Nairobi", "KEMRI CDC HIV/R Lab, Kisumu", "KEMRI,Alupe HIV Lab", "NHRL Nairobi",
  "Nyumbani Diagnostic Lab", "KEMRI,Nairobi HIV Lab", "BOMU LAB")
lab_sites_file <- "lab_sites.csv"

# Road distance from each health facility to the lab that tests its samples (VL and EID).
# Facility -> lab pairs come from the VL and EID line lists used by the two lab scripts;
# facility and lab coordinates come from KHIS; the road distance from OpenStreetMap (OSRM).
calc_distance     <- TRUE
osrm_server       <- "https://router.project-osrm.org"   # or your own OSRM server
distance_cache    <- "road_distance_cache.csv"           # saved routes: reruns only ask for new ones
khis_fac_cache    <- "khis_facilities.csv"               # facility coordinates from KHIS (refreshed every 30 days)
facility_level    <- 5                                   # KHIS level of health facilities
far_km            <- 100                                 # "far" facility threshold (km)
vl_linelist_file  <- ""   # optional: VL line list (.csv/.xlsx/.rds) if not found inside the VL script
eid_linelist_file <- ""   # optional: EID line list (.csv/.xlsx/.rds) if not found inside the EID script
col_facility_code <- ""   # optional: force the column names, e.g. "mfl_code"
col_facility_name <- ""   # e.g. "facility"
col_lab           <- "Lab Tested In"   # lab that tested the sample (conventional lab or POC site)
lab_code_map      <- c()  # only if the lab column holds numbers, e.g. c("1" = "KEMRI,Nairobi HIV Lab", "2" = "KEMRI CDC HIV/R Lab, Kisumu")

# Publish to the live map (https://ekiruik.github.io/KHIS-HIV-Map/) at the end of every run
publish_after  <- TRUE
publish_script <- "Publish_KHIS_Map_GitHub.R"   # in the same folder as this script
vl_ta_script    <- ""   # e.g. "~/2026/CQUIN- Data/county_ta_workbook_baseR_v2.R"
eid_script      <- ""   # e.g. "~/2026/EID data/eid_county_decks_baseR_5.R"

# Surveillance dashboards (NASCOP) (shown as a bar at the bottom of the map; open in a new tab)
related_links <- list(
  list(label = "Kenya HIV Incidence Monitoring (Recency)",
       url   = "https://recency-reports.nascop.org/PBIReports/powerbi/RECENCY/Kenya%20HIV%20Incidence%20Monitoring"),
  list(label = "Viral Load dashboard", url = "https://viralload.nascop.org/"),
  list(label = "EID dashboard",        url = "https://eid.nascop.org/")
)

out_dir  <- "outputs"
dir.create(out_dir, showWarnings = FALSE)
out_html <- file.path(out_dir, "KHIS_HIV_Map_Service_Reporting.html")
out_xlsx <- file.path(out_dir, "KHIS_HIV_Map_Service_Reporting_data.xlsx")

# Services = the 7 HIV reporting forms (Rev 2023). `regex` finds the KHIS dataset by
# name; paste a dataset UID into `uid` to force it.
services <- tribble(
  ~key,    ~service,                          ~regex,                              ~uid,
  "hts",   "HIV Testing Services & PrEP",     "731-1\\b.*2023",                    NA,
  "emtct", "EMTCT",                           "731-2\\b.*2023",                    NA,
  "art",   "HIV & TB Treatment",              "731-3\\b.*2023",                    NA,
  "vmmc",  "Medical Male Circumcision",       "731-4\\b.*2023",                    NA,
  "pep",   "Post-Exposure Prophylaxis",       "731-5\\b.*2023",                    NA,
  "kp",    "Key Populations",                 "Key Population.*2023",              NA,
  "vp",    "Vulnerable Populations",          "Vulnerable Population.*2023",       NA
)
services$uid <- as.character(services$uid)

metrics <- tribble(
  ~key,         ~label,                    ~type,
  "rate",       "Reporting rate",          "rate",
  "rate_ot",    "Reporting rate on time",  "rate",
  "actual",     "Actual reports",          "count",
  "actual_ot",  "Actual reports on time",  "count",
  "expected",   "Expected reports",        "count"
)

# ---- SERVICE DELIVERY (MOH 731 Rev 2023 + MOH 643B) ---------------------------
# Catalogue of KHIS data elements -> clean variables. Monthly counts are SUMMED over
# the selected date range; "Currently on ART" is CUMULATIVE (stock) and shows the value
# at the END month of the range. `match` = regex used to find the element by name in KHIS;
# fill `uid` in del_uid_override (named by code/key) to force a specific element.
add_delivery <- TRUE
fy_start_month <- 7                       # Kenya financial year starts in July
age_lab <- c("<1" = "<1 yr", "1-4" = "1\u20134 yrs", "2-9" = "2\u20139 yrs", "5-9" = "5\u20139 yrs",
             "10-14" = "10\u201314 yrs", "15-19" = "15\u201319 yrs", "20-24" = "20\u201324 yrs", "25+" = "25+ yrs")
child_ages <- c("<1", "1-4", "2-9", "5-9", "10-14")
art_ages   <- c("<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25+")
sex_lab    <- c(M = "Male", F = "Female")
agesex <- function(prefix, nums, ages) tibble(code = sprintf("%s%02d", prefix, nums),
                                              age = rep(ages, each = 2), sex = rep(c("M", "F"), length(ages)))
prep_pop <- tribble(
  ~off, ~grp,                              ~sex,
  0,    "General population",              "M",
  1,    "General population",              "F",
  2,    "MSM/MSW",                         "M",
  3,    "FSW",                             "F",
  4,    "PWID/PWUD",                       "M",
  5,    "PWID/PWUD",                       "F",
  6,    "Discordant couples",              "M",
  7,    "Discordant couples",              "F",
  8,    "Vulnerable populations",          "M",
  9,    "Vulnerable populations",          "F",
  10,   "AYP (15\u201324 yrs)",                 "M",
  11,   "AYP (15\u201324 yrs)",                 "F",
  12,   "Pregnant & breastfeeding women",  "F")
prep_rows <- function(area, short, start) prep_pop |>
  mutate(code = sprintf("HV01-%02d", start + off), area = area, short = short) |> select(-off)
spoint <- c("ANC", "L&D", "PNC \u22646 wks", "PNC >6 wks")

del_cat <- bind_rows(
  tibble(area = "HIV testing (HTS)", short = "HTS tests (facility)", code = "HV01-03"),
  agesex("HV01-", 6:15, c("2-9", "10-14", "15-19", "20-24", "25+")) |>
    mutate(area = "HIV positive (HTS)", short = "HTS positive"),
  tibble(area = "HIV self-test kits used", short = "Self-test kits", code = c("643B-ORAL", "643B-BLOOD"),
         grp = c("Oral", "Blood-based"),
         match = c("643B.*self.?test.*oral", "643B.*self.?test.*blood"), exact_only = TRUE),
  prep_rows("PrEP: new initiations", "PrEP new", 19),
  prep_rows("PrEP: diagnosed with STI", "PrEP STI", 32),
  agesex("HV03-", 1:14, art_ages)  |> mutate(area = "ART: newly started", short = "Started ART"),
  agesex("HV03-", 15:28, art_ages) |> mutate(area = "ART: currently on ART (cumulative)",
                                             short = "On ART", stock = TRUE),
  tibble(area = "EMTCT: tested (initial)", short = "EMTCT tested",
         code = c("HV02-02", "HV02-04", "HV02-06", "HV02-08"), grp = spoint),
  tibble(area = "EMTCT: HIV positive", short = "EMTCT positive",
         code = sprintf("HV02-%02d", 10:13), grp = spoint),
  tibble(area = "EMTCT: started HAART", short = "EMTCT started HAART",
         code = sprintf("HV02-%02d", 15:18), grp = spoint),
  tibble(area = "EMTCT: HBV screened positive", short = "HBV screened positive", code = "HV02-20")
) |>
  mutate(stock = coalesce(stock, FALSE), exact_only = coalesce(exact_only, FALSE),
         match = coalesce(match, paste0(code, "(?![0-9])")))
for (cc in c("grp", "age", "sex")) if (!cc %in% names(del_cat)) del_cat[[cc]] <- NA_character_
# single-sex groups (MSM, FSW, PBFW) don't repeat the sex in their name
del_cat <- del_cat |>
  group_by(area, grp) |> mutate(n_sex = n_distinct(na.omit(sex))) |> ungroup() |>
  mutate(detail = pmap_chr(list(grp, age, sex, n_sex), function(g, a, x, ns) {
           parts <- c(if (!is.na(g)) g, if (!is.na(a)) age_lab[[a]],
                      if (!is.na(x) && (is.na(g) || ns > 1)) sex_lab[[x]])
           if (length(parts)) paste(parts, collapse = ", ") else "Total" }),
         variable = ifelse(detail == "Total", short, paste0(short, ": ", detail))) |>
  select(-n_sex)
# Exact KHIS names (as in KHIS Data Visualizer / pivot table). Matching uses these FIRST,
# searching both KHIS indicators and data elements, so the map shows the same numbers as KHIS.
khis_exact <- tribble(
  ~code, ~exact_name,
  "HV03-18", "MOH 731_HIV_TB_OnART_1-4 (F) HV03-18",
  "HV03-17", "MOH 731_HIV_TB_OnART_1-4 (M) HV03-17",
  "HV03-22", "MOH 731_HIV_TB_OnART_10-14_(F)_HV03-22",
  "HV03-21", "MOH 731_HIV_TB_OnART_10-14_(M)_HV03-21",
  "HV03-24", "MOH 731_HIV_TB_OnART_15-19_(F)_HV03-24",
  "HV03-23", "MOH 731_HIV_TB_OnART_15-19_(M)_HV03-23",
  "HV03-26", "MOH 731_HIV_TB_OnART_20-24_(F)_HV03-26",
  "HV03-25", "MOH 731_HIV_TB_OnART_20-24_(M)_HV03-25",
  "HV03-28", "MOH 731_HIV_TB_OnART_25+_(F)_HV03-28",
  "HV03-27", "MOH 731_HIV_TB_OnART_25+_(M)_HV03-27",
  "HV03-20", "MOH 731_HIV_TB_OnART_5-9 (F) HV03-20",
  "HV03-19", "MOH 731_HIV_TB_OnART_5-9(M)HV03-19",
  "HV03-16", "MOH 731_HIV_TB_OnART_<1 (F) HV03-16",
  "HV03-15", "MOH 731_HIV_TB_OnART_<1 (M) HV03-15",
  "HV01-03", "MOH 731_HTS_Tests_facility_HV01-03",
  "HV01-09", "MOH 731_HTS_Positive_10-14 _(F) (Including PMTCT)_HV01-09",
  "HV01-08", "MOH 731_HTS_Positive_10-14 _(M)_HV01-08",
  "HV01-11", "MOH 731_HTS_Positive_15-19 _(F) (Including PMTCT)_HV01-11",
  "HV01-10", "MOH 731_HTS_Positive_15-19 _(M)_HV01-10",
  "HV01-07", "MOH 731_HTS_Positive_2-9 _(F) (Including PMTCT)_ HV01-07",
  "HV01-06", "MOH 731_HTS_Positive_2-9 _(M)_ HV01-06",
  "HV01-13", "MOH 731_HTS_Positive_20-24 _(F) (Including PMTCT)_HV01-13",
  "HV01-12", "MOH 731_HTS_Positive_20-24 _(M)_HV01-12",
  "HV01-15", "MOH 731_HTS_Positive_25+ _(F) (Including PMTCT)_HV01-15",
  "HV01-14", "MOH 731_HTS_Positive_25+ _(M)_HV01-14",
  "HV01-30", "MOH 731_HTS_No. Initiated on PrEP (NEW)_AYP (15-24yrs) _(F)_ HV01-30",
  "HV01-29", "MOH 731_HTS_No. Initiated on PrEP (NEW)_AYP (15-24yrs) _(M)_ HV01-29",
  "HV01-26", "MOH 731_HTS_No. Initiated on PrEP (NEW)_Discordant Couple _(F)_ HV01-26",
  "HV01-25", "MOH 731_HTS_No. Initiated on PrEP (NEW)_Discordant Couple _(M)_ HV01-25",
  "HV01-22", "MOH 731_HTS_No. Initiated on PrEP (NEW)_FSW_ HV01-22",
  "HV01-20", "MOH 731_HTS_No. Initiated on PrEP (NEW)_General popn _(F)_ HV01-20",
  "HV01-19", "MOH 731_HTS_No. Initiated on PrEP (NEW)_General popn _(M)_ HV01-19",
  "HV01-21", "MOH 731_HTS_No. Initiated on PrEP (NEW)_MSM/MSW _ HV01-21",
  "HV01-24", "MOH 731_HTS_No. Initiated on PrEP (NEW)_PWID/PWUD _(F)_ HV01-24",
  "HV01-23", "MOH 731_HTS_No. Initiated on PrEP (NEW)_PWID/PWUD _(M)_ HV01-23",
  "HV01-31", "MOH 731_HTS_No. Initiated on PrEP (NEW)_Pregnant and breastfeeding women HV01-31",
  "HV01-28", "MOH 731_HTS_No. Initiated on PrEP (NEW)_Vulnerable Pop. _(F)_ HV01-28",
  "HV01-27", "MOH 731_HTS_No. Initiated on PrEP (NEW)_Vulnerable Pop. _(M)_ HV01-27",
  "HV01-44", "MOH 731_HTS_No. on PrEP Diagnosed with STI_)_Pregnant and breastfeeding women HV01-44",
  "HV01-43", "MOH 731_HTS_No. on PrEP Diagnosed with STI_AYP (15-24 yrs) _(F)_ HV01-43",
  "HV01-42", "MOH 731_HTS_No. on PrEP Diagnosed with STI_AYP (15-24 yrs) _(M)_ HV01-42",
  "HV01-39", "MOH 731_HTS_No. on PrEP Diagnosed with STI_Discordant _(F)_ Couple HV01-39",
  "HV01-38", "MOH 731_HTS_No. on PrEP Diagnosed with STI_Discordant _(M)_ Couple HV01-38",
  "HV01-35", "MOH 731_HTS_No. on PrEP Diagnosed with STI_FSW_ HV01-35",
  "HV01-33", "MOH 731_HTS_No. on PrEP Diagnosed with STI_General popn _(F)_ HV01-33",
  "HV01-32", "MOH 731_HTS_No. on PrEP Diagnosed with STI_General popn _(M)_ HV01-32",
  "HV01-34", "MOH 731_HTS_No. on PrEP Diagnosed with STI_MSM/MSW_HV01-34",
  "HV01-37", "MOH 731_HTS_No. on PrEP Diagnosed with STI_PWID/PWUD _(F)_ HV01-37",
  "HV01-36", "MOH 731_HTS_No. on PrEP Diagnosed with STI_PWID/PWUD _(M)_ HV01-36",
  "HV01-41", "MOH 731_HTS_No. on PrEP Diagnosed with STI_Vulnerable Pop. _(F)_ HV01-41",
  "HV01-40", "MOH 731_HTS_No. on PrEP Diagnosed with STI_Vulnerable Pop. _(M)_ HV01-40",
  "643B-ORAL", "MOH 643B_Rev 2023_HIV self test kit- oral Number of Tests done",
  "643B-BLOOD", "MOH 643B_Rev 2023_HIV self test kit- Blood based Number of Tests done",
  "HV03-04", "MOH 731_HIV_TB_StartART_1-4 (F) HV03-04",
  "HV03-03", "MOH 731_HIV_TB_StartART_1-4 (M) HV03-03",
  "HV03-08", "MOH 731_HIV_TB_StartART_10-14_(F)_HV03-08",
  "HV03-07", "MOH 731_HIV_TB_StartART_10-14_(M)_HV03-07",
  "HV03-10", "MOH 731_HIV_TB_StartART_15-19_(F)_HV03-10",
  "HV03-09", "MOH 731_HIV_TB_StartART_15-19_(M)_HV03-09",
  "HV03-12", "MOH 731_HIV_TB_StartART_20-24_(F)_HV03-12",
  "HV03-11", "MOH 731_HIV_TB_StartART_20-24_(M)_HV03-11",
  "HV03-14", "MOH 731_HIV_TB_StartART_25+_(F)_HV03-14",
  "HV03-13", "MOH 731_HIV_TB_StartART_25+_(M)_HV03-13",
  "HV03-06", "MOH 731_HIV_TB_StartART_5-9 (F) HV03-06",
  "HV03-05", "MOH 731_HIV_TB_StartART_5-9 (M) HV03-05",
  "HV03-02", "MOH 731_HIV_TB_StartART_<1 (F) HV03-02",
  "HV03-01", "MOH 731_HIV_TB_StartART_<1 (M) HV03-01",
  "HV02-15", "MOH 731_EMTCT_Start HAART_ANC_HV02-15",
  "HV02-16", "MOH 731_EMTCT_Start HAART_L&D_HV02-16",
  "HV02-17", "MOH 731_EMTCT_Start HAART_PNC <= 6 weeks_HV02-17",
  "HV02-18", "MOH 731_EMTCT_Start HAART_PNC>6weeks_HV02-18",
  "HV02-02", "MOH 731_EMTCT_Tested at ANC_Initial_HV02-02",
  "HV02-04", "MOH 731_EMTCT_Tested at L&D_Initial_HV02-04",
  "HV02-06", "MOH 731_EMTCT_Tested at PNC_<=6 weeks_Initial_HV02-06",
  "HV02-08", "MOH 731_EMTCT_Tested at PNC_>6 weeks_Initial_HV02-08",
  "HV02-20", "MOH 731_EMTCT_HBV Screened_Positive_HV02-20",
  "HV02-13", "MOH 731_EMTCT_Positive PNC >6weeks_HV02-13",
  "HV02-11", "MOH 731_EMTCT_Positive Results _L&D_HV02-11",
  "HV02-10", "MOH 731_EMTCT_Positive Results_ANC_HV02-10",
  "HV02-12", "MOH 731_EMTCT_Positive Results_PNC <=6weeks_HV02-12"
)
del_cat <- left_join(del_cat, khis_exact, by = "code")

# ---- Data check against KHIS -------------------------------------------------
# 1) The script always compares the county totals with the Kenya value pulled directly from KHIS.
# 2) Optional: put a KHIS export (Data Visualizer -> Download -> Excel, data in rows = items,
#    columns = months, org unit = Kenya) in this folder and give its file name here:
khis_export_file <- ""   # e.g. "data - 2026-11-26T091540.382.xls"
del_uid_override <- character(0)   # e.g. c("HV01-03" = "abcdEFGhij1")

navy      <- "#1F4E79"
navy_ramp <- c("#DEEBF7", "#9ECAE1", "#4292C6", "#2171B5", "#1F4E79")

end_date <- as.Date(paste0(end_period, "01"), "%Y%m%d")
months   <- format(seq(end_date, by = "-1 month", length.out = n_months), "%Y%m")  # latest first
mlab     <- function(pe) format(as.Date(paste0(pe, "01"), "%Y%m%d"), "%b %Y")
all_lab  <- paste0("Last ", n_months, " months (", mlab(tail(months, 1)), " \u2013 ", mlab(months[1]), ")")

# ---- 2. KHIS API HELPERS -----------------------------------------------------
auth_mode   <- NULL
cookie_file <- tempfile(fileext = ".cookies")

add_auth <- function(req, mode = auth_mode) {
  switch(mode,
    pat     = req_headers(req, Authorization = paste("ApiToken", khis_pat)),
    basic   = req_auth_basic(req, khis_user, khis_pass),
    session = req_cookie_preserve(req, cookie_file))
}

# Returns HTTP status of /api/me for a given auth mode
check_me <- function(mode) {
  request(base_url) |> req_url_path_append("api", "me") |>
    req_url_query(fields = "name") |> add_auth(mode) |>
    req_error(is_error = \(r) FALSE) |> req_timeout(60) |>
    req_perform() |> resp_status()
}

# Session (cookie) login — for KHIS setups that reject Basic auth
session_login <- function() {
  unlink(cookie_file)
  # DHIS2 2.41+ JSON login
  try(request(base_url) |> req_url_path_append("api", "auth", "login") |>
        req_body_json(list(username = khis_user, password = khis_pass)) |>
        req_cookie_preserve(cookie_file) |> req_error(is_error = \(r) FALSE) |>
        req_perform(), silent = TRUE)
  if (check_me("session") == 200) return(200)
  # Older DHIS2 form login
  try(request(base_url) |> req_url_path_append("dhis-web-commons-security", "login.action") |>
        req_body_form(j_username = khis_user, j_password = khis_pass) |>
        req_cookie_preserve(cookie_file) |> req_error(is_error = \(r) FALSE) |>
        req_perform(), silent = TRUE)
  check_me("session")
}

khis_login <- function() {
  res <- c()
  if (nzchar(khis_pat)) {
    res["Token (KHIS_PAT)"] <- check_me("pat")
    if (res[["Token (KHIS_PAT)"]] == 200) return(list(mode = "pat", res = res))
  }
  if (nzchar(khis_user)) {
    res["Basic auth"] <- check_me("basic")
    if (res[["Basic auth"]] == 200) return(list(mode = "basic", res = res))
    res["Session login"] <- session_login()
    if (res[["Session login"]] == 200) return(list(mode = "session", res = res))
  }
  list(mode = NULL, res = res)
}

# Every KHIS analytics answer is saved (khis_analytics_cache.rds). If KHIS analytics is down
# (e.g. "referenced table does not exist ... analytics job"), the last saved answer is used instead.
an_cache_file <- "khis_analytics_cache.rds"
.an_cache <- new.env()
if (file.exists(an_cache_file)) try(list2env(readRDS(an_cache_file), envir = .an_cache), silent = TRUE)
used_cache <- FALSE; analytics_down <- FALSE
an_down_msg <- "analytics job|referenced table does not exist|42P01|analytics tables"
khis_request <- function(path, query = list(), simplify = TRUE) {
  request(base_url) |>
    req_url_path_append("api", path) |>
    req_url_query(!!!query, .multi = "explode") |>
    add_auth() |>
    req_timeout(600) |>
    req_retry(max_tries = 3) |>
    req_error(body = function(resp) {                     # show KHIS's own reason (e.g. for HTTP 409)
      b <- tryCatch(resp_body_json(resp), error = function(e) NULL)
      if (!is.null(b$message)) paste0("KHIS says: ", b$message, " [", path, "]") else paste0("[", path, "]")
    }) |>
    req_perform() |>
    resp_body_json(simplifyVector = simplify)
}
dhis_get <- function(path, query = list(), simplify = TRUE) {
  if (!grepl("^analytics", path)) return(khis_request(path, query, simplify))
  key <- paste(path, simplify, paste(names(query), vapply(query, function(x) paste(x, collapse = "|"), ""),
                                     sep = "=", collapse = "&"))
  res <- tryCatch(khis_request(path, query, simplify), error = function(e) {
    if (grepl(an_down_msg, conditionMessage(e), ignore.case = TRUE)) {
      analytics_down <<- TRUE
      if (exists(key, envir = .an_cache, inherits = FALSE)) { used_cache <<- TRUE; return(get(key, envir = .an_cache)) }
    }
    stop(e)
  })
  assign(key, res, envir = .an_cache)
  res
}

# Connection test
lg <- khis_login()
cat("\nLogin attempts (HTTP status):\n"); print(lg$res)
if (is.null(lg$mode) && interactive()) {          # wrong password -> pop-up again
  cat("\nLogin rejected: please re-enter your KHIS username/password.\n")
  khis_pat <- ""; cr <- ask_creds(khis_user); khis_user <- cr$user; khis_pass <- cr$pass
  lg <- khis_login(); print(lg$res)
}
if (is.null(lg$mode)) stop(
  "KHIS rejected every login method (401). The username/password are not being accepted.\n",
  "Confirm you can log in at ", base_url, " in a browser with the SAME username/password,\n",
  "then run again and re-enter them in the pop-up.")
auth_mode <- lg$mode
me <- dhis_get("me", list(fields = "name"))
cat("Connected to KHIS as:", me$name, " | method:", auth_mode, "\n\n")

root_ou <- dhis_get("organisationUnits", list(level = 1, fields = "id,name",
                                              paging = "false"))$organisationUnits$id[1]
ou_dim  <- paste0("ou:", root_ou, ";LEVEL-", map_level)

# ---- 3. FIND THE 7 SERVICE DATASETS -----------------------------------------
ds_all <- dhis_get("dataSets", list(filter = "name:ilike:731",
                                    fields = "id,name,periodType", paging = "false"))$dataSets
ds_all <- if (NROW(ds_all)) as_tibble(ds_all) else tibble(id = character(), name = character(),
                                                           periodType = character())
ds_name <- character(nrow(services))
for (i in seq_len(nrow(services))) {
  if (!is.na(services$uid[i]) && nzchar(services$uid[i])) {
    ds_name[i] <- dhis_get(paste0("dataSets/", services$uid[i]), list(fields = "name"))$name
    next
  }
  hits <- ds_all |>
    filter(str_detect(name, regex(services$regex[i], ignore_case = TRUE))) |>
    arrange(desc(periodType == "Monthly"), nchar(name))
  if (nrow(hits)) { services$uid[i] <- hits$id[1]; ds_name[i] <- hits$name[1] }
}
services$dataset <- ds_name
cat("\n", strrep("=", 78), "\n  SERVICE DATASETS (KHIS)\n", strrep("=", 78), "\n", sep = "")
cat(sprintf("  %-30s %s  (%s)\n", services$service,
            ifelse(is.na(services$uid), "NOT FOUND", services$dataset),
            ifelse(is.na(services$uid), "-", services$uid)), sep = "")
cat("  If one is wrong/missing: paste its dataset UID into `uid` in the services table.\n",
    strrep("=", 78), "\n", sep = "")
if (any(is.na(services$uid))) warning("Not found and left out: ",
                                      paste(services$service[is.na(services$uid)], collapse = ", "))
services <- filter(services, !is.na(uid))
if (!nrow(services)) stop("None of the service datasets was found in KHIS.")

# ---- 4. BOUNDARIES (GEOSPATIAL LAYERS) --------------------------------------
message("Downloading boundaries (level ", map_level, ") ...")
ous <- dhis_get("organisationUnits",
                list(level = map_level, fields = "id,name,parent[name],geometry", paging = "false"),
                simplify = FALSE)$organisationUnits
ou_tbl <- tibble(ou_uid  = vapply(ous, function(o) o$id, character(1)),
                 ou_name = vapply(ous, function(o) o$name, character(1)),
                 parent  = vapply(ous, function(o) o$parent$name %||% "", character(1)))
features <- compact(lapply(ous, function(o) {
  g <- o$geometry
  if (is.null(g) || !g$type %in% c("Polygon", "MultiPolygon")) return(NULL)
  list(type = "Feature",
       properties = list(ou_uid = o$id, ou_name = o$name,
                         parent = if (is.null(o$parent$name)) "" else o$parent$name),
       geometry = g)
}))
if (length(features) < length(ous))
  warning(length(ous) - length(features), " org unit(s) have no boundary in KHIS and will not be drawn.")
if (!length(features)) stop("KHIS returned no polygon geometry for level ", map_level)
shp <- st_read(toJSON(list(type = "FeatureCollection", features = features),
                      auto_unbox = TRUE, digits = NA), quiet = TRUE)
message("Boundaries: KHIS (", length(features), " of ", length(ous), " org units)")
shp <- shp |>
  st_make_valid() |>
  st_simplify(preserveTopology = TRUE, dTolerance = 0.003) |>
  mutate(ou_name = str_squish(str_remove(ou_name, regex("\\s*County$", ignore_case = TRUE)))) |>
  arrange(ou_name)

# ---- 4a. CLEAN BOUNDARIES (fixes misplaced shapes, e.g. Taita Taveta) -------
# KHIS polygons can contain stray pieces: parts with latitude/longitude swapped, parts
# outside Kenya, or tiny fragments far from the county. These are fixed or dropped, and
# each county's label goes on its main (largest) piece.
ken_box <- c(xmin = 33.4, xmax = 42.4, ymin = -5.2, ymax = 5.6)
in_kenya <- function(p) { bb <- st_bbox(p)
  bb[["xmin"]] >= ken_box[["xmin"]] && bb[["xmax"]] <= ken_box[["xmax"]] &&
  bb[["ymin"]] >= ken_box[["ymin"]] && bb[["ymax"]] <= ken_box[["ymax"]] }
swap_xy <- function(p) st_polygon(lapply(p, function(r) r[, c(2, 1), drop = FALSE]))
geom_log <- character(0)
clean_geom <- function(g, nm) {
  parts <- if (inherits(g, "MULTIPOLYGON")) lapply(g, st_polygon)
           else if (inherits(g, "POLYGON")) list(g)
           else lapply(st_cast(st_sfc(g), "POLYGON"), identity)
  out <- list()
  for (p in parts) {
    if (in_kenya(p)) { out[[length(out) + 1]] <- p; next }
    sp <- swap_xy(p)
    if (in_kenya(sp)) { out[[length(out) + 1]] <- sp
      geom_log <<- c(geom_log, paste0(nm, ": part with lat/long swapped \u2014 corrected")); next }
    geom_log <<- c(geom_log, paste0(nm, ": part outside Kenya \u2014 removed"))
  }
  if (!length(out)) { geom_log <<- c(geom_log, paste0(nm, ": no valid shape left \u2014 kept original")); return(g) }
  if (length(out) > 1) {
    pl   <- st_sfc(out)                                   # planar (degrees) for area/distance
    a    <- as.numeric(st_area(pl)); main <- which.max(a)
    d    <- as.numeric(st_distance(pl, pl[main]))
    keep <- a >= 0.02 * max(a) | d <= 0.3
    if (any(!keep)) geom_log <<- c(geom_log, paste0(nm, ": ", sum(!keep), " stray fragment(s) far from the county \u2014 removed"))
    out <- out[keep]
  }
  st_multipolygon(lapply(out, unclass))
}
crs_shp <- st_crs(shp)
g_clean <- mapply(clean_geom, st_geometry(shp), shp$ou_name, SIMPLIFY = FALSE)
st_geometry(shp) <- st_sfc(g_clean, crs = crs_shp)
shp <- st_make_valid(shp)
if (length(geom_log)) { cat("\nBOUNDARY FIXES:\n"); cat(paste0("  ", geom_log, "\n"), sep = "") } else
  cat("Boundaries checked: no misplaced pieces found.\n")

# ---- 4a-2. CHECK EACH COUNTY AGAINST A REFERENCE MAP OF KENYA ------------------
bcheck <- NULL; ref_ok <- FALSE
if (boundary_check && map_level == 2) {
  ref_file <- file.path(out_dir, "natural_earth", "kenya_counties_reference.geojson")
  dir.create(dirname(ref_file), showWarnings = FALSE, recursive = TRUE)
  if (!file.exists(ref_file)) try(download.file(ref_url, ref_file, mode = "wb", quiet = TRUE), silent = TRUE)
  ref <- if (file.exists(ref_file) && file.size(ref_file) > 1000)
    tryCatch(st_read(ref_file, quiet = TRUE) |> transmute(ref_name = shapeName), error = function(e) NULL)
  if (is.null(ref) && requireNamespace("rnaturalearth", quietly = TRUE))
    ref <- tryCatch(rnaturalearth::ne_download(scale = 10, type = "states", category = "cultural",
                                               returnclass = "sf") |>
                      filter(admin == "Kenya") |> transmute(ref_name = name), error = function(e) NULL)
  if (is.null(ref) || !nrow(ref)) {
    message("\n*** Reference county map could not be downloaded (", ref_url, ").\n",
            "*** Boundary check and Taita Taveta fix were NOT applied. Check internet access to github.com,\n",
            "*** or download that file and save it as: ", normalizePath(ref_file, mustWork = FALSE))
  } else {
    nk   <- function(x) gsub("[^a-z]", "", tolower(str_remove_all(x, regex("county|city", ignore_case = TRUE))))
    ref_ok <- TRUE
    ref  <- st_make_valid(st_transform(ref, 4326)); ref$key <- nk(ref$ref_name)
    refp <- st_set_crs(st_geometry(ref), NA)
    khp  <- st_set_crs(st_geometry(shp), NA)
    area <- function(g) if (length(g) && !all(st_is_empty(g))) sum(as.numeric(st_area(g))) else 0
    hits <- st_intersects(khp, refp)
    bcheck <- map_dfr(seq_len(nrow(shp)), function(i) {
      same <- which(ref$key == nk(shp$ou_name[i]))[1]
      a_kh <- area(khp[i])
      ov   <- vapply(hits[[i]], function(j) area(suppressWarnings(st_intersection(khp[i], refp[j]))), numeric(1))
      best <- if (length(ov)) hits[[i]][which.max(ov)] else NA_integer_
      in_right <- if (!is.na(same) && same %in% hits[[i]]) ov[hits[[i]] == same] else 0
      tibble(County = shp$ou_name[i],
             `Reference county found` = !is.na(same),
             `% of KHIS shape inside the right county` = round(100 * in_right / max(a_kh, 1e-12), 1),
             `% of the county covered by KHIS shape`   = if (is.na(same)) NA_real_ else
               round(100 * in_right / max(area(refp[same]), 1e-12), 1),
             `KHIS shape mostly lies in` = if (is.na(best)) "outside Kenya" else ref$ref_name[best],
             `Distance between centres (km)` = if (is.na(same)) NA_real_ else
               round(111 * as.numeric(st_distance(st_centroid(khp[i]), st_centroid(refp[same]))), 0))
    }) |>
      mutate(Status = case_when(
        !`Reference county found` ~ "NO REFERENCE",
        `% of KHIS shape inside the right county` < 50 |
          nk(`KHIS shape mostly lies in`) != nk(County) ~ "WRONG PLACE",
        `% of KHIS shape inside the right county` < 75 |
          `% of the county covered by KHIS shape` < 75 ~ "CHECK",
        TRUE ~ "OK"))
    bad <- bcheck |> filter(Status != "OK")
    cat("\nCOUNTY BOUNDARY CHECK (KHIS vs reference map):", sum(bcheck$Status == "OK"), "of",
        nrow(bcheck), "counties OK\n")
    if (nrow(bad)) print(as.data.frame(bad[, c("County", "% of KHIS shape inside the right county",
                                              "% of the county covered by KHIS shape",
                                              "KHIS shape mostly lies in", "Distance between centres (km)",
                                              "Status")]), row.names = FALSE)
    if (fix_counties) {
      fixme <- which(bcheck$Status == "WRONG PLACE" |
                     (nk(shp$ou_name) %in% nk(force_reference) & bcheck$`Reference county found`))
      for (i in fixme) {
        same <- which(ref$key == nk(shp$ou_name[i]))[1]
        st_geometry(shp)[i] <- st_cast(st_geometry(ref)[same], "MULTIPOLYGON")
        bcheck$Status[i] <- paste0("FIXED (reference shape used", 
                                   if (nk(shp$ou_name[i]) %in% nk(force_reference)) ", forced" else "", ")")
      }
      if (length(fixme)) cat("Replaced with the reference shape:", paste(shp$ou_name[fixme], collapse = ", "), "\n")
    }
  }
}

# ---- 4a-3. MATCH EVERY KHIS COUNTY TO ONE SHAPE --------------------------------
# KHIS can hold an old/duplicate county org unit that has the boundary while the active one
# (that carries the data) has none — the county then shows grey ("No data"). Here every KHIS
# org unit is linked by NAME to one drawn shape, and data are attached to that shape.
nkey <- function(x) gsub("[^a-z]", "", tolower(str_remove_all(x, regex("county|city", ignore_case = TRUE))))
shp$key    <- nkey(shp$ou_name)
ou_tbl$key <- nkey(ou_tbl$ou_name)
match_log  <- character(0)
# a) two shapes with the same county name -> keep the one that best matches the reference map
for (k in unique(shp$key[duplicated(shp$key)])) {
  idx <- which(shp$key == k)
  sc  <- vapply(idx, function(i) {
    g <- st_set_crs(st_geometry(shp)[i], NA)
    if (ref_ok && k %in% ref$key) {
      r <- st_set_crs(st_geometry(ref)[which(ref$key == k)[1]], NA)
      x <- suppressWarnings(st_intersection(g, r)); if (length(x)) sum(as.numeric(st_area(x))) else 0
    } else sum(as.numeric(st_area(g)))
  }, numeric(1))
  keep <- idx[which.max(sc)]
  match_log <- c(match_log, paste0(shp$ou_name[keep], ": ", length(idx), " shapes in KHIS \u2014 kept the correct one"))
  shp <- shp[-setdiff(idx, keep), ]
}
# b) KHIS counties with no shape at all -> use the reference outline
miss <- ou_tbl |> filter(!key %in% shp$key) |> distinct(key, .keep_all = TRUE)
if (nrow(miss)) {
  if (ref_ok) {
    for (r in seq_len(nrow(miss))) {
      j <- which(ref$key == miss$key[r])[1]
      if (is.na(j)) { match_log <- c(match_log, paste0(miss$ou_name[r], ": no shape in KHIS or reference map \u2014 not drawn")); next }
      new <- st_sf(ou_uid = miss$ou_uid[r],
                   ou_name = str_squish(str_remove(miss$ou_name[r], regex("\\s*County$", ignore_case = TRUE))),
                   parent = miss$parent[r], key = miss$key[r],
                   geometry = st_cast(st_geometry(ref)[j], "MULTIPOLYGON"))
      new <- st_set_crs(new, st_crs(shp)); st_geometry(new) <- attr(shp, "sf_column")
      shp <- rbind(shp[, names(new)], new)
      match_log <- c(match_log, paste0(new$ou_name, ": no shape in KHIS \u2014 reference outline used"))
    }
  } else match_log <- c(match_log, paste0(miss$ou_name, ": no shape in KHIS \u2014 not drawn"))
}
shp <- arrange(shp, ou_name)
# c) link every KHIS org unit id to the drawn shape with the same name
ou_map <- setNames(shp$ou_uid[match(ou_tbl$key, shp$key)], ou_tbl$ou_uid)
ou_map[shp$ou_uid] <- shp$ou_uid
dup_ids <- ou_tbl$ou_uid[!ou_tbl$ou_uid %in% shp$ou_uid & !is.na(ou_map[ou_tbl$ou_uid])]
if (length(dup_ids)) match_log <- c(match_log, paste0(ou_tbl$ou_name[match(dup_ids, ou_tbl$ou_uid)],
                                                      ": data from a second KHIS org unit linked to the drawn shape"))
if (length(match_log)) { cat("\nCOUNTY MATCHING:\n"); cat(paste0("  ", unique(match_log), "\n"), sep = "") }
map_ou <- function(d) d |> mutate(ou_uid = unname(ou_map[ou_uid])) |> filter(!is.na(ou_uid))

ou_order <- shp$ou_uid
# label position = point inside the county's largest piece
main_piece <- function(g) {
  ps <- if (inherits(g, "MULTIPOLYGON")) lapply(g, st_polygon) else list(g)
  if (length(ps) == 1) return(ps[[1]])
  ps[[which.max(vapply(ps, function(p) as.numeric(st_area(st_sfc(p))), numeric(1)))]]
}
lab_pts <- do.call(rbind, lapply(st_geometry(shp), function(g)
  st_coordinates(suppressWarnings(st_point_on_surface(main_piece(g))))[1, 1:2, drop = FALSE]))
colnames(lab_pts) <- c("X", "Y")
# Manual label positions if a name still sits in the wrong place: c(longitude, latitude)
label_override <- list(
  "Taita Taveta" = c(38.40, -3.45)
)
nk2 <- function(x) gsub("[^a-z]", "", tolower(str_remove_all(x, regex("county|city", ignore_case = TRUE))))
# (label overrides apply only when the county outline itself was corrected, so a label is
#  never moved away from its shape)
if (!ref_ok) label_override <- list()
for (nm in names(label_override)) {
  k <- which(nk2(shp$ou_name) == nk2(nm))
  if (length(k)) lab_pts[k, ] <- label_override[[nm]]
}

# Kenya outline + soft mask outside Kenya (makes the country stand out)
kenya   <- st_make_valid(st_union(st_geometry(shp)))
outline <- st_boundary(kenya)
kbb     <- st_bbox(shp)
mask    <- st_difference(st_as_sfc(st_bbox(c(xmin = kbb[["xmin"]] - 25, ymin = kbb[["ymin"]] - 25,
                                             xmax = kbb[["xmax"]] + 25, ymax = kbb[["ymax"]] + 25),
                                           crs = st_crs(shp))), kenya)

# ---- 4b. WATER: lakes + Indian Ocean (Natural Earth, public domain) ----------
lakes <- NULL; ocean <- NULL
if (add_water) {
  if (!requireNamespace("rnaturalearth", quietly = TRUE)) install.packages("rnaturalearth")
  ne_dir <- file.path(out_dir, "natural_earth"); dir.create(ne_dir, showWarnings = FALSE)
  ne_get <- function(type) {
    for (sc in c(10, 50)) {
      x <- tryCatch(suppressMessages(suppressWarnings(
             rnaturalearth::ne_load(scale = sc, type = type, category = "physical",
                                    destdir = ne_dir, returnclass = "sf"))),
           error = function(e) tryCatch(suppressMessages(suppressWarnings(
             rnaturalearth::ne_download(scale = sc, type = type, category = "physical",
                                        destdir = ne_dir, returnclass = "sf"))),
           error = function(e2) NULL))
      if (!is.null(x)) return(x)
    }
    warning("Could not load Natural Earth '", type, "': map drawn without it."); NULL
  }
  water_box <- st_as_sfc(st_bbox(c(xmin = kbb[["xmin"]] - 6, ymin = kbb[["ymin"]] - 6,
                                   xmax = kbb[["xmax"]] + 6, ymax = kbb[["ymax"]] + 6),
                                 crs = st_crs(4326)))
  crop_to <- function(x) {
    if (is.null(x)) return(NULL)
    x <- st_make_valid(st_transform(x, 4326))
    x <- suppressWarnings(st_intersection(x, water_box))
    x <- x[!st_is_empty(x), ]
    if (!nrow(x)) return(NULL)
    st_simplify(x, preserveTopology = TRUE, dTolerance = 0.005)
  }
  message("Adding lakes and Indian Ocean ...")
  lakes <- crop_to(ne_get("lakes"))
  ocean <- crop_to(ne_get("ocean"))
  if (!is.null(lakes)) {
    nm <- intersect(c("name_en", "name", "NAME"), names(lakes))[1]
    lakes$lake_name <- if (is.na(nm)) "" else as.character(lakes[[nm]])
    lakes$lake_name[is.na(lakes$lake_name)] <- ""
    lakes <- lakes[, "lake_name"]
  }
}
# Text labels for water bodies and neighbouring countries (fixed positions)
geo_labels <- tribble(
  ~label,            ~lng,  ~lat,  ~type,
  "INDIAN OCEAN",    42.30, -3.40, "water",
  "Lake Victoria",   33.25, -0.75, "water",
  "Lake Turkana",    36.05,  3.55, "water",
  "UGANDA",          33.15,  1.75, "country",
  "SOUTH SUDAN",     33.40,  4.95, "country",
  "ETHIOPIA",        38.80,  5.05, "country",
  "SOMALIA",         42.55,  2.10, "country",
  "TANZANIA",        35.40, -3.75, "country"
)
message(nrow(shp), " polygons loaded.")

# ---- 5. PULL REPORTING DATA --------------------------------------------------
pull_reporting <- function(uid, pes = months) {
  res <- dhis_get("analytics.json", list(
    dimension = c(paste0("dx:", paste0(uid, c(".ACTUAL_REPORTS", ".ACTUAL_REPORTS_ON_TIME",
                                              ".EXPECTED_REPORTS"), collapse = ";")),
                  paste0("pe:", paste(pes, collapse = ";")),
                  ou_dim),
    skipMeta = "true"))
  if (!length(res$rows)) return(tibble(dx = character(), pe = character(),
                                       ou_uid = character(), value = numeric()))
  df <- as.data.frame(res$rows, stringsAsFactors = FALSE); names(df) <- res$headers$name
  tibble(dx = df$dx, pe = df$pe, ou_uid = df$ou, value = as.numeric(df$value))
}

pull_errors <- character(0)
raw <- map_dfr(seq_len(nrow(services)), function(i) {
  message("Pulling ", services$service[i], " ...")
  d <- tryCatch(pull_reporting(services$uid[i]), error = function(e) {
    if (analytics_down) {                                  # KHIS analytics tables missing: retrying will not help
      pull_errors <<- c(pull_errors, paste0(services$service[i], ": ", gsub("\\s+", " ", conditionMessage(e))))
      return(NULL) }
    message("  ! ", gsub("\\s+", " ", conditionMessage(e)), "\n    retrying month by month ...")
    # a 409 usually means KHIS refused one part of the request: get each month on its own and skip the refused ones
    bind_rows(lapply(months, function(p) tryCatch(pull_reporting(services$uid[i], p), error = function(e2) {
      pull_errors <<- c(pull_errors, paste0(services$service[i], " ", mlab(p), ": ", gsub("\\s+", " ", conditionMessage(e2))))
      NULL })))
  })
  if (is.null(d) || !nrow(d)) return(NULL)
  mutate(d, svc = services$key[i])
})
if (length(pull_errors)) {
  message("\n  ! KHIS refused ", length(pull_errors), " request(s) (left blank on the map):")
  message(paste0("    ", head(unique(pull_errors), 15), collapse = "\n"))
}
if (!nrow(raw)) {
  if (analytics_down) stop("KHIS analytics is not available right now (the KHIS analytics tables are being rebuilt or ",
    "the analytics job failed). Nothing was changed.\n  - Wait 1-2 hours and run again, or ask the KHIS team to run the analytics job.\n",
    "  - Check: open KHIS > Data Visualizer and load any chart; if it fails there too, it is a KHIS problem.\n",
    "  - After one good run the script keeps a copy (", an_cache_file, ") and uses it automatically when this happens again.",
    call. = FALSE)
  stop("KHIS returned no reporting data for ", mlab(tail(months, 1)), " \u2013 ", mlab(months[1]),
       if (length(pull_errors)) paste0("\nFirst KHIS error: ", pull_errors[1]) else "", call. = FALSE)
}

sum_na <- function(x) if (all(is.na(x))) NA_real_ else sum(x, na.rm = TRUE)
nv     <- function(v) unname(as.numeric(v))          # NA -> null in the browser
pct    <- function(a, b) ifelse(!is.na(b) & b > 0, 100 * a / b, NA_real_)
add_rates <- function(d) d |>
  mutate(actual    = ifelse(!is.na(expected) & is.na(actual),    0, actual),
         actual_ot = ifelse(!is.na(expected) & is.na(actual_ot), 0, actual_ot),
         rate      = pct(actual, expected),
         rate_ot   = pct(actual_ot, expected))

county <- raw |>
  map_ou() |>
  mutate(metric = case_when(str_ends(dx, "ACTUAL_REPORTS_ON_TIME") ~ "actual_ot",
                            str_ends(dx, "ACTUAL_REPORTS")         ~ "actual",
                            str_ends(dx, "EXPECTED_REPORTS")       ~ "expected")) |>
  group_by(svc, pe, ou_uid, metric) |>
  summarise(value = sum(value, na.rm = TRUE), .groups = "drop") |>
  pivot_wider(names_from = metric, values_from = value) |>
  complete(svc = services$key, pe = months, ou_uid = ou_order)
for (k in c("actual", "actual_ot", "expected")) if (!k %in% names(county)) county[[k]] <- NA_real_
county <- county |> filter(ou_uid %in% ou_order)

county_all <- county |>                                   # last n months combined
  group_by(svc, ou_uid) |>
  summarise(across(c(actual, actual_ot, expected), sum_na), .groups = "drop") |>
  mutate(pe = "ALL")
county <- bind_rows(county, county_all) |> add_rates()

national <- county |>
  group_by(svc, pe) |>
  summarise(across(c(actual, actual_ot, expected), sum_na), .groups = "drop") |>
  add_rates()

cat("\nNATIONAL REPORTING RATE:", mlab(months[1]), "\n")
print(national |> filter(pe == months[1]) |>
        left_join(select(services, svc = key, service), by = "svc") |>
        transmute(Service = service, Expected = expected, Actual = actual,
                  `Rate %` = round(rate, 1), `On time %` = round(rate_ot, 1)) |>
        as.data.frame())

# ---- 5b. SERVICE DELIVERY DATA (monthly, county) ------------------------------
del_js <- NULL; del_long <- NULL
if (add_delivery) {
  srch <- function(endpoint, term) {
    q <- list(filter = paste0("name:ilike:", term), fields = "id,name", paging = "false")
    x <- tryCatch(dhis_get(endpoint, q)[[endpoint]], error = function(e) NULL)
    if (NROW(x)) as_tibble(x) |> mutate(type = sub("s$", "", endpoint))
    else tibble(id = character(), name = character(), type = character())
  }
  # MOH 643B is a commodity form: "Number of Tests done" is one column (category option combo)
  # of the data element, so it is looked up as a data element OPERAND (id = element.combo).
  cand <- bind_rows(srch("indicators", "MOH 731"), srch("indicators", "643B"),
                    srch("dataElementOperands", "643B"),
                    srch("dataElements", "MOH 731"), srch("dataElements", "643B")) |>
    distinct(id, .keep_all = TRUE) |>
    mutate(key = tolower(str_squish(name)))
  del_cat$uid <- NA_character_; del_cat$khis_name <- NA_character_; del_cat$khis_type <- NA_character_
  del_cat$match_by <- NA_character_
  for (i in seq_len(nrow(del_cat))) {
    ov <- unname(del_uid_override[del_cat$code[i]])
    if (length(ov) == 1 && !is.na(ov) && nzchar(ov)) {
      del_cat$uid[i] <- ov; del_cat$match_by[i] <- "manual uid"; next }
    hit <- NULL
    if (!is.na(del_cat$exact_name[i])) {                       # 1. exact KHIS name
      hit <- cand |> filter(key == tolower(str_squish(del_cat$exact_name[i]))) |>
        arrange(desc(type == "indicator"), desc(type == "dataElementOperand"))
      if (nrow(hit)) del_cat$match_by[i] <- "exact name"
    }
    if ((is.null(hit) || !nrow(hit)) && !del_cat$exact_only[i]) { # 2. code, Rev 2023 naming only
      hit <- cand |>
        filter(str_detect(name, regex(del_cat$match[i], ignore_case = TRUE)),
               str_detect(name, regex("^MOH 731_|643B_Rev 2023", ignore_case = TRUE))) |>
        arrange(desc(type == "indicator"), nchar(name))
      if (nrow(hit)) del_cat$match_by[i] <- "code (check!)"
    }
    if (!is.null(hit) && nrow(hit)) { del_cat$uid[i] <- hit$id[1]; del_cat$khis_name[i] <- hit$name[1]
                     del_cat$khis_type[i] <- hit$type[1] }
  }
  cat("\n", strrep("=", 90), "\n  SERVICE DELIVERY: clean variable  <-  KHIS data element\n",
      strrep("=", 90), "\n", sep = "")
  cat(sprintf("  %-10s %-48s <- %s  [%s, %s]\n", del_cat$code, del_cat$variable,
              ifelse(is.na(del_cat$uid), "NOT FOUND", del_cat$khis_name),
              ifelse(is.na(del_cat$khis_type), "-", del_cat$khis_type),
              ifelse(is.na(del_cat$match_by), "-", del_cat$match_by)), sep = "")
  cat("  To force an element: del_uid_override <- c(\"HV01-03\" = \"<uid>\")\n", strrep("=", 90), "\n", sep = "")
  if (any(is.na(del_cat$uid))) warning("Not found in KHIS and left out: ",
                                       paste(del_cat$variable[is.na(del_cat$uid)], collapse = "; "))
  del_cat <- filter(del_cat, !is.na(uid))
  if (!nrow(del_cat)) { warning("No service-delivery data elements found."); add_delivery <- FALSE }
}
if (add_delivery) {
  message("Pulling service delivery data (", nrow(del_cat), " data elements) ...")
  chunks <- split(unique(del_cat$uid), ceiling(seq_along(unique(del_cat$uid)) / 20))
  pull_del <- function(ids) {
    res <- dhis_get("analytics.json", list(
      dimension = c(paste0("dx:", paste(ids, collapse = ";")),
                    paste0("pe:", paste(months, collapse = ";")), ou_dim),
      skipMeta = "true"))
    if (!length(res$rows)) return(NULL)
    df <- as.data.frame(res$rows, stringsAsFactors = FALSE); names(df) <- res$headers$name
    tibble(uid = df$dx, pe = df$pe, ou_uid = df$ou, value = as.numeric(df$value))
  }
  del_raw <- map_dfr(chunks, function(ids) {
    tryCatch(pull_del(ids), error = function(e) {
      # KHIS refused the batch (e.g. HTTP 409): ask for each item alone and skip the refused ones
      if (analytics_down) { message("  ! skipped a batch: KHIS analytics not available"); return(NULL) }
      bind_rows(lapply(ids, function(id) tryCatch(pull_del(id), error = function(e2) {
        message("  ! skipped ", paste(del_cat$variable[del_cat$uid == id], collapse = " / "), ": ",
                gsub("\\s+", " ", conditionMessage(e2))); NULL })))
    })
  })
  if (!nrow(del_raw)) del_raw <- tibble(uid = character(), pe = character(), ou_uid = character(), value = numeric())
  del_raw <- map_ou(del_raw)
  del_cat <- mutate(del_cat, ix = row_number() - 1L)            # 0-based index for the browser

  del_long <- del_cat |>
    select(ix, uid, code, area, variable, stock) |>
    left_join(del_raw, by = "uid", relationship = "many-to-many") |>
    filter(is.na(ou_uid) | ou_uid %in% ou_order) |>
    group_by(ix, code, area, variable, stock, ou_uid, pe) |>
    summarise(value = sum_na(value), .groups = "drop") |>
    filter(!is.na(pe)) |>
    complete(nesting(ix, code, area, variable, stock), ou_uid = ou_order, pe = months)

  del_v   <- lapply(del_cat$ix, function(i) {
    d <- del_long[del_long$ix == i, ]
    lapply(months, function(p) { dd <- d[d$pe == p, ]; nv(dd$value[match(ou_order, dd$ou_uid)]) })
  })
  del_nat <- lapply(del_cat$ix, function(i) {
    d <- del_long[del_long$ix == i, ]
    nv(vapply(months, function(p) sum_na(d$value[d$pe == p]), numeric(1)))
  })

  # ---- DATA CHECK: county totals vs Kenya value straight from KHIS -------------
  message("Checking data against KHIS national values ...")
  nat_direct <- map_dfr(split(unique(del_cat$uid), ceiling(seq_along(unique(del_cat$uid)) / 20)), function(ids) {
    res <- tryCatch(dhis_get("analytics.json", list(
      dimension = c(paste0("dx:", paste(ids, collapse = ";")), paste0("pe:", paste(months, collapse = ";")),
                    paste0("ou:", root_ou)), skipMeta = "true")), error = function(e) NULL)
    if (is.null(res) || !length(res$rows)) return(NULL)
    df <- as.data.frame(res$rows, stringsAsFactors = FALSE); names(df) <- res$headers$name
    tibble(uid = df$dx, pe = df$pe, khis_kenya = as.numeric(df$value))
  })
  if (!nrow(nat_direct)) nat_direct <- tibble(uid = character(), pe = character(), khis_kenya = numeric())
  check <- del_long |>
    group_by(ix, pe) |> summarise(map_kenya = sum_na(value), .groups = "drop") |>
    left_join(select(del_cat, ix, code, variable, uid), by = "ix") |>
    left_join(nat_direct, by = c("uid", "pe")) |>
    mutate(diff = coalesce(map_kenya, 0) - coalesce(khis_kenya, 0))
  # optional: compare with a KHIS export file
  if (nzchar(khis_export_file) && file.exists(khis_export_file)) {
    ex <- readxl::read_excel(khis_export_file, col_names = FALSE, .name_repair = "minimal")
    hdr <- which(trimws(as.character(ex[[1]])) == "dataname")[1]
    if (!is.na(hdr)) {
      mcols <- as.character(unlist(ex[hdr, -1]))
      pes   <- format(as.Date(paste("1", mcols), "%d %B %Y"), "%Y%m")
      exl <- ex[(hdr + 1):nrow(ex), ] |> setNames(c("exact_name", pes)) |>
        filter(!is.na(exact_name)) |>
        mutate(across(-exact_name, ~ suppressWarnings(as.numeric(.x)))) |>
        pivot_longer(-exact_name, names_to = "pe", values_to = "export_value") |>
        mutate(key = tolower(str_squish(exact_name)))
      check <- check |>
        left_join(select(del_cat, ix, exact_name), by = "ix") |>
        mutate(key = tolower(str_squish(exact_name))) |>
        left_join(select(exl, key, pe, export_value), by = c("key", "pe")) |>
        select(-key)
      cat("Compared with KHIS export file:", khis_export_file, "\n")
    } else warning("Could not find the 'dataname' header row in ", khis_export_file)
  }
  st_rows <- check |> filter(code %in% c("643B-ORAL", "643B-BLOOD"), pe == months[1])
  if (nrow(st_rows)) { cat("\nHIV self-test kits used, Kenya", mlab(months[1]), ":\n")
    cat(sprintf("  %-40s %s\n", st_rows$variable, scales::comma(st_rows$khis_kenya)), sep = "") }
  n_bad <- sum(abs(check$diff) > 0.5, na.rm = TRUE)
  cat("\nDATA CHECK: county totals vs KHIS Kenya value \u2014", nrow(check) - n_bad, "of", nrow(check),
      "item-months match exactly.\n")
  if (n_bad) { cat("  Mismatches (first 15):\n")
    print(head(as.data.frame(filter(check, abs(diff) > 0.5) |>
                               select(code, variable, pe, map_kenya, khis_kenya, diff)), 15)) }
  if ("export_value" %in% names(check)) {
    ex_bad <- filter(check, !is.na(export_value), abs(coalesce(khis_kenya, 0) - export_value) > 0.5)
    cat("  KHIS export vs pulled Kenya values:", nrow(ex_bad), "mismatch(es).\n")
    if (nrow(ex_bad)) print(head(as.data.frame(select(ex_bad, code, variable, pe, khis_kenya, export_value)), 15))
  }

  # Kenya figures on the map = KHIS national value (as in KHIS dashboards); county sum if missing
  check <- mutate(check, kenya = ifelse(is.na(khis_kenya), map_kenya, khis_kenya))
  del_nat <- lapply(del_cat$ix, function(i) {
    d <- check[check$ix == i, ]; nv(d$kenya[match(months, d$pe)]) })

  mk_views <- function(it) {
    V <- list(list(label = "Total", kind = "agg", idx = I(it$ix)))
    add <- function(lbl, rows, kind = "agg")
      if (length(rows)) V[[length(V) + 1]] <<- list(label = lbl, kind = kind, idx = I(it$ix[rows]))
    sx <- unique(na.omit(it$sex)); ag <- unique(na.omit(it$age)); gp <- unique(na.omit(it$grp))
    if (length(sx) > 1) { add("Male", which(it$sex == "M")); add("Female", which(it$sex == "F")) }
    if (length(ag) > 1) {
      ch <- which(it$age %in% child_ages); ad <- which(!is.na(it$age) & !it$age %in% child_ages)
      if (length(ch) && length(ad)) { add("Children (<15 yrs)", ch); add("15+ yrs", ad) }
      for (a in ag) add(paste0(age_lab[[a]], " (both sexes)"), which(it$age == a))
    }
    if (length(gp) > 1) for (g in gp) add(g, which(it$grp == g))
    if (length(sx) > 1 && (length(ag) > 1 || length(gp) > 1))
      for (r in seq_len(nrow(it)))
        if (is.na(it$grp[r]) || sum(it$grp == it$grp[r], na.rm = TRUE) > 1)
          add(it$detail[r], r, kind = "item")
    V
  }
  areas <- unique(del_cat$area)
  del_js <- list(
    areas = lapply(areas, function(a) {
      it <- del_cat[del_cat$area == a, ]
      list(label = a, stock = isTRUE(any(it$stock)), views = mk_views(it))
    }),
    v = del_v, nat = del_nat)
  em <- as.integer(format(end_date, "%m"))
  fy_n <- min(n_months, ((em - fy_start_month) %% 12) + 1)
  cat("\nService delivery loaded:", length(areas), "programme areas,", nrow(del_cat), "variables.\n")
}

# save the KHIS analytics answers for next time (used only if KHIS analytics is down)
if (!used_cache) try(saveRDS(as.list(.an_cache), an_cache_file), silent = TRUE)
data_note <- if (used_cache) paste0("KHIS analytics unavailable: data saved on ",
                                    format(file.mtime(an_cache_file), "%d %b %Y")) else ""
if (used_cache) message("\n  ! KHIS analytics is down: the map uses the KHIS data saved on ",
                        format(file.mtime(an_cache_file), "%d %b %Y %H:%M"), ". Run again later for fresh data.")

# ---- 5c. VL AND EID (from the NASCOP VL and EID lab scripts) -------------------
lab_js <- NULL; lab_wide <- NULL
if (add_lab) {
  find_newest <- function(pattern) {
    roots <- unique(lab_search[dir.exists(lab_search)])
    f <- unlist(lapply(roots, function(r) list.files(r, pattern = pattern, recursive = TRUE,
                                                     full.names = TRUE, ignore.case = TRUE)))
    if (!length(f)) "" else f[which.max(file.mtime(f))]
  }
  # --- facility -> lab pairs from the VL / EID line lists (for road distances) ----
  nn <- function(x) gsub("[^a-z0-9]", "", tolower(x))
  pick_col <- function(nm, force, pats) {
    if (nzchar(force)) { h <- nm[nn(nm) == nn(force)]; if (length(h)) return(h[1]) }
    for (p in pats) { h <- nm[grepl(p, nm, ignore.case = TRUE, perl = TRUE)]; if (length(h)) return(h[1]) }
    NA_character_
  }
  pat_code <- c("^mfl.?code$", "^facility.?mfl.?code$", "^mfl.?no", "^mfl$", "^facility.?code$", "^site.?code$", "^facility.?mfl", "mfl", "facility.?code")
  pat_name <- c("^facility$", "^facility.?name$", "^health.?facility$", "^site.?name$", "^site$", "facility.?name",
                "^facility(?!.*(code|id|type|level|own|mfl))")
  pat_lab  <- c("lab.?tested.?in", "^lab$", "^lab.?name$", "^testing.?lab$", "^testing.?lab.?name$", "^lab.?desc", "testing.?lab(?!.*(no|num|id$|date))",
                "^lab(?!.*(no$|num|_id$|date|code|result|ref|serial|batch|order))", "lab.?name")
  pairs_from_df <- function(df, test) {
    nm <- names(df)
    cc <- pick_col(nm, col_facility_code, pat_code); cn <- pick_col(nm, col_facility_name, pat_name)
    cl <- pick_col(nm, col_lab, pat_lab)
    if (is.na(cl) || (is.na(cc) && is.na(cn))) return(NULL)
    d <- tibble(fac_code = if (is.na(cc)) NA_character_ else trimws(as.character(df[[cc]])),
                fac_name = if (is.na(cn)) NA_character_ else trimws(as.character(df[[cn]])),
                lab = trimws(as.character(df[[cl]])))
    d <- count(filter(d, !is.na(lab), lab != ""), fac_code, fac_name, lab, name = "samples")
    if (!nrow(d)) return(NULL)
    attr(d, "cols") <- paste0("facility code = ", cc, ", facility = ", cn, ", lab = ", cl)
    mutate(d, test = test, .before = 1)
  }
  read_any <- function(f) {
    if (grepl("\\.rds$", f, ignore.case = TRUE)) readRDS(f)
    else if (grepl("\\.xlsx?$", f, ignore.case = TRUE)) as.data.frame(readxl::read_excel(f, guess_max = 5000))
    else read.csv(f, stringsAsFactors = FALSE, check.names = FALSE)
  }
  pat_id <- "^(sample|specimen|lab).?(id|no|number|code)$|^barcode$|^patient.?(id|ccc)|^ccc|^hei.?(id|no|number)"
  has_lab_col <- function(nm) any(nn(nm) == nn(col_lab))
  # header row of a csv / Excel sheet (looks in the first 10 rows for the lab column)
  find_tables <- function(f) {
    out <- list()
    if (grepl("\\.csv$", f, ignore.case = TRUE)) {
      h <- tryCatch(read.csv(f, nrows = 10, header = FALSE, stringsAsFactors = FALSE, check.names = FALSE),
                    error = function(e) NULL)
      if (!is.null(h)) for (r in seq_len(nrow(h))) if (has_lab_col(unlist(h[r, ]))) {
        out[[1]] <- list(file = f, sheet = NA, skip = r - 1); break }
    } else {
      sh <- tryCatch(readxl::excel_sheets(f), error = function(e) character(0))
      for (s0 in sh) {
        h <- tryCatch(suppressMessages(readxl::read_excel(f, sheet = s0, n_max = 10, col_names = FALSE)), error = function(e) NULL)
        if (!is.null(h)) for (r in seq_len(nrow(h))) if (has_lab_col(unlist(h[r, ]))) {
          out[[length(out) + 1]] <- list(file = f, sheet = s0, skip = r - 1); break }
      }
    }
    out
  }
  read_table <- function(t) {
    if (is.na(t$sheet)) read.csv(t$file, skip = t$skip, stringsAsFactors = FALSE, check.names = FALSE, colClasses = "character")
    else as.data.frame(suppressMessages(readxl::read_excel(t$file, sheet = t$sheet, skip = t$skip, col_types = "text")))
  }
  scan_lab_files <- function(dirs, test) {
    dirs <- unique(path.expand(dirs[!is.na(dirs) & nzchar(dirs)])); dirs <- dirs[dir.exists(dirs)]
    if (!length(dirs)) return(NULL)
    fs <- unique(unlist(lapply(dirs, function(d) list.files(d, "\\.(csv|xlsx|xls)$", recursive = TRUE,
                                                            full.names = TRUE, ignore.case = TRUE))))
    fs <- fs[!grepl("^~\\$|indicators|_located|cache|khis_facilities|lab_sites|KHIS_HIV_Map", basename(fs), ignore.case = TRUE)]
    is_eid <- grepl("eid|hei|pcr|infant", fs, ignore.case = TRUE)
    fs <- if (test == "EID") fs[is_eid] else fs[!is_eid]
    fs <- head(fs[order(file.mtime(fs), decreasing = TRUE)], 60)
    tabs <- unlist(lapply(fs, find_tables), recursive = FALSE)
    if (!length(tabs)) return(NULL)
    parts <- lapply(tabs, function(t) {
      df <- tryCatch(read_table(t), error = function(e) NULL); if (is.null(df) || !nrow(df)) return(NULL)
      nm <- names(df)
      cc <- pick_col(nm, col_facility_code, pat_code); cn <- pick_col(nm, col_facility_name, pat_name)
      cl <- pick_col(nm, col_lab, pat_lab); ci <- nm[grepl(pat_id, nm, ignore.case = TRUE)][1]
      if (is.na(cl) || (is.na(cc) && is.na(cn))) return(NULL)
      message("    ", basename(t$file), if (!is.na(t$sheet)) paste0(" [", t$sheet, "]"), ": ", nrow(df), " rows")
      tibble(fac_code = if (is.na(cc)) NA_character_ else trimws(df[[cc]]),
             fac_name = if (is.na(cn)) NA_character_ else trimws(df[[cn]]),
             lab = trimws(df[[cl]]), sid = if (is.na(ci)) NA_character_ else trimws(df[[ci]]))
    })
    d <- bind_rows(parts); if (!nrow(d)) return(NULL)
    if (any(!is.na(d$sid))) d <- bind_rows(distinct(filter(d, !is.na(sid)), sid, lab, .keep_all = TRUE), filter(d, is.na(sid)))
    d <- count(filter(d, !is.na(lab), lab != ""), fac_code, fac_name, lab, name = "samples")
    attr(d, "cols") <- paste0("lab = ", col_lab); mutate(d, test = test, .before = 1)
  }
  grab_pairs <- function(env, test, file = "", dirs = character(0)) {
    if (nzchar(file) && file.exists(file)) {
      p <- tryCatch(pairs_from_df(read_any(file), test), error = function(e) NULL)
      if (!is.null(p)) { message("  ", test, " facility-lab pairs from ", file, " (", attr(p, "cols"), ")"); return(p) }
    }
    best <- NULL; best_sc <- 0; best_nm <- ""
    if (!is.null(env)) for (o in ls(env, all.names = TRUE)) {
      x <- get(o, envir = env)
      if (!is.data.frame(x) || !nrow(x)) next
      sc <- nrow(x) + if (has_lab_col(names(x))) 1e12 else 0        # prefer tables with "Lab Tested In"
      if (sc <= best_sc) next
      p <- tryCatch(pairs_from_df(x, test), error = function(e) NULL)
      if (!is.null(p)) { best <- p; best_sc <- sc; best_nm <- o }
    }
    if (!is.null(best) && best_sc >= 1e12) {
      message("  ", test, " facility-lab pairs from `", best_nm, "` in the ", test, " script (", attr(best, "cols"), ")")
      return(best)
    }
    # not in the script's workspace: read the line-list files that have the "Lab Tested In" column
    message("  ", test, ": looking for line lists with the column '", col_lab, "' in ", paste(unique(dirs), collapse = " | "))
    p <- tryCatch(scan_lab_files(dirs, test), error = function(e) { message("  ! ", conditionMessage(e)); NULL })
    if (!is.null(p)) { message("  ", test, " facility-lab pairs from the line-list files (", nrow(p), " facility-lab pairs)"); return(p) }
    if (!is.null(best)) { message("  ", test, " facility-lab pairs from `", best_nm, "` (", attr(best, "cols"), ")"); return(best) }
    message("  ! ", test, ": no data with a '", col_lab, "' column found: set ", tolower(test),
            "_linelist_file in the settings (the VL/EID line list).")
    NULL
  }
  vl_dirs  <- grep("cquin|viral|vl", lab_search, value = TRUE, ignore.case = TRUE)
  eid_dirs <- grep("eid", lab_search, value = TRUE, ignore.case = TRUE)
  vl_pairs <- NULL; eid_pairs <- NULL
  # --- run the VL and EID analyses now (each in its own workspace) -----------
  if (run_lab_scripts) {
    if (!nzchar(vl_ta_script)) vl_ta_script <- find_newest("^county_ta_workbook.*\\.R$")
    if (!nzchar(eid_script))   eid_script   <- find_newest("^eid_county_decks.*\\.R$")
    if (nzchar(vl_ta_script) && file.exists(vl_ta_script)) {
      message("Running VL analysis: ", vl_ta_script, " ...")
      ev <- new.env()
      ok <- tryCatch({ source(vl_ta_script, local = ev, encoding = "UTF-8"); TRUE },
                     error = function(e) { message("  ! VL analysis failed: ", conditionMessage(e)); FALSE })
      if (ok && all(c("IND", "grp_levels", "period_lab", "data_dir") %in% ls(ev, all.names = TRUE))) {
        vl_rows <- lapply(names(ev$IND), function(id) {
          d <- ev$IND[[id]]
          if (is.null(d) || is.null(d$value) || length(d$value) != length(ev$grp_levels)) return(NULL)
          data.frame(County = ifelse(ev$grp_levels == "Kenya", "National", ev$grp_levels), Indicator = id,
                     Value = suppressWarnings(as.numeric(d$value)),
                     Status = if (is.null(d$status)) NA_character_ else as.character(d$status),
                     Period = ev$period_lab, stringsAsFactors = FALSE) })
        vl_file <- file.path(ev$data_dir, "vl_county_indicators.csv")
        write.csv(do.call(rbind, Filter(Negate(is.null), vl_rows)), vl_file, row.names = FALSE)
        message("  VL county indicators written: ", vl_file)
      } else if (ok) message("  ! VL analysis ran but did not create IND / grp_levels / period_lab / data_dir.")
      if (ok && calc_distance) vl_pairs <- grab_pairs(ev, "VL", vl_linelist_file, c(ev$data_dir, vl_dirs))
      rm(ev); invisible(gc())
    } else message("VL analysis script not found (county_ta_workbook_baseR*.R) \u2014 using the last vl_county_indicators.csv if any.")
    if (nzchar(eid_script) && file.exists(eid_script)) {
      message("Running EID analysis: ", eid_script, " (indicators only, no decks) ...")
      el <- readLines(eid_script, warn = FALSE, encoding = "UTF-8")
      stop_at <- c(grep("Write one \\.pptx", el), grep("^# 8\\. SLIDES", el))
      if (length(stop_at)) el <- el[seq_len(min(stop_at) - 1)]
      ee <- new.env()
      ok <- tryCatch({ eval(parse(text = el, encoding = "UTF-8"), envir = ee); TRUE },
                     error = function(e) { message("  ! EID analysis failed: ", conditionMessage(e)); FALSE })
      if (ok && exists("out_dir", envir = ee, inherits = FALSE)) {
        eid_file <- file.path(ee$out_dir, "eid_county_indicators.csv")
        if (!nzchar(eid_period) && exists("per_lab", envir = ee, inherits = FALSE)) eid_period <- ee$per_lab
        message("  EID county indicators: ", eid_file)
      }
      if (ok && calc_distance) eid_pairs <- grab_pairs(ee, "EID", eid_linelist_file, c(ee$data_dir, eid_dirs))
      rm(ee); invisible(gc())
    } else message("EID script not found (eid_county_decks_baseR*.R) \u2014 using the last eid_county_indicators.csv if any.")
  }
  if (calc_distance && is.null(vl_pairs))  vl_pairs  <- grab_pairs(NULL, "VL",  vl_linelist_file, vl_dirs)
  if (calc_distance && is.null(eid_pairs)) eid_pairs <- grab_pairs(NULL, "EID", eid_linelist_file, eid_dirs)
  if (!nzchar(vl_file) || !file.exists(vl_file))  vl_file  <- find_newest("^vl_county_indicators.*\\.csv$")
  if (!nzchar(eid_file) || !file.exists(eid_file)) eid_file <- find_newest("^eid_county_indicators.*\\.csv$")
  shp_key <- nkey(shp$ou_name)
  rag <- function(v, r, higher = TRUE)
    ifelse(is.na(v), NA_character_, if (higher) ifelse(v >= r[1], "Green", ifelse(v >= r[2], "Amber", "Red"))
                                    else ifelse(v <= r[1], "Green", ifelse(v <= r[2], "Amber", "Red")))
  lab_item <- function(label, unit, hi, cty, val, stat = NULL) {
    k <- nkey(cty); i <- match(shp_key, k)
    natv <- val[k %in% c("national", "kenya")][1]
    if (!is.null(stat)) { stat[!stat %in% c("Green", "Amber", "Red")] <- NA; if (all(is.na(stat[i]))) stat <- NULL }
    list(label = label, unit = unit, hi = hi, values = nv(val[i]),
         status = if (is.null(stat)) NULL else unname(stat[i]), national = nv(natv))
  }
  groups <- list(); wide_cols <- list()

  # --- Viral load -------------------------------------------------------------
  if (nzchar(vl_file) && file.exists(vl_file)) {
    vl <- read.csv(vl_file, stringsAsFactors = FALSE, check.names = FALSE)
    vl_cat <- tribble(
      ~id,           ~label,                                      ~unit, ~hi,
      "vl_cov",      "VL coverage",                               "%",   TRUE,
      "vl_cov_lt15", "VL coverage, children <15",                 "%",   TRUE,
      "vl_cov_15p",  "VL coverage, 15+",                          "%",   TRUE,
      "supp",        "Suppressed (<200 copies/mL)",               "%",   TRUE,
      "supp_lt15",   "Suppressed <200, children <15",             "%",   TRUE,
      "supp_15p",    "Suppressed <200, 15+",                      "%",   TRUE,
      "supp_pmtct",  "Suppressed <200, PBFW",                     "%",   TRUE,
      "hvl_fu",      "High VL (\u2265200) with a repeat VL",           "%",   TRUE,
      "hvl_resupp",  "Re-suppressed at the repeat VL",            "%",   TRUE,
      "tat_med",     "Median turnaround (collection to result)",  "d",   FALSE,
      "tat_within",  "Results within 14 days",                    "%",   TRUE,
      "rejection",   "Samples rejected or failed",                "%",   FALSE,
      "on_art",      "On ART",                                    "n",   TRUE,
      "eligible",    "VL-eligible clients",                       "n",   TRUE,
      "clients",     "Clients with a valid VL",                   "n",   TRUE,
      "hvl",         "Clients with high VL (\u2265200)",               "n",   FALSE,
      "samples",     "VL samples collected",                      "n",   TRUE)
    vl_cat <- filter(vl_cat, id %in% vl$Indicator)
    items <- lapply(seq_len(nrow(vl_cat)), function(r) {
      d <- vl[vl$Indicator == vl_cat$id[r], ]
      lab_item(vl_cat$label[r], vl_cat$unit[r], vl_cat$hi[r], d$County, d$Value,
               if (vl_cat$unit[r] == "n" || !"Status" %in% names(d)) NULL else d$Status)
    })
    for (r in seq_len(nrow(vl_cat))) wide_cols[[paste0("VL: ", vl_cat$label[r])]] <- items[[r]]$values
    vl_per <- if ("Period" %in% names(vl)) vl$Period[1] else ""
    groups[[length(groups) + 1]] <- list(label = "Viral load", svc = "vl", period = vl_per, items = items,
      source = "NASCOP VL lab database; KHIS MOH 731",
      note = "Suppressed = VL <200 copies/mL (National ART guidelines 2025); latest valid result per client.")
    cat("VL indicators loaded from", vl_file, "(", nrow(vl_cat), "indicators )\n")
  } else message("VL: no vl_county_indicators.csv found \u2014 run export_vl_for_map.R after the VL deck script.")

  # --- Early infant diagnosis -------------------------------------------------
  if (nzchar(eid_file) && file.exists(eid_file)) {
    ed <- read.csv(eid_file, stringsAsFactors = FALSE, check.names = FALSE)
    num <- function(col) if (col %in% names(ed)) suppressWarnings(as.numeric(ed[[col]])) else rep(NA_real_, nrow(ed))
    rule <- list(cov = c(95, 80), timely = c(85, 70), fu = c(85, 70), pos = c(1, 2), tat = c(14, 21), chg = c(0, -15))
    need <- num("PMTCT need (period)"); pcr1 <- num("HEI with 1st PCR")
    e_items <- list(
      lab_item("1st PCR coverage of PMTCT need", "%", TRUE,  ed$County, num("Coverage of need %"),
               rag(num("Coverage of need %"), rule$cov)),
      lab_item("1st PCR by 2 months (timely)",   "%", TRUE,  ed$County, num("Timely 1st PCR %"),
               rag(num("Timely 1st PCR %"), rule$timely)),
      lab_item("6-month follow-up PCR",          "%", TRUE,  ed$County, num("6-month follow-up %"),
               rag(num("6-month follow-up %"), rule$fu)),
      lab_item("1st PCR positivity",             "%", FALSE, ed$County, num("Positivity %"),
               rag(num("Positivity %"), rule$pos, FALSE)),
      lab_item("Median days collection to test", "d", FALSE, ed$County, num("Median collect-to-test days"),
               rag(num("Median collect-to-test days"), rule$tat, FALSE)),
      lab_item("Samples tested within 14 days",  "%", TRUE,  ed$County, num("Within 14 days %")),
      lab_item("Change in HEI tested vs last year", "%", TRUE, ed$County, num("Change %"),
               rag(num("Change %"), rule$chg)),
      lab_item("HEI with a 1st PCR",             "n", TRUE,  ed$County, pcr1),
      lab_item("PMTCT need (period)",            "n", TRUE,  ed$County, need),
      lab_item("HEI without a 1st PCR (gap)",    "n", FALSE, ed$County, pmax(need - pcr1, 0)),
      lab_item("Rejected or redo samples",       "n", FALSE, ed$County, num("Rejected/redo")))
    for (it in e_items) wide_cols[[paste0("EID: ", it$label)]] <- it$values
    ep <- if (nzchar(eid_period)) eid_period else {
      x <- sub("^EID_Decks_", "", basename(dirname(eid_file)))
      x <- gsub("([A-Za-z])-([A-Za-z])", "\\1 - \\2", x); gsub("([A-Za-z])([0-9]{4})", "\\1 \\2", x) }
    groups[[length(groups) + 1]] <- list(label = "Early infant diagnosis (EID)", svc = "eid", period = ep, items = e_items,
      source = "NASCOP EID lab database; NSDCC estimates",
      note = "Coverage = HEI with a 1st PCR \u00F7 PMTCT need; each infant counted once.")
    cat("EID indicators loaded from", eid_file, "\n")
  } else message("EID: no eid_county_indicators.csv found \u2014 run eid_county_decks_baseR.R first.")

  if (length(groups)) {
    lab_js <- list(groups = groups)
    lab_wide <- as_tibble(c(list(County = shp$ou_name), wide_cols), .name_repair = "minimal")
  }
}

# ---- 5d. VL / EID TESTING SITES (conventional labs and POC) -------------------
# KHIS health facilities with coordinates (cached for 30 days)
get_fac <- function() {
  fac <- NULL
  if (file.exists(khis_fac_cache) && difftime(Sys.time(), file.mtime(khis_fac_cache), units = "days") < 30)
    fac <- read.csv(khis_fac_cache, stringsAsFactors = FALSE, colClasses = c(code = "character"))
  if (is.null(fac) || !nrow(fac)) {
    r <- tryCatch(dhis_get("organisationUnits", list(level = facility_level, fields = "id,name,code,geometry",
                                                     paging = "false"), simplify = FALSE)$organisationUnits,
                  error = function(e) { message("  ! could not read facilities from KHIS: ", conditionMessage(e)); list() })
    r <- Filter(function(o) !is.null(o$geometry) && identical(o$geometry$type, "Point"), r)
    fac <- data.frame(id = vapply(r, function(o) o$id, ""), name = vapply(r, function(o) o$name %||% "", ""),
                      code = vapply(r, function(o) as.character(o$code %||% NA), ""),
                      lon = vapply(r, function(o) as.numeric(unlist(o$geometry$coordinates)[1]), 0),
                      lat = vapply(r, function(o) as.numeric(unlist(o$geometry$coordinates)[2]), 0),
                      stringsAsFactors = FALSE)
    fac <- fac[fac$lat > -5.5 & fac$lat < 5.5 & fac$lon > 33 & fac$lon < 42.5, ]   # inside Kenya
    if (nrow(fac)) write.csv(fac, khis_fac_cache, row.names = FALSE)
  }
  fac
}
sites_js <- NULL; sites_out <- NULL
if (add_lab && show_lab_sites) {
  if (!file.exists(lab_sites_file)) {
    default_sites <- tribble(
      ~site,                                ~type,          ~services, ~county,     ~mfl_code, ~khis_search,                    ~lat, ~lon,
      "AMPATH Care Lab, Eldoret",           "Conventional", "VL;EID",  "Uasin Gishu", NA,     "Moi Teaching",                  NA,   NA,
      "BOMU LAB",                           "Conventional", "VL;EID",  "Mombasa",   NA,        "Bomu",                          NA,   NA,
      "BUSIA CRH LAB",                      "Conventional", "VL;EID",  "Busia",     NA,        "Busia County Referral",         NA,   NA,
      "Coast PGH Lab",                      "Conventional", "VL;EID",  "Mombasa",   NA,        "Coast General",                 NA,   NA,
      "Edarp Nairobi",                      "Conventional", "VL;EID",  "Nairobi",   NA,        "Edarp",                         NA,   NA,
      "KEMRI CDC HIV/R Lab, Kisumu",        "Conventional", "VL;EID",  "Kisumu",    NA,        "KEMRI",                         NA,   NA,
      "KEMRI,Alupe HIV Lab",                "Conventional", "VL;EID",  "Busia",     NA,        "Alupe",                         NA,   NA,
      "KEMRI,Nairobi HIV Lab",              "Conventional", "VL;EID",  "Nairobi",   NA,        "KEMRI",                         NA,   NA,
      "KEMRI/Walter Reed CRC Lab, Kericho", "Conventional", "VL;EID",  "Kericho",   NA,        "Kericho County Referral",       NA,   NA,
      "KNH Nairobi",                        "Conventional", "VL;EID",  "Nairobi",   NA,        "Kenyatta National Hospital",    NA,   NA,
      "KISUMU CRH LAB",                     "Conventional", "VL;EID",  "Kisumu",    NA,        "Kisumu County Referral",        NA,   NA,
      "KU Teaching and Referral Hospital",  "Conventional", "VL;EID",  "Kiambu",    NA,        "Kenyatta University",           NA,   NA,
      "MIGORI COUNTY REFERRAL HOSPITAL LAB","Conventional", "VL;EID",  "Migori",    NA,        "Migori County Referral",        NA,   NA,
      "NHRL Nairobi",                       "Conventional", "VL;EID",  "Nairobi",   NA,        "National Public Health",        NA,   NA,
      "Nyumbani Diagnostic Lab",            "Conventional", "VL;EID",  "Nairobi",   NA,        "Nyumbani",                      NA,   NA)
    write.csv(default_sites, lab_sites_file, row.names = FALSE, na = "")
    message("Created ", normalizePath(lab_sites_file), " with the 15 conventional labs \u2014 add POC sites to it.")
  }
  sites <- read.csv(lab_sites_file, stringsAsFactors = FALSE, na.strings = c("", "NA"), check.names = FALSE)
  for (cc in c("site", "type", "services", "county", "mfl_code", "khis_search", "lat", "lon"))
    if (!cc %in% names(sites)) sites[[cc]] <- NA
  sites$lat <- suppressWarnings(as.numeric(sites$lat)); sites$lon <- suppressWarnings(as.numeric(sites$lon))
  # --- labs found in the VL / EID data: link to the conventional labs, every other lab = POC site ---
  lab_alias <- c(   # checked in this order
    "KEMRI CDC HIV/R Lab, Kisumu" = "cdc|kisian|hiv.?/?r\\b",
    "KEMRI,Alupe HIV Lab"         = "alupe",
    "KEMRI/Walter Reed CRC Lab, Kericho" = "walter|wrp|kericho",
    "AMPATH Care Lab, Eldoret"    = "ampath|moi.?teach|mtrh|eldoret",
    "Coast PGH Lab"               = "coast|cpgh|\\bpgh",
    "BOMU LAB"                    = "bomu",
    "BUSIA CRH LAB"               = "busia",
    "Edarp Nairobi"               = "edarp",
    "KNH Nairobi"                 = "\\bknh\\b|kenyatta.?national",
    "KISUMU CRH LAB"              = "kisumu.?(crh|county)|jootrh|russia",
    "KU Teaching and Referral Hospital" = "kenyatta.?univ|kutrh|^ku\\b",
    "MIGORI COUNTY REFERRAL HOSPITAL LAB" = "migori",
    "NHRL Nairobi"                = "nhrl|national.?(hiv|public)",
    "Nyumbani Diagnostic Lab"     = "nyumbani",
    "KEMRI,Nairobi HIV Lab"       = "kemri")
  onsite_pat <- "^(poc|point.?of.?care|on.?site|gene.?xpert|m.?pima|pima|facility)$"
  k2 <- function(x) gsub("[^a-z0-9]", "", tolower(x))      # exact name key (keeps numbers)
  lab_to_site <- function(x) {
    x <- as.character(x)
    if (length(lab_code_map) && x %in% names(lab_code_map)) x <- unname(lab_code_map[x])
    k <- match(nkey(x), nkey(sites$site)); if (!is.na(k)) return(sites$site[k])
    for (s in names(lab_alias)) if (grepl(lab_alias[[s]], x, ignore.case = TRUE, perl = TRUE)) return(s)
    if (grepl(onsite_pat, trimws(x), ignore.case = TRUE)) return("(tested at the facility)")
    x                                   # a POC site named in the data
  }
  for (cc in c("site", "type", "services", "county", "mfl_code", "khis_search")) sites[[cc]] <- as.character(sites[[cc]])
  all_pairs <- if (exists("vl_pairs")) bind_rows(vl_pairs, eid_pairs) else tibble()
  if (nrow(all_pairs)) {
    labs_num <- unique(all_pairs$lab[grepl("^[0-9]+$", all_pairs$lab)])
    if (length(labs_num) && !all(labs_num %in% names(lab_code_map))) {
      message("  ! The lab column holds numbers: fill lab_code_map in the settings, e.g. lab_code_map <- c(",
              paste0('"', head(sort(labs_num), 6), '" = "..."', collapse = ", "), ")")
      print(as.data.frame(count(filter(all_pairs, lab %in% labs_num), test, lab, wt = samples, name = "samples")))
    }
    all_pairs$site <- vapply(all_pairs$lab, lab_to_site, "", USE.NAMES = FALSE)
    new_labs <- all_pairs |> filter(site != "(tested at the facility)", !site %in% sites$site,
                                    !grepl("^[0-9]+$", site)) |>
      group_by(site) |>
      summarise(services = paste(sort(unique(toupper(test))), collapse = ";"),
                .groups = "drop")
    # a POC lab that is itself a facility in the data: take its MFL code from the data
    new_labs$mfl_code <- all_pairs$fac_code[match(k2(new_labs$site), k2(all_pairs$fac_name))]
    if (nrow(new_labs)) {
      sites <- bind_rows(sites, tibble(site = new_labs$site, type = "POC", services = new_labs$services, county = NA,
                                       mfl_code = new_labs$mfl_code, khis_search = new_labs$site, lat = NA_real_, lon = NA_real_))
      message("  ", nrow(new_labs), " more testing site(s) found in the VL/EID data (shown as POC).")
    }
    lab_tab <- all_pairs |> group_by(lab, site) |> summarise(tests = paste(sort(unique(test)), collapse = ";"),
                                                             samples = sum(samples), .groups = "drop") |> arrange(desc(samples))
    cat("\nLAB TESTED IN (from the VL/EID data):\n")
    cat(sprintf("  %-40s %-8s %8s  -> %s\n", substr(lab_tab$lab, 1, 40), lab_tab$tests, format(lab_tab$samples, big.mark = ","),
                ifelse(lab_tab$site == "(tested at the facility)", "POC at the facility itself (0 km)",
                       ifelse(nkey(lab_tab$site) %in% nkey(conventional_labs), paste("Conventional:", lab_tab$site), "POC site"))), sep = "")
    # services offered = what the file says + what the data show
    for (t in c("VL", "EID")) {
      has <- unique(all_pairs$site[toupper(all_pairs$test) == t])
      add <- sites$site %in% has & !grepl(t, coalesce(sites$services, ""), ignore.case = TRUE)
      sites$services[add] <- ifelse(is.na(sites$services[add]), t, paste0(sites$services[add], ";", t))
    }
  }
  # Rule (NASCOP): only the 15 labs in conventional_labs are conventional; every other site is POC
  sites$type <- ifelse(nkey(sites$site) %in% nkey(conventional_labs), "Conventional", "POC")
  sites$khis_facility <- NA_character_; sites$located_by <- ifelse(!is.na(sites$lat) & !is.na(sites$lon), "lat/lon in file", NA)
  ou_fields <- "id,name,code,geometry,ancestors[name,level]"
  pick_point <- function(ous, cty) {
    ous <- Filter(function(o) !is.null(o$geometry) && identical(o$geometry$type, "Point"), ous)
    if (!length(ous)) return(NULL)
    if (!is.na(cty)) {
      inc <- vapply(ous, function(o) any(vapply(o$ancestors %||% list(), function(a) nkey(a$name) == nkey(cty), logical(1))), logical(1))
      if (any(inc)) ous <- ous[inc]
    }
    ous[[1]]
  }
  fac <- get_fac()
  k2 <- function(x) gsub("[^a-z0-9]", "", tolower(x))
  fk  <- k2(fac$name); fk_once <- !(duplicated(fk) | duplicated(fk, fromLast = TRUE))
  strip <- function(x) k2(gsub("\\b(lab|laboratory|poc|poct|hiv|vl|eid|testing|site|centre|center)\\b", "", x, ignore.case = TRUE))
  for (i in which(is.na(sites$lat) | is.na(sites$lon))) {      # 1) KHIS facility list: MFL code, then exact name
    j <- if (!is.na(sites$mfl_code[i])) match(trimws(sites$mfl_code[i]), fac$code) else NA
    how <- "KHIS (MFL code)"
    if (is.na(j)) { j <- which(fk == k2(sites$site[i]) & fk_once)[1]; how <- "KHIS (same name)" }
    if (is.na(j) && sites$type[i] == "POC") { j <- which(strip(fac$name) == strip(sites$site[i]) & fk_once)[1]; how <- "KHIS (name match: check!)" }
    if (!is.na(j)) { sites$lon[i] <- fac$lon[j]; sites$lat[i] <- fac$lat[j]; sites$khis_facility[i] <- fac$name[j]
                     sites$mfl_code[i] <- coalesce(sites$mfl_code[i], fac$code[j]); sites$located_by[i] <- how }
  }
  for (i in which(is.na(sites$lat) | is.na(sites$lon))) {      # 2) KHIS search
    hit <- NULL; how <- NA
    if (!is.na(sites$mfl_code[i])) {
      r <- tryCatch(dhis_get("organisationUnits", list(filter = paste0("code:eq:", trimws(sites$mfl_code[i])),
                                                       fields = ou_fields, paging = "false"), simplify = FALSE)$organisationUnits,
                    error = function(e) NULL)
      hit <- pick_point(r, sites$county[i]); if (!is.null(hit)) how <- "KHIS (MFL code)"
    }
    if (is.null(hit) && !is.na(sites$khis_search[i])) {
      r <- tryCatch(dhis_get("organisationUnits", list(filter = c(paste0("name:ilike:", sites$khis_search[i]), "level:ge:4"),
                                                       fields = ou_fields, paging = "false"), simplify = FALSE)$organisationUnits,
                    error = function(e) NULL)
      hit <- pick_point(r, sites$county[i]); if (!is.null(hit)) how <- "KHIS (name search: check!)"
    }
    if (!is.null(hit)) {
      xy <- unlist(hit$geometry$coordinates)
      sites$lon[i] <- as.numeric(xy[1]); sites$lat[i] <- as.numeric(xy[2])
      sites$khis_facility[i] <- hit$name; sites$located_by[i] <- how
      if (is.na(sites$county[i])) {
        a2 <- Filter(function(a) identical(as.integer(a$level), 2L), hit$ancestors %||% list())
        if (length(a2)) sites$county[i] <- sub("\\s*County$", "", a2[[1]]$name)
      }
    }
  }
  cat("\nTESTING SITES (", sum(sites$type == "Conventional"), "conventional,", sum(sites$type == "POC"), "POC ):\n")
  cat(sprintf("  %-38s %-12s %-8s -> %s\n", substr(sites$site, 1, 38), sites$type, sites$services,
              ifelse(is.na(sites$lat), "NOT LOCATED (add mfl_code or lat/lon in lab_sites.csv)",
                     paste0(coalesce(sites$khis_facility, "lat/lon in file"), "  [", sites$located_by, "]"))), sep = "")
  sites_out <- sites
  write.csv(sites, sub("\\.csv$", "_located.csv", lab_sites_file), row.names = FALSE, na = "")
  ok_s <- which(!is.na(sites$lat) & !is.na(sites$lon))
  if (length(ok_s)) sites_js <- lapply(ok_s, function(i) list(
    name = sites$site[i], type = sites$type[i],
    vl  = grepl("VL", sites$services[i] %||% "VL;EID", ignore.case = TRUE) || is.na(sites$services[i]),
    eid = grepl("EID", sites$services[i] %||% "VL;EID", ignore.case = TRUE) || is.na(sites$services[i]),
    county = sites$county[i] %||% "", facility = sites$khis_facility[i] %||% "",
    lat = sites$lat[i], lon = sites$lon[i]))
}

# ---- 5e. ROAD DISTANCE: HEALTH FACILITY -> TESTING LAB (VL and EID) -----------------
dist_pairs <- NULL; dist_summary <- NULL; main <- NULL
# county of each facility = the map shape it falls in
inside <- function(lon, lat) {
  o <- suppressMessages(sf::sf_use_s2(FALSE)); on.exit(suppressMessages(sf::sf_use_s2(o)))
  out <- rep(NA_integer_, length(lon)); okp <- which(!is.na(lon) & !is.na(lat))
  if (length(okp)) {
    pts <- st_as_sf(data.frame(lon = lon[okp], lat = lat[okp]), coords = c("lon", "lat"), crs = 4326)
    hit <- suppressMessages(st_intersects(pts, st_transform(shp, 4326)))
    out[okp] <- vapply(hit, function(h) if (length(h)) h[1] else NA_integer_, 1L)
  }
  out
}
if (add_lab && show_lab_sites && calc_distance && exists("all_pairs") && nrow(all_pairs)) {
  message("\nRoad distances from health facilities to testing labs ...")
  fac <- get_fac()
  message("  KHIS facilities with coordinates: ", nrow(fac))
  # b) link every facility in the data to KHIS (MFL code first, then exact name)
  fk <- nkey(fac$name); fk_u <- fk[!duplicated(fk) & !duplicated(fk, fromLast = TRUE)]
  ia <- match(all_pairs$fac_code, fac$code)
  ib <- match(nkey(all_pairs$fac_name), fk); ib[!nkey(all_pairs$fac_name) %in% fk_u] <- NA
  i_f <- ifelse(is.na(ia), ib, ia)
  all_pairs$fac_lon <- fac$lon[i_f]; all_pairs$fac_lat <- fac$lat[i_f]
  all_pairs$fac_khis <- fac$name[i_f]
  all_pairs$fac_linked_by <- ifelse(!is.na(ia), "MFL code", ifelse(!is.na(ib), "name", NA))
  # c) lab coordinates (testing sites located above); on-site POC = the facility itself
  si <- match(all_pairs$site, sites$site)
  all_pairs$lab_type <- ifelse(all_pairs$site == "(tested at the facility)", "POC", sites$type[si])
  all_pairs$lab_lon <- ifelse(all_pairs$site == "(tested at the facility)", all_pairs$fac_lon, sites$lon[si])
  all_pairs$lab_lat <- ifelse(all_pairs$site == "(tested at the facility)", all_pairs$fac_lat, sites$lat[si])
  # d) road distance (OSRM table service), cached
  ck <- function(a, b, c, d) sprintf("%.5f,%.5f>%.5f,%.5f", a, b, c, d)
  cache <- if (file.exists(distance_cache)) read.csv(distance_cache, stringsAsFactors = FALSE) else
    data.frame(key = character(), km = numeric(), minutes = numeric())
  todo <- all_pairs |> filter(!is.na(fac_lon), !is.na(lab_lon)) |>
    mutate(key = ck(fac_lon, fac_lat, lab_lon, lab_lat)) |> filter(!key %in% cache$key) |>
    distinct(key, fac_lon, fac_lat, lab_lon, lab_lat)
  if (nrow(todo)) {
    message("  asking OSRM for ", nrow(todo), " road route(s) (", osrm_server, ") ...")
    groups_ll <- split(todo, paste(todo$lab_lon, todo$lab_lat))
    fails <- 0; done_ok <- 0
    for (g in groups_ll) for (ch in split(g, ceiling(seq_len(nrow(g)) / 80))) {
      if (fails >= 2 && done_ok == 0) break            # OSRM not reachable: stop asking
      pts <- c(sprintf("%.6f,%.6f", ch$lab_lon[1], ch$lab_lat[1]), sprintf("%.6f,%.6f", ch$fac_lon, ch$fac_lat))
      res <- tryCatch({
        request(paste0(osrm_server, "/table/v1/driving/", paste(pts, collapse = ";"))) |>
          req_url_query(sources = paste(seq_len(nrow(ch)), collapse = ";"), destinations = "0",
                        annotations = "distance,duration") |>
          req_retry(max_tries = 2, backoff = function(i) 3) |> req_timeout(60) |>
          req_perform() |> resp_body_json(simplifyVector = FALSE)
      }, error = function(e) NULL)
      if (is.null(res) || !identical(res$code, "Ok")) { fails <- fails + 1; next }
      km  <- vapply(res$distances, function(x) if (is.null(x[[1]])) NA_real_ else x[[1]] / 1000, 0)
      mins <- vapply(res$durations, function(x) if (is.null(x[[1]])) NA_real_ else x[[1]] / 60, 0)
      done_ok <- done_ok + 1
      cache <- rbind(cache, data.frame(key = ch$key, km = km, minutes = mins))
      write.csv(cache, distance_cache, row.names = FALSE)
      Sys.sleep(1)                                     # be polite to the public OSRM server
    }
    if (fails) message("  ! ", if (done_ok == 0) "Could not reach the OSRM road-routing server" else paste(fails, "OSRM request(s) failed"),
                       ": straight-line distance x 1.3 used instead (marked in the Excel; rerun to retry).")
  }
  hav <- function(lo1, la1, lo2, la2) { r <- pi / 180
    2 * 6371 * asin(sqrt(sin((la2 - la1) * r / 2)^2 + cos(la1 * r) * cos(la2 * r) * sin((lo2 - lo1) * r / 2)^2)) }
  all_pairs <- all_pairs |>
    mutate(key = ifelse(is.na(fac_lon) | is.na(lab_lon), NA, ck(fac_lon, fac_lat, lab_lon, lab_lat))) |>
    left_join(cache, by = "key") |>
    mutate(straight_km = hav(fac_lon, fac_lat, lab_lon, lab_lat),
           method = case_when(is.na(straight_km) ~ NA_character_, site == "(tested at the facility)" ~ "on site",
                              !is.na(km) ~ "road (OSRM)", TRUE ~ "straight-line x 1.3"),
           km = case_when(site == "(tested at the facility)" ~ 0, !is.na(km) ~ km, TRUE ~ straight_km * 1.3))
  all_pairs$shape <- inside(all_pairs$fac_lon, all_pairs$fac_lat)
  all_pairs$county <- shp$ou_name[all_pairs$shape]
  dist_pairs <- all_pairs |> select(test, county, fac_code, fac_name, fac_khis, fac_linked_by, lab, site, lab_type,
                                    samples, km, minutes, straight_km, method, shape) |>
    mutate(across(c(km, minutes, straight_km), ~ round(.x, 1))) |> arrange(test, county, fac_name)
  # e) one row per facility and test: the lab that tested most of its samples
  main <- dist_pairs |> filter(!is.na(km)) |> group_by(test, fac_code, fac_name) |>
    slice_max(samples, n = 1, with_ties = FALSE) |> ungroup()
  wmed <- function(x, w) { o <- order(x); x <- x[o]; w <- w[o]; x[which(cumsum(w) >= sum(w) / 2)[1]] }
  st5 <- function(d) summarise(d, Facilities = n(), Samples = sum(samples), `Median km` = median(km),
                               `Mean km` = mean(km), `Min km` = min(km), `Max km` = max(km),
                               `P25 km` = quantile(km, .25, names = FALSE), `P75 km` = quantile(km, .75, names = FALSE),
                               `Median drive (min)` = median(minutes, na.rm = TRUE),
                               `Sample-weighted median km` = wmed(km, samples),
                               `Sample-weighted mean km` = weighted.mean(km, samples),
                               `% facilities > far km` = 100 * mean(km > far_km), .groups = "drop")
  dist_summary <- bind_rows(
    st5(group_by(main, test)) |> mutate(Level = "National", Group = "All labs"),
    st5(group_by(main, test, lab_type)) |> mutate(Level = "Lab type", Group = lab_type),
    st5(group_by(main, test, site)) |> mutate(Level = "Testing lab", Group = site),
    st5(group_by(filter(main, !is.na(county)), test, county)) |> mutate(Level = "County", Group = county)) |>
    select(Test = test, Level, Group, everything(), -any_of(c("lab_type", "site", "county"))) |>
    mutate(across(where(is.double), ~ round(.x, 1)))
  names(dist_summary) <- sub("far km", paste(far_km, "km"), names(dist_summary))
  cat("\nROAD DISTANCE, health facility -> testing lab (facility level, main lab per facility):\n")
  print(as.data.frame(filter(dist_summary, Level %in% c("National", "Lab type"))[, c("Test", "Group", "Facilities",
        "Median km", "Mean km", "Min km", "Max km")]), row.names = FALSE)
  nl <- sum(is.na(all_pairs$fac_lon)); if (nl) message("  ! ", nl, " facility-lab pair(s) not linked to a KHIS facility ",
                                                      "(no MFL code / name match): listed in the Excel sheet.")

}
# county indicators for the map: programme "Testing labs and distance" (lab markers show only here)
if (add_lab && show_lab_sites && exists("sites") && any(!is.na(sites$lat))) {
  if (is.null(main)) main <- tibble(test = character(), site = character(), km = numeric(), samples = numeric(), shape = integer())
  nsh <- nrow(shp)
  per_shape <- function(d, f) vapply(seq_len(nsh), function(j) { x <- d$km[d$shape %in% j]; if (length(x)) f(x) else NA_real_ }, 0)
  site_shape <- inside(sites$lon, sites$lat)
  cnt <- function(type, t) vapply(seq_len(nsh), function(j)
    sum(site_shape %in% j & sites$type == type & grepl(t, coalesce(sites$services, "VL;EID"), ignore.case = TRUE)), 0)
  ditem <- function(label, unit, vals, natv, svc) list(label = label, unit = unit, hi = FALSE, values = nv(vals),
                                                         national = nv(natv), svc = svc)
  d_items <- list(
    list(label = "Conventional labs (VL/EID)", unit = "n", hi = TRUE, values = nv(cnt("Conventional", "VL|EID")),
         national = sum(sites$type == "Conventional" & !is.na(sites$lat))),
    list(label = "POC testing sites (VL/EID)", unit = "n", hi = TRUE, values = nv(cnt("POC", "VL|EID")),
         national = sum(sites$type == "POC" & !is.na(sites$lat))))
  for (t in intersect(c("VL", "EID"), unique(toupper(main$test)))) {
    m <- main[toupper(main$test) == t, ]; s <- tolower(t)
    d_items <- c(d_items, list(
      list(label = paste0(t, ": facilities sending samples"), unit = "n", hi = TRUE,
           values = nv(vapply(seq_len(nsh), function(j) sum(m$shape %in% j), 0)), national = nrow(m), svc = s),
      ditem(paste0(t, ": median road distance to lab"),   "km", per_shape(m, median), median(m$km), s),
      ditem(paste0(t, ": mean road distance to lab"),     "km", per_shape(m, mean),   mean(m$km), s),
      ditem(paste0(t, ": shortest road distance to lab"), "km", per_shape(m, min),    min(m$km), s),
      ditem(paste0(t, ": longest road distance to lab"),  "km", per_shape(m, max),    max(m$km), s),
      ditem(paste0(t, ": facilities > ", far_km, " km from lab"), "%",
            per_shape(m, function(x) 100 * mean(x > far_km)), 100 * mean(m$km > far_km), s)))
  }
  rng <- function(t) { m <- main[toupper(main$test) == t, ]; if (!nrow(m)) "" else
    sprintf("%s: median %.0f km, mean %.0f km, range %.0f to %.0f km (%d facilities)", t, median(m$km), mean(m$km),
            min(m$km), max(m$km), nrow(m)) }
  dgrp <- list(label = "Testing labs and distance", sites = TRUE,
               period = if (exists("vl_per")) vl_per else "",
               items = d_items,
               source = "NASCOP VL & EID lab data; KHIS facility coordinates; roads: OpenStreetMap (OSRM)",
               note = if (nrow(main)) paste0("Road distance from each facility to its 'Lab Tested In' (the lab that tested most of its samples). ",
                             paste(Filter(nzchar, c(rng("VL"), rng("EID"))), collapse = "; "), ".") else
                      paste0("Distances not calculated: no VL/EID data with a '", col_lab, "' column was found."))
  if (is.null(lab_js)) lab_js <- list(groups = list())
  lab_js$groups[[length(lab_js$groups) + 1]] <- dgrp
  dw <- setNames(lapply(d_items, function(it) it$values), paste0("Distance: ", vapply(d_items, function(it)
    paste0(it$label, if (it$unit == "km") " (km)" else ""), "")))
  lab_wide <- if (is.null(lab_wide)) as_tibble(c(list(County = shp$ou_name), dw), .name_repair = "minimal") else
    bind_cols(lab_wide, as_tibble(dw, .name_repair = "minimal"))
  # g) lab tooltips: facilities served and distances
  if (!is.null(sites_js)) for (k in seq_along(sites_js)) {
    for (t in c("VL", "EID")) {
      m <- main[main$site == sites_js[[k]]$name & toupper(main$test) == t, ]
      if (nrow(m)) sites_js[[k]][[paste0(tolower(t), "_txt")]] <- sprintf("%s: %d facilities, %s samples, median %.0f km (range %.0f to %.0f km)",
        t, nrow(m), format(sum(m$samples), big.mark = ","), median(m$km), min(m$km), max(m$km))
    }
  }
}

# ---- 6. INTERACTIVE MAP ------------------------------------------------------
periods  <- c(months, "ALL")
p_labels <- c(mlab(months), all_lab)
area_lab <- ifelse(map_level == 2, "County", "Sub-county")

js_v <- setNames(lapply(services$key, function(s) {
  setNames(lapply(metrics$key, function(m) {
    lapply(periods, function(p) {
      d <- county[county$svc == s & county$pe == p, ]
      nv(d[[m]][match(ou_order, d$ou_uid)])
    })
  }), metrics$key)
}), services$key)

js_nat <- setNames(lapply(services$key, function(s) {
  setNames(lapply(metrics$key, function(m) {
    d <- national[national$svc == s, ]
    nv(d[[m]][match(periods, d$pe)])
  }), metrics$key)
}), services$key)

img_uri <- function(p) {
  if (!file.exists(p)) { warning("Logo not found: ", p, ": banner shown without it."); return("") }
  paste0("data:image/png;base64,", jsonlite::base64_enc(readBin(p, "raw", file.info(p)$size)))
}
js_data <- list(
  logo_l = img_uri(logo_moh), logo_r = img_uri(logo_nascop), links = related_links,
  ous = ou_order, names = shp$ou_name, area = area_lab, title = map_title,
  lat = unname(lab_pts[, "Y"]), lng = unname(lab_pts[, "X"]),
  navy = navy, ramp = navy_ramp, target = rate_target, n_months = n_months,
  services = lapply(seq_len(nrow(services)), function(i)
    list(key = services$key[i], label = services$service[i])),
  metrics  = lapply(seq_len(nrow(metrics)), function(i)
    list(key = metrics$key[i], label = metrics$label[i], type = metrics$type[i])),
  periods  = lapply(seq_along(periods), function(i)
    list(pe = periods[i], label = p_labels[i],
         short = if (periods[i] == "ALL") "All" else format(as.Date(paste0(periods[i], "01"), "%Y%m%d"), "%b"))),
  v = js_v, nat = js_nat, del = del_js, lab = lab_js, sites = sites_js,
  fy_n = if (exists("fy_n")) fy_n else n_months)

# Header card: latest-month national reporting rate per service
rag <- function(x) ifelse(is.na(x), "#BDBDBD", ifelse(x >= 95, "#1a9850", ifelse(x >= 90, "#91cf60",
              ifelse(x >= 80, "#fee08b", ifelse(x >= 50, "#fc8d59", "#d73027")))))
latest <- national |> filter(pe == months[1]) |>
  right_join(select(services, svc = key, service), by = "svc")
header_rows <- paste0(
  "<tr><td style='padding:2px 10px 2px 0'>", latest$service, "</td>",
  "<td style='text-align:right'><span style='display:inline-block;min-width:52px;text-align:center;",
  "padding:1px 6px;border-radius:10px;font-weight:700;background:", rag(latest$rate), ";color:",
  ifelse(!is.na(latest$rate) & (latest$rate < 50 | latest$rate >= 95), "white", "#222"), "'>",
  ifelse(is.na(latest$rate), "\u2013", sprintf("%.1f%%", latest$rate)), "</span></td>",
  "<td style='text-align:right;padding-left:8px;color:#666;font-size:11px'>",
  ifelse(is.na(latest$expected), "",
         paste0(scales::comma(latest$actual, accuracy = 1), "/", scales::comma(latest$expected, accuracy = 1))),
  "</td></tr>", collapse = "")

title_html <- paste0(
  "<div class='kh-card' id='kh-sum' style='max-width:340px'>",
  "<div class='kh-h'>Kenya reporting rate</div>",
  "<div class='kh-sub' style='margin-bottom:6px'>All services \u00B7 ", mlab(months[1]),
  " \u00B7 rate (actual/expected reports)</div>",
  "<table style='font-size:12px;border-collapse:collapse'>", header_rows, "</table>",
  "<div style='font-size:10px;color:#999;margin-top:6px'>Source: KHIS (DHIS2) \u00B7 ",
  if (used_cache) paste0("<b style='color:#C0392B'>", data_note, "</b>") else paste0("extracted ", format(Sys.Date(), "%d %b %Y")),
  " \u00B7 Target ", rate_target, "%</div></div>")

map_css <- "
.kh-card{background:rgba(255,255,255,.97);padding:10px 12px;border-radius:8px;
  box-shadow:0 2px 10px rgba(0,0,0,.18);font:12px 'Segoe UI',Arial,sans-serif;color:#222}
.kh-card label{display:block;font-size:10px;font-weight:700;text-transform:uppercase;
  letter-spacing:.04em;color:#666;margin:8px 0 3px}
.kh-card select{width:100%;padding:5px 6px;border:1px solid #c9d3df;border-radius:5px;
  font:12px 'Segoe UI',Arial;background:#fff;color:#222}
.kh-row{display:flex;gap:4px;align-items:center}
.kh-btn{border:1px solid #c9d3df;background:#f4f7fb;border-radius:5px;width:28px;height:28px;
  cursor:pointer;color:#1F4E79;font-weight:700}
.kh-btn:disabled{opacity:.35;cursor:default}
.kh-h{font-size:13px;font-weight:800;color:#1F4E79}
.kh-sub{font-size:11px;color:#666}
.kh-sw{display:inline-block;width:16px;height:11px;margin-right:6px;border-radius:2px;vertical-align:middle}
.kh-list td{padding:1px 6px 1px 0}
.leaflet-popup-content{margin:10px 12px}
.leaflet-container{background:#e9eff5}
.kh-title{position:absolute;top:12px;left:50%;transform:translateX(-50%);z-index:1000;
  pointer-events:none;text-align:center;background:rgba(255,255,255,.97);padding:8px 16px 7px;
  border-radius:10px;box-shadow:0 2px 12px rgba(0,0,0,.2);border-bottom:4px solid #1F4E79;
  font-family:'Segoe UI',Arial,sans-serif;max-width:60%;display:flex;align-items:center;gap:12px}
.kh-title img{height:46px;width:auto;flex:none}
.kh-title .tx{flex:1;min-width:0}
.kh-title .t1{font-size:18px;font-weight:800;color:#1F4E79;line-height:1.2;white-space:nowrap}
.kh-title .t2{font-size:13px;font-weight:600;color:#333;margin-top:3px}
.kh-title .t3{font-size:11px;color:#777;margin-top:1px}
.kh-lab{background:none;border:none}
.kh-lab div{transform:translate(-50%,-50%);white-space:nowrap;text-align:center;
  font:600 10px 'Segoe UI',Arial,sans-serif;color:#1b1b1b;pointer-events:none;
  text-shadow:-1px -1px 0 #fff,1px -1px 0 #fff,-1px 1px 0 #fff,1px 1px 0 #fff,0 0 3px #fff}
.kh-lab div span{display:block;font-weight:700;font-size:10px;color:#1F4E79}
.kh-links{position:absolute;bottom:10px;left:50%;transform:translateX(-50%);z-index:1000;
  background:rgba(255,255,255,.97);border-radius:20px;box-shadow:0 2px 10px rgba(0,0,0,.18);
  padding:6px 14px;font:12px 'Segoe UI',Arial,sans-serif;white-space:nowrap;max-width:60%;
  overflow-x:auto}
.kh-links b{color:#1F4E79;margin-right:6px}
.kh-links a{color:#1F4E79;text-decoration:none;font-weight:600;padding:2px 8px;border-radius:12px;
  border:1px solid #c9d3df;margin:0 2px;background:#f4f7fb;display:inline-block}
.kh-links a:hover{background:#1F4E79;color:#fff}
.kh-site{background:none;border:none;display:flex;align-items:center;justify-content:center}
.kh-site .conv{width:14px;height:14px;background:#1F4E79;border:2px solid #fff;transform:rotate(45deg);
  box-shadow:0 0 3px rgba(0,0,0,.6);margin:0}
.kh-site .poc{width:10px;height:10px;border-radius:50%;background:#E67E22;border:2px solid #fff;
  box-shadow:0 0 3px rgba(0,0,0,.6);margin:2px}
.kh-sym{display:inline-block;vertical-align:middle;margin-right:7px}
.kh-tabs{display:flex;gap:0;margin:-2px 0 8px;border:1px solid #c9d3df;border-radius:6px;overflow:hidden}
.kh-tabs button{flex:1;border:0;background:#f4f7fb;padding:6px 4px;font:700 12px 'Segoe UI',Arial;
  color:#1F4E79;cursor:pointer}
.kh-tabs button.on{background:#1F4E79;color:#fff}
.kh-art{border-collapse:collapse;font-size:12px}
.kh-art th{font-size:10px;text-transform:uppercase;color:#666;text-align:right;padding:1px 4px}
.kh-art th:first-child{text-align:left}
.kh-art td{padding:1px 4px;text-align:right}
.kh-art td:first-child{text-align:left;white-space:nowrap}
.kh-art td{white-space:nowrap}
.kh-art tr.sel td{background:#eef3f9}
.kh-quick{display:flex;flex-wrap:wrap;gap:4px;margin-top:6px}
.kh-quick button{border:1px solid #c9d3df;background:#f4f7fb;border-radius:12px;padding:3px 8px;
  font:600 11px 'Segoe UI',Arial;color:#1F4E79;cursor:pointer}
.kh-quick button:hover{background:#1F4E79;color:#fff}
.kh-note{font-size:11px;color:#666;margin-top:6px;line-height:1.3}
.kh-card select:disabled{background:#f0f0f0;color:#999}
.kh-chk{display:flex;align-items:center;gap:6px;margin-top:9px;font-size:12px;color:#333;cursor:pointer}
"

map_js <- "

function(el, x, D) {
  var map = this, ous = D.ous, names = D.names, NA_COL = '#D9D9D9', NM = D.n_months;
  if (map.attributionControl) map.attributionControl.setPrefix('Source: KHIS (DHIS2) \\u00B7 NASCOP');
  var RB = [0, 50, 80, 90, 95], RC = ['#d73027', '#fc8d59', '#fee08b', '#91cf60', '#1a9850'];
  var RL = ['< 50%', '50 \\u2013 79%', '80 \\u2013 89%', '90 \\u2013 94%', '95% +'];
  var HAS_DEL = !!(D.del && D.del.areas && D.del.areas.length);
  var HAS_LAB = !!(D.lab && D.lab.groups && D.lab.groups.length);
  var HAS_TABS = HAS_DEL || HAS_LAB;
  var SITES = D.sites || [];
  var SC_COL = {Green: '#1E8E3E', Amber: '#C77700', Red: '#C0392B'};
  var st = {mode: 'rep', s: 0, m: 0, p: 0, ar: 0, vw: 0, f: 0, t: 0, lg: 0, li: 0}, ALL = D.periods.length - 1;

  /* ---------- helpers ---------- */
  function lyr(id) { return map.layerManager.getLayer('shape', id); }
  function ok(v) { return v !== null && v !== undefined && !isNaN(v); }
  function isDel() { return st.mode === 'del'; }
  function isLab() { return st.mode === 'lab'; }
  function isRate() { return st.mode === 'rep' && D.metrics[st.m].type === 'rate'; }
  function G() { return D.lab.groups[st.lg]; }
  function LI() { return G().items[st.li]; }
  function fmtU(v, u) { if (!ok(v)) return '\\u2013';
    return u === '%' ? v.toFixed(1) + '%' : u === 'd' ? Math.round(v) + ' days' :
      u === 'km' ? (v < 10 ? v.toFixed(1) : Math.round(v).toLocaleString('en-US')) + ' km' : Math.round(v).toLocaleString('en-US'); }
  function n0(v) { return ok(v) ? Math.round(v).toLocaleString('en-US') : '\\u2013'; }
  function fmtR(v, rate) { return !ok(v) ? '\\u2013' : (rate ? v.toFixed(1) + '%' : n0(v)); }
  function fmt(v) { return isLab() ? fmtU(v, LI().unit) : fmtR(v, isRate()); }
  function data_area() { return D.area === 'County' ? 'counties' : 'sub-counties'; }
  function arr(v) { return Array.isArray(v) ? v : [v]; }

  /* reporting */
  function repVals(s, m, p) { return D.v[D.services[s].key][D.metrics[m].key][p]; }
  function repNat(s, m, p)  { var a = D.nat[D.services[s].key][D.metrics[m].key]; return a ? a[p] : null; }
  function mi(key) { for (var i = 0; i < D.metrics.length; i++) if (D.metrics[i].key === key) return i; return -1; }
  var I_ACT = mi('actual'), I_AOT = mi('actual_ot'), I_EXP = mi('expected');
  function frac(mIdx, a_on, a, e) {
    var mm = D.metrics[mIdx];
    if (mm.type !== 'rate' || !ok(e)) return '';
    return n0(mm.key === 'rate_ot' ? a_on : a) + '/' + n0(e);
  }
  function fracC(mIdx, j) {
    if (st.mode !== 'rep') return '';
    return frac(mIdx, repVals(st.s, I_AOT, st.p)[j], repVals(st.s, I_ACT, st.p)[j], repVals(st.s, I_EXP, st.p)[j]);
  }
  function fracN() {
    if (st.mode !== 'rep') return '';
    return frac(st.m, repNat(st.s, I_AOT, st.p), repNat(st.s, I_ACT, st.p), repNat(st.s, I_EXP, st.p));
  }

  /* service delivery: sum items over months in range (stock = value at end month) */
  function A() { return D.del.areas[st.ar]; }
  function V() { return A().views[st.vw]; }
  function months(area) { var a = []; if (area.stock) a.push(st.t); else for (var p = st.t; p <= st.f; p++) a.push(p); return a; }
  function addv(s, v) { return ok(v) ? (ok(s) ? s + v : v) : s; }
  function viewCounty(view, area, j, ps) {
    var s = null; ps = ps || months(area);
    arr(view.idx).forEach(function(i) { ps.forEach(function(p) { s = addv(s, D.del.v[i][p][j]); }); });
    return s;
  }
  function viewNat(view, area, ps) {
    var s = null; ps = ps || months(area);
    arr(view.idx).forEach(function(i) { ps.forEach(function(p) { s = addv(s, D.del.nat[i][p]); }); });
    return s;
  }
  function curVals() {
    if (isLab()) return LI().values;
    if (!isDel()) return repVals(st.s, st.m, st.p);
    var a = A(), v = V(), ps = months(a);
    return ous.map(function(id, j) { return viewCounty(v, a, j, ps); });
  }
  function curNat() { return isLab() ? LI().national : isDel() ? viewNat(V(), A()) : repNat(st.s, st.m, st.p); }
  function rangeLab() {
    if (A().stock) return 'As at ' + D.periods[st.t].label;
    if (st.f === st.t) return D.periods[st.t].label;
    return D.periods[st.f].label + ' \\u2013 ' + D.periods[st.t].label + ' (' + (st.f - st.t + 1) + ' months)';
  }
  function plab() { return isLab() ? G().period : isDel() ? rangeLab() : D.periods[st.p].label; }
  function selLabel() { return isLab() ? LI().label : isDel() ? A().label : D.metrics[st.m].label; }
  function selSub() { return isLab() ? G().label : isDel() ? V().label : D.services[st.s].label; }
  function labStatus(j) { var s = LI().status; return s ? s[j] : null; }
  function hasStatus() { return isLab() && !!LI().status; }

  function qbreaks(vs) {
    var v = vs.filter(ok).sort(function(a, b) { return a - b; });
    if (!v.length) return [];
    var br = [];
    for (var i = 0; i <= 5; i++) {
      var q = i / 5 * (v.length - 1), lo = Math.floor(q), hi = Math.ceil(q);
      br.push(v[lo] + (v[hi] - v[lo]) * (q - lo));
    }
    return br.filter(function(b, i, a) { return i === 0 || b > a[i - 1]; });
  }
  function colourRate(v) { var c = RC[0]; for (var i = 0; i < RB.length; i++) if (v >= RB[i]) c = RC[i]; return c; }
  function colour(v, br, j) {
    if (!ok(v)) return NA_COL;
    if (hasStatus() && j !== undefined) { var sc = labStatus(j); return SC_COL[sc] || '#9ECAE1'; }
    if (isRate()) return colourRate(v);
    if (br.length < 2) return D.ramp[D.ramp.length - 1];
    var nb = br.length - 1;
    for (var k = 1; k < br.length; k++)
      if (v <= br[k] || k === nb) return D.ramp[Math.round((k - 1) * (D.ramp.length - 1) / Math.max(1, nb - 1))];
  }

  /* ---------- trend chart (SVG); bar i = month index NM-1-i ---------- */
  function inSel(p) {
    if (!isDel()) return p === st.p;
    return A().stock ? p === st.t : (p >= st.t && p <= st.f);
  }
  function trend(series, rate, w, h, clickable) {
    var n = series.length, mx = 0;
    series.forEach(function(v) { if (ok(v) && v > mx) mx = v; });
    if (rate) mx = Math.max(100, mx); if (!mx) mx = 1;
    var bw = w / n, s = '<svg width=\"' + w + '\" height=\"' + (h + 14) + '\" style=\"display:block\">';
    for (var i = 0; i < n; i++) {
      var p = NM - 1 - i, v = series[i], bh = ok(v) ? Math.max(1, h * v / mx) : 0, sel = inSel(p);
      var col = sel ? D.navy : (rate && ok(v) ? colourRate(v) : '#9ECAE1');
      s += '<rect ' + (clickable ? 'class=\"kh-bar\" data-p=\"' + p + '\" style=\"cursor:pointer\" ' : '') +
           'x=\"' + (i * bw + 1) + '\" y=\"' + (h - bh) + '\" width=\"' + Math.max(1, bw - 2) +
           '\" height=\"' + bh + '\" rx=\"2\" fill=\"' + col + '\"><title>' +
           D.periods[p].label + ': ' + fmtR(v, rate) + '</title></rect>';
    }
    if (rate) {
      var ty = h - h * D.target / mx;
      s += '<line x1=\"0\" x2=\"' + w + '\" y1=\"' + ty + '\" y2=\"' + ty + '\" stroke=\"#333\" stroke-dasharray=\"3,2\" stroke-width=\"1\"/>';
    }
    s += '<text x=\"0\" y=\"' + (h + 12) + '\" font-size=\"10\" fill=\"#777\">' + D.periods[NM - 1].label + '</text>';
    s += '<text x=\"' + w + '\" y=\"' + (h + 12) + '\" font-size=\"10\" fill=\"#777\" text-anchor=\"end\">' + D.periods[0].label + '</text></svg>';
    return s;
  }
  function monthSeries(getter) { var a = []; for (var p = NM - 1; p >= 0; p--) a.push(getter(p)); return a; }

  /* ---------- hover highlight ---------- */
  ous.forEach(function(id) {
    var l = lyr(id); if (!l) return;
    l.on('mouseover', function() { this.setStyle({weight: 3, color: D.navy}); this.bringToFront(); });
    l.on('mouseout',  function() { this.setStyle({weight: 1, color: 'white'}); });
  });

  /* ---------- controls ---------- */
  function ctl(pos, w) {
    var c = L.control({position: pos});
    c.onAdd = function() {
      var d = L.DomUtil.create('div', 'kh-card');
      if (w) d.style.width = w + 'px';
      L.DomEvent.disableClickPropagation(d); L.DomEvent.disableScrollPropagation(d);
      return d;
    };
    c.addTo(map); return c.getContainer();
  }
  var fBox = ctl('topright', 290), lBox = ctl('bottomright', 225), tBox = ctl('bottomleft', 290);
  var opt = function(a, lab) { return a.map(function(o, i) { return '<option value=\"' + i + '\">' + o[lab] + '</option>'; }).join(''); };
  var mOpts = ''; for (var i0 = NM - 1; i0 >= 0; i0--) mOpts += '<option value=\"' + i0 + '\">' + D.periods[i0].label + '</option>';

  fBox.innerHTML =
    (HAS_TABS ? '<div class=\"kh-tabs\"><button data-mode=\"rep\" class=\"on\">Reporting</button>' +
               (HAS_DEL ? '<button data-mode=\"del\">Service delivery</button>' : '') +
               (HAS_LAB ? '<button data-mode=\"lab\">VL &amp; EID</button>' : '') + '</div>' : '') +
    '<div class=\"kh-h\" style=\"margin-top:2px\">Filters</div>' +
    '<div id=\"kh-repf\"><label>Service</label><select id=\"kh-s\">' + opt(D.services, 'label') + '</select>' +
    '<label>Indicator</label><select id=\"kh-m\">' + opt(D.metrics, 'label') + '</select>' +
    '<label>Period</label><div class=\"kh-row\">' +
    '<button class=\"kh-btn\" id=\"kh-prev\" title=\"Previous month\">&#9664;</button>' +
    '<select id=\"kh-p\" style=\"flex:1\">' + opt(D.periods, 'label') + '</select>' +
    '<button class=\"kh-btn\" id=\"kh-next\" title=\"Next month\">&#9654;</button></div></div>' +
    (HAS_DEL ? '<div id=\"kh-delf\" style=\"display:none\"><label>Programme area</label><select id=\"kh-ar\">' +
      opt(D.del.areas, 'label') + '</select><label>Indicator / disaggregation</label><select id=\"kh-vw\"></select>' +
      '<label>Date range</label><div class=\"kh-row\"><select id=\"kh-f\" style=\"flex:1\">' + mOpts + '</select>' +
      '<span style=\"color:#666\">to</span><select id=\"kh-t\" style=\"flex:1\">' + mOpts + '</select></div>' +
      '<div class=\"kh-quick\"><button data-q=\"1\">Last month</button><button data-q=\"3\">Last 3 mo</button>' +
      '<button data-q=\"fy\">FY to date</button><button data-q=\"' + NM + '\">Last ' + NM + ' mo</button></div>' +
      '<div class=\"kh-note\" id=\"kh-note\"></div></div>' : '') +
    (HAS_LAB ? '<div id=\"kh-labf\" style=\"display:none\"><label>Programme</label><select id=\"kh-lg\">' +
      opt(D.lab.groups, 'label') + '</select><label>Indicator</label><select id=\"kh-li\"></select>' +
      '<div class=\"kh-note\" id=\"kh-lnote\"></div>' +
      (SITES.length ? '<label class=\"kh-chk\" style=\"text-transform:none;letter-spacing:0;font-weight:400\">' +
        '<span id=\"kh-sitesw\"><input type=\"checkbox\" id=\"kh-sites\" checked> Show testing labs (conventional and POC)</span></label>' : '') +
      '</div>' : '') +
    '<label class=\"kh-chk\" style=\"text-transform:none;letter-spacing:0;font-weight:400\">' +
    '<input type=\"checkbox\" id=\"kh-lab\" checked> Show ' + (D.area === 'County' ? 'county' : 'sub-county') + ' names</label>';
  var q = function(s) { return fBox.querySelector(s); };
  var sS = q('#kh-s'), sM = q('#kh-m'), sP = q('#kh-p'), bPrev = q('#kh-prev'), bNext = q('#kh-next'), cLab = q('#kh-lab');
  var sAr = q('#kh-ar'), sVw = q('#kh-vw'), sF = q('#kh-f'), sT = q('#kh-t'), note = q('#kh-note');
  var sLg = q('#kh-lg'), sLi = q('#kh-li'), lnote = q('#kh-lnote'), cSites = q('#kh-sites');

  /* ---------- testing sites (conventional labs = blue diamonds, POC = orange dots) ---------- */
  var siteLayer = L.layerGroup(), siteMk = [];
  SITES.forEach(function(s0) {
    var mk = L.marker([s0.lat, s0.lon], {zIndexOffset: s0.type === 'POC' ? 500 : 1000,
      icon: L.divIcon({className: 'kh-site', html: '<div class=\"' + (s0.type === 'POC' ? 'poc' : 'conv') + '\"></div>', iconSize: [18, 18]})});
    mk.bindTooltip('<b>' + s0.name + '</b><br>' + (s0.type === 'POC' ? 'Point-of-care (POC) site' : 'Conventional testing lab') +
      '<br>Tests: ' + [s0.vl ? 'VL' : null, s0.eid ? 'EID' : null].filter(Boolean).join(' and ') +
      (s0.county ? '<br>' + s0.county + ' County' : '') +
      (s0.vl_txt ? '<br>' + s0.vl_txt : '') + (s0.eid_txt ? '<br>' + s0.eid_txt : '') +
      (s0.facility ? '<br><span style=\"color:#777\">KHIS: ' + s0.facility + '</span>' : ''), {direction: 'top'});
    siteMk.push({m: mk, s: s0});
  });
  /* lab markers only on the 'Testing labs and distance' programme, never over the other indicators */
  function sitesGrp() { return isLab() && !!G().sites; }
  function siteSvc() { return sitesGrp() && LI().svc ? LI().svc : null; }
  function updateSites() {
    siteLayer.clearLayers();
    if (cSites) cSites.parentNode.parentNode.style.display = sitesGrp() ? '' : 'none';
    var svc = siteSvc(), on = sitesGrp() && (!cSites || cSites.checked);
    if (!on) { map.removeLayer(siteLayer); return; }
    siteMk.forEach(function(o) { if (!svc || o.s[svc]) siteLayer.addLayer(o.m); });
    siteLayer.addTo(map);
  }
  function siteCounts() {
    var svc = siteSvc(), c = {conv: 0, poc: 0};
    SITES.forEach(function(s0) { if (!svc || s0[svc]) { if (s0.type === 'POC') c.poc++; else c.conv++; } });
    return c;
  }
  function buildLabItems() { if (sLi) { sLi.innerHTML = opt(G().items, 'label'); if (st.li >= G().items.length) st.li = 0; } }
  function buildViews() { if (sVw) { sVw.innerHTML = opt(A().views, 'label'); if (st.vw >= A().views.length) st.vw = 0; } }

  /* ---------- national summary card (top left) ---------- */
  var sumEl = el.querySelector('#kh-sum'), sumRep = sumEl ? sumEl.innerHTML : '';
  function setSummary() {
    if (!sumEl) return;
    if (isLab()) {
      var gg = G(), hh = '<div class=\"kh-h\">' + gg.label + ': National</div><div class=\"kh-sub\" style=\"margin-bottom:6px\">' +
        gg.period + '</div><table class=\"kh-art\">';
      gg.items.forEach(function(it, k) {
        hh += '<tr' + (k === st.li ? ' class=\"sel\"' : '') + '><td>' + it.label + '</td><td>' + fmtU(it.national, it.unit) + '</td></tr>';
      });
      sumEl.innerHTML = hh + '</table>'; return;
    }
    if (!isDel()) { sumEl.innerHTML = sumRep; return; }
    var a = A(), ps = months(a);
    var h = '<div class=\"kh-h\">' + a.label + '</div><div class=\"kh-sub\" style=\"margin-bottom:6px\">Kenya \\u00B7 ' +
            rangeLab() + (a.stock ? '' : ' \\u00B7 sum of months') + '</div><table class=\"kh-art\">';
    a.views.forEach(function(v, k) {
      if (v.kind === 'item') return;
      h += '<tr' + (k === st.vw ? ' class=\"sel\"' : '') + (k === 0 ? ' style=\"font-weight:800\"' : '') +
           '><td>' + v.label + '</td><td>' + n0(viewNat(v, a, ps)) + '</td></tr>';
    });
    sumEl.innerHTML = h + '</table>';
  }

  /* ---------- title banner ---------- */
  var tEl = L.DomUtil.create('div', 'kh-title', el);

  /* ---------- surveillance dashboards (bottom bar) ---------- */
  if (D.links && D.links.length) {
    var lk = L.DomUtil.create('div', 'kh-links', el);
    L.DomEvent.disableClickPropagation(lk); L.DomEvent.disableScrollPropagation(lk);
    lk.innerHTML = '<b>Surveillance dashboards:</b>' + D.links.map(function(o) {
      return '<a href=\"' + o.url + '\" target=\"_blank\" rel=\"noopener\">' + o.label + ' &#8599;</a>';
    }).join('');
  }
  function setTitle() {
    tEl.innerHTML = (D.logo_l ? '<img src=\"' + D.logo_l + '\" alt=\"Ministry of Health\">' : '') +
      '<div class=\"tx\"><div class=\"t1\">' + D.title + '</div>' +
      '<div class=\"t2\">' + selLabel() + ' &nbsp;\\u00B7&nbsp; ' + selSub() + '</div>' +
      '<div class=\"t3\">' + plab() + ' &nbsp;\\u00B7&nbsp; Source: ' + (isLab() ? G().source : 'KHIS (DHIS2)') + '</div></div>' +
      (D.logo_r ? '<img src=\"' + D.logo_r + '\" alt=\"NASCOP\">' : '');
  }

  /* ---------- area labels ---------- */
  var labLayer = L.layerGroup().addTo(map), labMk = [], lastV = [];
  ous.forEach(function(id, j) {
    if (!ok(D.lat[j]) || !ok(D.lng[j])) { labMk.push(null); return; }
    var mk = L.marker([D.lat[j], D.lng[j]], {interactive: false, keyboard: false,
      icon: L.divIcon({className: 'kh-lab', html: '', iconSize: [18, 18]})});
    mk.addTo(labLayer); labMk.push(mk);
  });
  function setLabels(v) {
    lastV = v; var z = map.getZoom();
    labMk.forEach(function(mk, j) {
      if (!mk) return;
      var l = lyr(ous[j]), fits = true;
      if (l && l.getBounds) {
        var b = l.getBounds(), p1 = map.latLngToContainerPoint(b.getSouthWest()),
            p2 = map.latLngToContainerPoint(b.getNorthEast());
        fits = Math.abs(p2.x - p1.x) >= names[j].length * 5.2 && Math.abs(p1.y - p2.y) >= 14;
      }
      var fr = fracC(st.m, j);
      var html = fits ? '<div>' + names[j] + (z >= 7 ? '<span>' + fmt(v[j]) +
                 (fr ? ' <small style=\"font-weight:600;color:#555\">(' + fr + ')</small>' : '') + '</span>' : '') + '</div>' : '';
      mk.setIcon(L.divIcon({className: 'kh-lab', html: html, iconSize: [0, 0]}));
    });
  }
  cLab.addEventListener('change', function() { if (cLab.checked) labLayer.addTo(map); else map.removeLayer(labLayer); });
  map.on('zoomend', function() { setLabels(lastV); });

  /* ---------- popups ---------- */
  function head(j, rank, nR) {
    return '<div class=\"kh-h\" style=\"font-size:15px\">' + names[j] + '</div>' +
      '<div class=\"kh-sub\">' + (isLab() ? G().label : isDel() ? A().label : D.services[st.s].label) + ' \\u00B7 ' + plab() + '</div>' +
      (rank ? '<div class=\"kh-sub\" style=\"margin-top:2px\">Rank ' + rank + ' of ' + nR + ' on ' +
              (isDel() ? V().label.toLowerCase() : selLabel().toLowerCase()) + '</div>' : '');
  }
  function popRep(j, rank, nR) {
    var rows = '';
    D.metrics.forEach(function(mm, k) {
      var f2 = fracC(k, j);
      rows += '<tr' + (k === st.m ? ' style=\"background:#eef3f9;font-weight:700\"' : '') +
              '><td style=\"padding:2px 10px 2px 2px\">' + mm.label + '</td><td style=\"text-align:right;padding-right:2px\">' +
              fmtR(repVals(st.s, k, st.p)[j], mm.type === 'rate') +
              (f2 ? ' <span style=\"color:#666;font-weight:400\">(' + f2 + ')</span>' : '') + '</td></tr>';
    });
    return '<div style=\"font:12px Segoe UI,Arial;width:255px\">' + head(j, rank, nR) +
      '<table style=\"width:100%;margin:6px 0;border-collapse:collapse\">' + rows + '</table>' +
      '<div class=\"kh-sub\" style=\"margin-bottom:2px\">Reporting rate, last ' + NM + ' months (dashed = ' + D.target + '% target)</div>' +
      trend(monthSeries(function(p) { return repVals(st.s, 0, p)[j]; }), true, 245, 46, false) + '</div>';
  }
  function popDel(j, rank, nR) {
    var a = A(), ps = months(a), rows = '';
    a.views.forEach(function(v, k) {
      if (v.kind === 'item' && k !== st.vw) return;
      rows += '<tr' + (k === st.vw ? ' class=\"sel\"' : '') + (k === 0 ? ' style=\"font-weight:800\"' : '') +
              '><td>' + v.label + '</td><td>' + n0(viewCounty(v, a, j, ps)) + '</td></tr>';
    });
    return '<div style=\"font:12px Segoe UI,Arial;width:265px\">' + head(j, rank, nR) +
      '<table class=\"kh-art\" style=\"width:100%;margin:6px 0\">' + rows + '</table>' +
      '<div class=\"kh-sub\" style=\"margin-bottom:2px\">' + V().label + ' by month' + (a.stock ? ' (cumulative)' : '') + '</div>' +
      trend(monthSeries(function(p) { return viewCounty(V(), a, j, [p]); }), false, 255, 46, false) + '</div>';
  }

  function popLab(j, rank, nR) {
    var gg = G(), rows = '';
    gg.items.forEach(function(it, k) {
      var sc = it.status ? it.status[j] : null;
      rows += '<tr' + (k === st.li ? ' class=\"sel\"' : '') + '><td>' + it.label + '</td><td><b style=\"color:' +
              (SC_COL[sc] || '#1B1B1B') + '\">' + fmtU(it.values[j], it.unit) + '</b></td><td style=\"color:#888\">' +
              fmtU(it.national, it.unit) + '</td></tr>';
    });
    return '<div style=\"font:12px Segoe UI,Arial;width:330px\">' + head(j, rank, nR) +
      '<table class=\"kh-art\" style=\"width:100%;margin:6px 0\"><tr><th>Indicator</th><th>County</th><th>National</th></tr>' +
      rows + '</table><div class=\"kh-sub\">Colour: green = good, amber = needs attention, red = priority</div></div>';
  }

  /* ---------- render ---------- */
  function render() {
    if (HAS_TABS) fBox.querySelectorAll('.kh-tabs button').forEach(function(b) { b.className = (b.getAttribute('data-mode') === st.mode) ? 'on' : ''; });
    q('#kh-repf').style.display = (st.mode === 'rep') ? '' : 'none';
    if (HAS_LAB) {
      q('#kh-labf').style.display = isLab() ? '' : 'none';
      sLg.value = st.lg; sLi.value = st.li;
      lnote.innerHTML = 'Period: <b>' + G().period + '</b>. ' + (G().note || '');
    }
    if (HAS_DEL) {
      q('#kh-delf').style.display = isDel() ? '' : 'none';
      sAr.value = st.ar; sVw.value = st.vw; sF.value = st.f; sT.value = st.t;
      sF.disabled = A().stock;
      note.innerHTML = A().stock ? 'Cumulative indicator: shows the value at the <b>end month</b> of the range.'
                                 : 'Monthly counts: <b>summed</b> over the months in the range.';
    }
    sS.value = st.s; sM.value = st.m; sP.value = st.p;
    bPrev.disabled = (st.p === ALL || st.p >= NM - 1);
    bNext.disabled = (st.p === ALL || st.p <= 0);
    var v = curVals(), br = (isRate() || hasStatus()) ? [] : qbreaks(v);
    setTitle(); setLabels(v); setSummary(); updateSites();

    var ranked = v.map(function(val, j) { return {j: j, val: val}; }).filter(function(r) { return ok(r.val); })
                  .sort(function(a, b) { return b.val - a.val; });
    var rank = {}; ranked.forEach(function(r, k) { rank[r.j] = k + 1; });

    ous.forEach(function(id, j) {
      var l = lyr(id); if (!l) return;
      var val = v[j];
      l.setStyle({fillColor: colour(val, br, j), fillOpacity: 0.88, weight: 1, color: 'white'});
      var fr = fracC(st.m, j);
      var tip = '<b>' + names[j] + '</b><br>' + selLabel() + (isDel() ? ' \\u00B7 ' + selSub() : '') + ': <b>' + fmt(val) + '</b>' +
                (fr ? '<br><span style=\"color:#555\">' + fr + ' reports (actual/expected)</span>' : '') +
                (isDel() ? '<br><span style=\"color:#777\">' + plab() + '</span>' : '');
      if (l.getTooltip()) l.setTooltipContent(tip); else l.bindTooltip(tip, {sticky: true});
      var pop = isLab() ? popLab(j, rank[j], ranked.length) : isDel() ? popDel(j, rank[j], ranked.length) : popRep(j, rank[j], ranked.length);
      if (l.getPopup()) l.setPopupContent(pop); else l.bindPopup(pop, {maxWidth: 345});
    });

    /* legend */
    var fN = fracN();
    var h = '<div class=\"kh-h\">' + selLabel() + '</div><div class=\"kh-sub\" style=\"margin-bottom:6px\">' +
            selSub() + '<br>' + plab() + '</div>' +
            '<div style=\"margin-bottom:6px\">Kenya: <b style=\"font-size:14px;color:' + D.navy + '\">' + fmt(curNat()) + '</b>' +
            (fN ? '<br><span class=\"kh-sub\">' + fN + ' reports (actual/expected)</span>' : '') + '</div>';
    if (hasStatus()) {
      [['Green', 'good'], ['Amber', 'needs attention'], ['Red', 'priority']].forEach(function(x) {
        h += '<div><i class=\"kh-sw\" style=\"background:' + SC_COL[x[0]] + '\"></i>' + x[1] + '</div>'; });
    } else if (isRate()) {
      for (var i = RC.length - 1; i >= 0; i--)
        h += '<div><i class=\"kh-sw\" style=\"background:' + RC[i] + '\"></i>' + RL[i] + '</div>';
    } else {
      for (var k = br.length - 1; k >= 1; k--)
        h += '<div><i class=\"kh-sw\" style=\"background:' + colour(br[k], br) + '\"></i>' + fmt(br[k - 1]) + ' \\u2013 ' + fmt(br[k]) + '</div>';
      if (br.length === 1) h += '<div><i class=\"kh-sw\" style=\"background:' + D.ramp[D.ramp.length - 1] + '\"></i>' + fmt(br[0]) + '</div>';
    }
    h += '<div><i class=\"kh-sw\" style=\"background:' + NA_COL + '\"></i>No data' + (st.mode === 'rep' ? ' / not expected' : '') + '</div>';
    if (sitesGrp() && SITES.length && (!cSites || cSites.checked)) {
      var sc0 = siteCounts();
      h += '<div style=\"margin-top:6px;border-top:1px solid #e3e8ee;padding-top:6px\"><b>Testing labs</b></div>' +
           '<div><span class=\"kh-sym\" style=\"width:10px;height:10px;background:#1F4E79;transform:rotate(45deg);border:1px solid #fff;box-shadow:0 0 2px #000\"></span>' +
           'Conventional lab (' + sc0.conv + ')</div>' +
           '<div><span class=\"kh-sym\" style=\"width:9px;height:9px;border-radius:50%;background:#E67E22;border:1px solid #fff;box-shadow:0 0 2px #000\"></span>' +
           'POC site (' + sc0.poc + ')</div>';
    }
    lBox.innerHTML = h;

    /* trend + county list */
    if (isLab()) {
      var it = LI(), worstFirst = ranked.slice();
      if (it.hi) worstFirst.reverse();                       // lowest values are worst when higher is better
      var tl = '<div class=\"kh-h\">' + (it.status ? 'Counties needing most support' : 'Highest 8 ' + data_area()) + '</div>' +
               '<div class=\"kh-sub\" style=\"margin-bottom:4px\">' + it.label + ' \\u00B7 ' + G().period + '</div><table class=\"kh-list\">';
      (it.status ? worstFirst : ranked).slice(0, 8).forEach(function(r) {
        var sc = it.status ? it.status[r.j] : null;
        tl += '<tr><td>' + names[r.j] + '</td><td style=\"text-align:right\"><b style=\"color:' + (SC_COL[sc] || '#1B1B1B') + '\">' +
              fmt(r.val) + '</b></td></tr>';
      });
      tl += '</table>';
      if (it.status) {
        var cnt = {Green: 0, Amber: 0, Red: 0};
        it.status.forEach(function(s) { if (cnt[s] !== undefined) cnt[s]++; });
        tl += '<div class=\"kh-sub\" style=\"margin-top:6px\"><b style=\"color:' + SC_COL.Green + '\">' + cnt.Green + ' green</b> \\u00B7 <b style=\"color:' +
              SC_COL.Amber + '\">' + cnt.Amber + ' amber</b> \\u00B7 <b style=\"color:' + SC_COL.Red + '\">' + cnt.Red + ' red</b> ' + data_area() + '</div>';
      }
      tBox.innerHTML = tl;
      return;
    }
    var series = isDel() ? monthSeries(function(p) { return viewNat(V(), A(), [p]); })
                         : monthSeries(function(p) { return repNat(st.s, st.m, p); });
    var t = '<div class=\"kh-h\">Kenya trend</div><div class=\"kh-sub\" style=\"margin-bottom:4px\">' +
            selSub() + ' \\u00B7 ' + selLabel() + (isRate() ? ' \\u00B7 dashed = ' + D.target + '% target' : '') +
            (isDel() ? ' \\u00B7 by month' : '') + ' \\u00B7 click a bar</div>' + trend(series, isRate(), 266, 60, true);
    var lowFirst = isRate(), list = ranked.slice();
    if (lowFirst) list.reverse();
    list = list.slice(0, 5);
    t += '<div class=\"kh-h\" style=\"font-size:12px;margin-top:8px\">' + (lowFirst ? 'Lowest 5 ' : 'Highest 5 ') +
         data_area() + '</div><table class=\"kh-list\">';
    list.forEach(function(r) {
      var f3 = fracC(st.m, r.j);
      t += '<tr><td>' + names[r.j] + '</td><td style=\"text-align:right\"><b>' + fmt(r.val) + '</b></td>' +
           (f3 ? '<td style=\"text-align:right;color:#666\">' + f3 + '</td>' : '') + '</tr>';
    });
    t += '</table>';
    if (isRate() && ranked.length) {
      var met = ranked.filter(function(r) { return r.val >= D.target; }).length;
      t += '<div class=\"kh-sub\" style=\"margin-top:4px\"><b>' + met + ' of ' + ranked.length + '</b> ' +
           data_area() + ' at or above ' + D.target + '%</div>';
    }
    tBox.innerHTML = t;
    tBox.querySelectorAll('.kh-bar').forEach(function(b) {
      b.addEventListener('click', function() {
        var p = +b.getAttribute('data-p');
        if (isDel()) { st.f = p; st.t = p; } else st.p = p;
        render();
      });
    });
  }

  /* ---------- events ---------- */
  if (HAS_TABS) fBox.querySelectorAll('.kh-tabs button').forEach(function(b) {
    b.addEventListener('click', function() { st.mode = b.getAttribute('data-mode'); render(); });
  });
  if (cSites) cSites.addEventListener('change', function() { render(); });
  if (HAS_LAB) {
    sLg.addEventListener('change', function() { st.lg = +sLg.value; st.li = 0; buildLabItems(); render(); });
    sLi.addEventListener('change', function() { st.li = +sLi.value; render(); });
    buildLabItems();
  }
  if (HAS_DEL) {
    sAr.addEventListener('change', function() { st.ar = +sAr.value; st.vw = 0; buildViews(); render(); });
    sVw.addEventListener('change', function() { st.vw = +sVw.value; render(); });
    sF.addEventListener('change', function() { st.f = +sF.value; if (st.t > st.f) st.t = st.f; render(); });
    sT.addEventListener('change', function() { st.t = +sT.value; if (st.f < st.t) st.f = st.t; render(); });
    fBox.querySelectorAll('.kh-quick button').forEach(function(b) {
      b.addEventListener('click', function() {
        var qv = b.getAttribute('data-q'), n = (qv === 'fy') ? D.fy_n : +qv;
        st.t = 0; st.f = Math.min(NM, n) - 1; render();
      });
    });
    buildViews();
  }
  sS.addEventListener('change', function() { st.s = +sS.value; render(); });
  sM.addEventListener('change', function() { st.m = +sM.value; render(); });
  sP.addEventListener('change', function() { st.p = +sP.value; render(); });
  bPrev.addEventListener('click', function() { if (st.p < NM - 1) { st.p++; render(); } });
  bNext.addEventListener('click', function() { if (st.p > 0) { st.p--; render(); } });
  render();
}"

fit_js <- sprintf(paste0("function(btn, map){ map.fitBounds([[%f,%f],[%f,%f]], ",
                          "{paddingTopLeft:[300,95], paddingBottomRight:[230,60]}); }"),
                  kbb[["ymin"]], kbb[["xmin"]], kbb[["ymax"]], kbb[["xmax"]])
north_html <- paste0("<div class='kh-card' style='padding:4px 8px;text-align:center;line-height:1'>",
                     "<div style='font-size:16px;color:", navy, "'>&#9650;</div>",
                     "<div style='font-weight:800;font-size:12px;color:", navy, "'>N</div></div>")

water_col <- "#BFD9EE"; water_line <- "#7FAFD6"; water_txt <- "#2F6E9F"
m <- leaflet(shp, options = leafletOptions(zoomSnap = 0.25, zoomDelta = 0.5, minZoom = 5)) |>
  addMapPane("bg",    zIndex = 390) |>     # mask + ocean   (below counties)
  addMapPane("water", zIndex = 420) |>     # lakes          (above counties)
  addMapPane("edge",  zIndex = 430) |>     # Kenya border
  addPolygons(data = mask, fillColor = "white", fillOpacity = 0.6, stroke = FALSE,
              options = pathOptions(pane = "bg", pointerEvents = "none"))
if (!is.null(ocean)) m <- m |>
  addPolygons(data = ocean, fillColor = water_col, fillOpacity = 1, color = water_line,
              weight = 0.8, options = pathOptions(pane = "bg", pointerEvents = "none"))
m <- m |>
  addPolygons(data = shp, layerId = ~ou_uid, fillColor = "#D9D9D9", fillOpacity = 0.88,
              color = "white", weight = 1)
if (!is.null(lakes)) m <- m |>
  addPolygons(data = lakes, fillColor = water_col, fillOpacity = 1, color = water_line,
              weight = 0.8, options = pathOptions(pane = "water", pointerEvents = "none"))
m <- m |>
  addPolylines(data = outline, color = navy, weight = 2.5, opacity = 1,
               options = pathOptions(pane = "edge", pointerEvents = "none")) |>
  addLabelOnlyMarkers(data = filter(geo_labels, type == "water"), lng = ~lng, lat = ~lat, label = ~label,
                      labelOptions = labelOptions(noHide = TRUE, textOnly = TRUE, direction = "center",
                        style = list("color" = water_txt, "font-style" = "italic", "font-size" = "12px",
                                     "font-weight" = "600", "letter-spacing" = "0.04em",
                                     "font-family" = "Segoe UI, Arial, sans-serif",
                                     "text-shadow" = "0 0 3px #fff, 0 0 3px #fff"))) |>
  addLabelOnlyMarkers(data = filter(geo_labels, type == "country"), lng = ~lng, lat = ~lat, label = ~label,
                      labelOptions = labelOptions(noHide = TRUE, textOnly = TRUE, direction = "center",
                        style = list("color" = "#8a94a0", "font-size" = "11px", "font-weight" = "700",
                                     "letter-spacing" = "0.12em",
                                     "font-family" = "Segoe UI, Arial, sans-serif"))) |>
  addControl(HTML(title_html), position = "topleft") |>
  addControl(HTML(north_html), position = "topleft") |>
  addScaleBar(position = "bottomleft", options = scaleBarOptions(imperial = FALSE)) |>
  addEasyButton(easyButton(icon = "fa-globe", title = "Reset view", onClick = JS(fit_js))) |>
  fitBounds(kbb[["xmin"]], kbb[["ymin"]], kbb[["xmax"]], kbb[["ymax"]],
            options = list(paddingTopLeft = c(300, 95), paddingBottomRight = c(230, 60))) |>
  setMaxBounds(kbb[["xmin"]] - 12, kbb[["ymin"]] - 10, kbb[["xmax"]] + 12, kbb[["ymax"]] + 10) |>
  htmlwidgets::prependContent(tags$style(HTML(map_css))) |>
  onRender(map_js, data = js_data)

print(m)   # view in RStudio Viewer

tryCatch(
  saveWidget(m, out_html, selfcontained = TRUE, title = "County-Level HIV Service Provision in Kenya"),
  error = function(e) {
    message("Pandoc not found: saving non-self-contained version (keep the _files folder with it).")
    saveWidget(m, out_html, selfcontained = FALSE, title = "County-Level HIV Service Provision in Kenya")
  })
message("Map saved: ", normalizePath(out_html))

# ---- 7. EXCEL WORKBOOK -------------------------------------------------------
wb <- createWorkbook()
hs <- createStyle(fontColour = "white", fgFill = navy, textDecoration = "bold",
                  halign = "center", valign = "center", wrapText = TRUE, border = "TopBottomLeftRight")
tot_style <- createStyle(textDecoration = "bold", fgFill = "#DEEBF7")
svc_name  <- setNames(services$service, services$key)
ou_name   <- setNames(shp$ou_name, shp$ou_uid)

# Sheet 1: latest month, one row per county, rate + on-time per service
latest_c <- county |> filter(pe == months[1])
latest_n <- national |> filter(pe == months[1]) |> mutate(ou_uid = "KENYA")
summ <- bind_rows(latest_c, latest_n) |>
  mutate(rate    = sprintf("%.1f", rate), rate_ot = sprintf("%.1f", rate_ot),
         reports = ifelse(is.na(expected), NA_character_,
                          paste0(format(actual, big.mark = ",", trim = TRUE), "/",
                                 format(expected, big.mark = ",", trim = TRUE))),
         across(c(rate, rate_ot), ~ ifelse(.x == "NA", NA_character_, .x))) |>
  select(svc, ou_uid, rate, rate_ot, reports) |>
  pivot_longer(c(rate, rate_ot, reports)) |>
  mutate(col = paste0(svc_name[svc], c(rate = ": Rate %", rate_ot = ": On time %",
                                       reports = ": Reports (actual/expected)")[name]),
         col = factor(col, levels = as.vector(t(outer(svc_name, c(": Rate %", ": On time %",
                                                                   ": Reports (actual/expected)"), paste0))))) |>
  arrange(col) |>
  select(ou_uid, col, value) |>
  pivot_wider(names_from = col, values_from = value) |>
  mutate(County = ifelse(ou_uid == "KENYA", "KENYA", ou_name[ou_uid]), .before = 1) |>
  arrange(County == "KENYA", County) |>
  select(-ou_uid) |>
  mutate(across(contains(": Rate %") | contains(": On time %"), as.numeric))
names(summ)[1] <- area_lab
rate_cc <- which(grepl("Rate %|On time %", names(summ)))
sh1 <- paste("Reporting", format(end_date, "%b %Y"))
addWorksheet(wb, sh1)
writeData(wb, sh1, summ, headerStyle = hs)
addStyle(wb, sh1, createStyle(numFmt = "0.0"), rows = 2:(nrow(summ) + 1), cols = rate_cc, gridExpand = TRUE)
addStyle(wb, sh1, createStyle(halign = "center"), rows = 2:(nrow(summ) + 1),
         cols = setdiff(2:ncol(summ), rate_cc), gridExpand = TRUE)
addStyle(wb, sh1, tot_style, rows = nrow(summ) + 1, cols = seq_along(summ), gridExpand = TRUE, stack = TRUE)
for (cc in rate_cc) {
  conditionalFormatting(wb, sh1, cols = cc, rows = 2:(nrow(summ) + 1), type = "between",
                        rule = c(-1e9, 79.999), style = createStyle(bgFill = "#F8CBAD"))
  conditionalFormatting(wb, sh1, cols = cc, rows = 2:(nrow(summ) + 1), type = "between",
                        rule = c(80, 89.999), style = createStyle(bgFill = "#FFE699"))
  conditionalFormatting(wb, sh1, cols = cc, rows = 2:(nrow(summ) + 1), type = "between",
                        rule = c(90, 1e9), style = createStyle(bgFill = "#C6EFCE"))
}
setColWidths(wb, sh1, cols = 1, widths = 20)
setColWidths(wb, sh1, cols = 2:ncol(summ), widths = 14)
setRowHeights(wb, sh1, rows = 1, heights = 48)
freezePane(wb, sh1, firstActiveRow = 2, firstActiveCol = 2)

# Sheet 2: all data, long format (county + Kenya, every month + combined)
long <- bind_rows(county, mutate(national, ou_uid = "KENYA")) |>
  mutate(Service = svc_name[svc],
         Period  = ifelse(pe == "ALL", all_lab, mlab(pe)),
         Month   = pe,
         Area    = ifelse(ou_uid == "KENYA", "KENYA", ou_name[ou_uid])) |>
  arrange(Service, desc(Month), Area == "KENYA", Area) |>
  transmute(Service, Period, Month, Area,
            `Expected reports` = expected, `Actual reports` = actual,
            `Actual reports on time` = actual_ot,
            `Reporting rate %` = round(rate, 1), `Reporting rate on time %` = round(rate_ot, 1))
names(long)[names(long) == "Area"] <- area_lab
addWorksheet(wb, "All data")
writeData(wb, "All data", long, headerStyle = hs)
setColWidths(wb, "All data", cols = 1:ncol(long), widths = c(30, 26, 9, 20, 12, 12, 14, 12, 14))
freezePane(wb, "All data", firstRow = TRUE)
addFilter(wb, "All data", rows = 1, cols = 1:ncol(long))

# Sheet 3: datasets used
addWorksheet(wb, "Datasets")
writeData(wb, "Datasets", services |> transmute(Service = service, `KHIS dataset` = dataset, UID = uid,
                                                Months = paste(mlab(tail(months, 1)), "\u2013", mlab(months[1]))),
          headerStyle = hs)
setColWidths(wb, "Datasets", cols = 1:4, widths = c(30, 70, 14, 22))


# Sheets 4-7: Service delivery (clean variables)
if (add_delivery && !is.null(del_long)) {
  dl <- del_long |> mutate(Area = unname(ou_name[ou_uid]))
  wide_sheet <- function(sheet, title, d, kenya_vals) {
    w <- d |> select(Area, variable, value) |>
      mutate(variable = factor(variable, levels = del_cat$variable)) |>
      arrange(variable) |>
      pivot_wider(names_from = variable, values_from = value) |>
      arrange(Area)
    kenya <- as_tibble(c(list(Area = "KENYA (KHIS national)"),
                         lapply(names(w)[-1], function(v) unname(kenya_vals[v]))) |>
                       setNames(c("Area", names(w)[-1])))
    w <- bind_rows(w, kenya); names(w)[1] <- area_lab
    addWorksheet(wb, sheet)
    writeData(wb, sheet, title, startRow = 1)
    addStyle(wb, sheet, createStyle(textDecoration = "bold", fontColour = navy, fontSize = 12), rows = 1, cols = 1)
    writeData(wb, sheet, w, startRow = 3, headerStyle = hs)
    addStyle(wb, sheet, createStyle(numFmt = "#,##0"), rows = 4:(nrow(w) + 3), cols = 2:ncol(w), gridExpand = TRUE)
    addStyle(wb, sheet, tot_style, rows = nrow(w) + 3, cols = seq_along(w), gridExpand = TRUE, stack = TRUE)
    setColWidths(wb, sheet, cols = 1, widths = 20)
    setColWidths(wb, sheet, cols = 2:ncol(w), widths = 14)
    setRowHeights(wb, sheet, rows = 3, heights = 75)
    freezePane(wb, sheet, firstActiveRow = 4, firstActiveCol = 2)
  }
  # latest month
  wide_sheet(paste("Delivery", format(end_date, "%b %Y")),
             paste0("Service delivery by ", tolower(area_lab), ": ", mlab(months[1]), " \u00B7 Source: KHIS"),
             filter(dl, pe == months[1]),
             with(filter(check, pe == months[1]), setNames(kenya, variable)))
  # last n months: flows summed, cumulative (On ART) = end-month value
  d12 <- dl |>
    group_by(Area, ix, variable, stock) |>
    summarise(value = if (first(stock)) sum_na(value[pe == months[1]]) else sum_na(value), .groups = "drop")
  wide_sheet(paste("Delivery", n_months, "months"),
             paste0("Service delivery: ", all_lab, " (monthly counts summed; On ART = value at ",
                    mlab(months[1]), ") \u00B7 Source: KHIS"), d12,
             with(check |> left_join(select(del_cat, ix, stock), by = "ix") |>
                    group_by(variable) |>
                    summarise(k = if (first(stock)) sum_na(kenya[pe == months[1]]) else sum_na(kenya), .groups = "drop"),
                  setNames(k, variable)))
  # long
  del_out <- dl |>
    left_join(select(del_cat, ix, `Data element code` = code), by = "ix") |>
    mutate(Month = pe, Period = mlab(pe), Type = ifelse(stock, "Cumulative (stock)", "Monthly count")) |>
    arrange(match(variable, del_cat$variable), desc(Month), Area) |>
    transmute(`Programme area` = area, Variable = variable, `Data element code`, Type,
              Area, Period, Month, Value = value)
  names(del_out)[names(del_out) == "Area"] <- area_lab
  addWorksheet(wb, "Delivery all months")
  writeData(wb, "Delivery all months", del_out, headerStyle = hs)
  setColWidths(wb, "Delivery all months", cols = 1:ncol(del_out), widths = c(30, 46, 12, 18, 20, 10, 9, 10))
  freezePane(wb, "Delivery all months", firstRow = TRUE)
  addFilter(wb, "Delivery all months", rows = 1, cols = 1:ncol(del_out))
  # dictionary
  addWorksheet(wb, "Delivery variables")
  writeData(wb, "Delivery variables",
            del_cat |> transmute(`Programme area` = area, `Clean variable` = variable, Code = code,
                                 Type = ifelse(stock, "Cumulative (stock): use end-month value", "Monthly count: sum over months"),
                                 `KHIS name` = khis_name, `KHIS object` = khis_type,
                                 `Matched by` = match_by, UID = uid),
            headerStyle = hs)
  setColWidths(wb, "Delivery variables", cols = 1:8, widths = c(32, 48, 12, 36, 70, 12, 14, 14))
  # data check
  chk_out <- check |>
    mutate(Period = mlab(pe)) |>
    arrange(match(variable, del_cat$variable), desc(pe)) |>
    transmute(Code = code, Variable = variable, Period, Month = pe,
              `Map (sum of counties)` = map_kenya, `KHIS Kenya (direct)` = khis_kenya,
              Difference = diff,
              `KHIS export file` = if ("export_value" %in% names(check)) export_value else NA_real_,
              Status = ifelse(abs(diff) <= 0.5 &
                              (is.na(`KHIS export file`) | abs(coalesce(khis_kenya, 0) - `KHIS export file`) <= 0.5),
                              "OK", "CHECK"))
  addWorksheet(wb, "Data check")
  writeData(wb, "Data check", chk_out, headerStyle = hs)
  setColWidths(wb, "Data check", cols = 1:ncol(chk_out), widths = c(10, 46, 10, 9, 14, 14, 11, 14, 9))
  conditionalFormatting(wb, "Data check", cols = ncol(chk_out), rows = 2:(nrow(chk_out) + 1),
                        type = "contains", rule = "CHECK", style = createStyle(bgFill = "#F8CBAD"))
  freezePane(wb, "Data check", firstRow = TRUE)
  addFilter(wb, "Data check", rows = 1, cols = 1:ncol(chk_out))
}
if (!is.null(lab_wide)) {
  addWorksheet(wb, "VL & EID")
  writeData(wb, "VL & EID", lab_wide, headerStyle = hs)
  setColWidths(wb, "VL & EID", cols = 1, widths = 20)
  setColWidths(wb, "VL & EID", cols = 2:ncol(lab_wide), widths = 14)
  setRowHeights(wb, "VL & EID", rows = 1, heights = 60)
  freezePane(wb, "VL & EID", firstActiveRow = 2, firstActiveCol = 2)
}
if (!is.null(sites_out)) {
  addWorksheet(wb, "Testing sites")
  writeData(wb, "Testing sites", sites_out, headerStyle = hs)
  setColWidths(wb, "Testing sites", cols = 1:ncol(sites_out), widths = "auto")
  freezePane(wb, "Testing sites", firstRow = TRUE)
}
if (!is.null(dist_summary)) {
  addWorksheet(wb, "Lab distance summary")
  writeData(wb, "Lab distance summary", dist_summary, headerStyle = hs)
  setColWidths(wb, "Lab distance summary", cols = 1:ncol(dist_summary), widths = "auto")
  freezePane(wb, "Lab distance summary", firstRow = TRUE)
  addWorksheet(wb, "Facility-lab distances")
  writeData(wb, "Facility-lab distances", select(dist_pairs, -shape), headerStyle = hs)
  setColWidths(wb, "Facility-lab distances", cols = 1:(ncol(dist_pairs) - 1), widths = "auto")
  freezePane(wb, "Facility-lab distances", firstRow = TRUE)
}
if (!is.null(bcheck)) {
  addWorksheet(wb, "Boundary check")
  writeData(wb, "Boundary check", bcheck, headerStyle = hs)
  setColWidths(wb, "Boundary check", cols = 1:ncol(bcheck), widths = c(20, 12, 16, 16, 22, 14, 28))
  conditionalFormatting(wb, "Boundary check", cols = ncol(bcheck), rows = 2:(nrow(bcheck) + 1),
                        type = "notContains", rule = "OK", style = createStyle(bgFill = "#F8CBAD"))
  freezePane(wb, "Boundary check", firstRow = TRUE)
}
saveWorkbook(wb, out_xlsx, overwrite = TRUE)
message("Workbook saved: ", normalizePath(out_xlsx))

# ---- 8. PUBLISH TO THE LIVE MAP ----------------------------------------------
if (publish_after) {
  ps <- if (file.exists(publish_script)) publish_script else
          list.files(getwd(), pattern = "^Publish_KHIS_Map_GitHub.*\\.R$", full.names = TRUE)[1]
  if (!is.na(ps) && file.exists(ps)) {
    message("\nPublishing to the live map with ", ps, " ...")
    tryCatch(source(ps, local = new.env(), encoding = "UTF-8"),
             error = function(e) message("  ! Publishing failed: ", conditionMessage(e),
                                         "\n    The map is saved locally; run ", ps, " to retry."))
  } else message("Publish script not found next to this script \u2014 map saved locally only.")
}
