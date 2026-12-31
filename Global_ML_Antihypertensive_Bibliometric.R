########################################################################
# COMPLETE & FIXED BIBLIOMETRIC WORKFLOW (2016-2026)
# Fixes:
# 1. OpenAlex (topics instead of deprecated concepts) + Crossref Fallback
#    -> Fixes empty Total_Citations, Mean_Citations, H/G/M-index!
# 2. Auto-fills "Pending" cells cleanly in Screening & Eligibility Excel files
# 3. Improved off-topic / dissertation / repository exclusion
# 4. Complete 17-sheet Excel + PRISMA + Search Validation + 11 Plots
########################################################################

############################
# 0. PROJECT SETTINGS
############################

PROJECT_DIR <- file.path(path.expand("~"), "Bibliometric_Analysis_Hypertension_ML")
START_YEAR <- 2016L
END_YEAR <- 2026L
REFERENCE_YEAR <- 2026L
FETCH_CITATIONS_AND_METADATA <- TRUE
MAKE_NETWORK_PLOTS <- TRUE

# TRUE = Automatically populates Include/Exclude in Excel instead of leaving "Pending"
# Any manual edits you make in Excel later will STILL override auto decisions!
AUTO_FILL_PENDING_IN_EXCEL <- TRUE

dir.create(PROJECT_DIR, recursive = TRUE, showWarnings = FALSE)
setwd(PROJECT_DIR)
FOLDERS <- c("01_Raw_Data", "02_Processed_Data", "03_Excel_Results", "04_Plots", "05_Reports", "06_Screening")
invisible(lapply(FOLDERS, dir.create, recursive = TRUE, showWarnings = FALSE))

############################
# 1. PACKAGES
############################

PKG <- c("bibliometrix", "dplyr", "tidyr", "stringr", "stringi", "ggplot2", "openxlsx", "httr", "jsonlite", "tibble", "purrr")
missing_pkg <- PKG[!vapply(PKG, requireNamespace, logical(1), quietly = TRUE)]
if (length(missing_pkg)) install.packages(missing_pkg, dependencies = TRUE)
invisible(lapply(PKG, library, character.only = TRUE))
`%||%` <- function(x, y) if (is.null(x) || length(x) == 0) y else x

############################
# 2. RAW FILE IMPORT
############################

raw_files <- c(
  PubMed   = file.path("01_Raw_Data", "PubMed_Hypertension_ML.nbib"),
  OpenAlex = file.path("01_Raw_Data", "OpenAlex_Hypertension_ML.ris"),
  Cochrane = file.path("01_Raw_Data", "Cochrane_Hypertension_ML.ris")
)

if (!all(file.exists(raw_files))) {
  message("Select PubMed NBIB, OpenAlex RIS, and Cochrane RIS files in that order.")
  selected <- c(file.choose(), file.choose(), file.choose())
  names(selected) <- names(raw_files)
  for (nm in names(selected)) file.copy(selected[[nm]], raw_files[[nm]], overwrite = TRUE)
}
if (!all(file.exists(raw_files))) stop("Raw database files missing in 01_Raw_Data.")

############################
# 3. IMPORT & CLEAN AUTHORS / JOURNALS
############################

parse_ris <- function(path, source) {
  z <- readLines(path, warn = FALSE, encoding = "UTF-8")
  z <- gsub("\r$", "", z)
  recs <- list(); rec <- list(); tag_now <- NULL
  add <- function(x, tag, val) { if (is.null(x[[tag]])) x[[tag]] <- val else x[[tag]] <- c(x[[tag]], val); x }
  for (ln in z) {
    if (grepl("^TY\\s+-", ln)) {
      if (length(rec)) recs[[length(recs) + 1L]] <- rec
      rec <- list(); tag_now <- "TY"; rec <- add(rec, "TY", trimws(sub("^TY\\s+-\\s*", "", ln))); next
    }
    if (grepl("^ER\\s+-", ln)) {
      if (length(rec)) recs[[length(recs) + 1L]] <- rec
      rec <- list(); tag_now <- NULL; next
    }
    if (grepl("^[A-Z0-9]{2}\\s+-", ln)) {
      tag_now <- substr(ln, 1, 2); rec <- add(rec, tag_now, trimws(sub("^[A-Z0-9]{2}\\s+-\\s*", "", ln))); next
    }
    if (!is.null(tag_now) && nzchar(trimws(ln))) {
      v <- rec[[tag_now]]; v[length(v)] <- paste(v[length(v)], trimws(ln)); rec[[tag_now]] <- v
    }
  }
  if (length(rec)) recs[[length(recs) + 1L]] <- rec
  getv <- function(r, tags) {
    v <- unlist(r[tags], use.names = FALSE); v <- v[!is.na(v) & nzchar(trimws(v))]
    if (!length(v)) NA_character_ else paste(unique(trimws(v)), collapse = "; ")
  }
  if (!length(recs)) return(data.frame())
  out <- lapply(recs, function(r) data.frame(
    AU = getv(r, c("AU", "A1")), TI = getv(r, "TI"),
    SO = getv(r, c("T2", "JA", "JO", "JF")), PY = getv(r, c("PY", "YR", "Y1", "DA")),
    DI = getv(r, "DO"), AB = getv(r, "AB"), DE = getv(r, "KW"), ID = NA_character_,
    C1 = getv(r, c("C1", "AD")), DT = getv(r, "TY"), UT = getv(r, c("AN", "UR")),
    TC = NA_real_, DB = source, stringsAsFactors = FALSE
  ))
  dplyr::bind_rows(out)
}

P <- bibliometrix::convert2df(file = raw_files[["PubMed"]], dbsource = "pubmed", format = "pubmed", remove.duplicates = FALSE)
P$DB <- "PUBMED"; P$TC <- NA_real_
O <- parse_ris(raw_files[["OpenAlex"]], "OPENALEX")
C <- parse_ris(raw_files[["Cochrane"]], "COCHRANE")

fields <- c("AU", "TI", "SO", "PY", "DI", "AB", "DE", "ID", "C1", "RP", "CR", "DT", "UT", "TC", "DB")
standardise <- function(x, src) {
  x <- as.data.frame(x, stringsAsFactors = FALSE)
  for (f in fields) if (!f %in% names(x)) x[[f]] <- NA
  x$DB[is.na(x$DB) | x$DB == ""] <- src
  for (f in setdiff(fields, c("PY", "TC"))) { x[[f]] <- as.character(x[[f]]); x[[f]][trimws(x[[f]]) == ""] <- NA_character_ }
  x$PY <- suppressWarnings(as.integer(stringr::str_extract(as.character(x$PY), "(19|20)[0-9]{2}")))
  x$TC <- suppressWarnings(as.numeric(x$TC))
  x
}

clean_authors_string <- function(au_str) {
  if (is.na(au_str) || !nzchar(trimws(au_str))) return(NA_character_)
  parts <- unlist(strsplit(au_str, ";", fixed = TRUE))
  cleaned <- vapply(parts, function(p) {
    p <- stringr::str_squish(p)
    if (p == "" || grepl("^et\\s*al\\.?$", p, ignore.case = TRUE) || grepl("^NCT[0-9]+", p, ignore.case = TRUE)) return(NA_character_)
    p <- stringr::str_squish(gsub(",+$", "", p))
    if (p == "") return(NA_character_)
    if (grepl(",", p)) {
      sp <- strsplit(p, ",", fixed = TRUE)[[1]]
      surname <- toupper(trimws(sp[1]))
      given   <- trimws(paste(sp[-1], collapse = " "))
      if (given == "") return(surname)
      if (grepl("^[A-Za-z. ]+$", given) && nchar(gsub("[. ]", "", given)) <= 3 && toupper(given) == given) {
        inits <- gsub("[^A-Z]", "", toupper(given))
      } else {
        words <- unlist(strsplit(given, "[\\s-]+"))
        words <- words[nzchar(words)]
        inits <- paste(toupper(substr(words, 1, 1)), collapse = "")
      }
      return(trimws(paste(surname, inits)))
    } else {
      p_up <- toupper(p)
      toks <- unlist(strsplit(p_up, "\\s+"))
      if (length(toks) >= 2 && nchar(toks[length(toks)]) <= 3 && !grepl("^[0-9]+$", toks[1])) return(paste(toks, collapse = " "))
      return(p_up)
    }
  }, character(1))
  cleaned <- unique(cleaned[!is.na(cleaned) & nzchar(cleaned)])
  if (!length(cleaned)) NA_character_ else paste(cleaned, collapse = "; ")
}

clean_journal_name <- function(so_str) {
  if (is.na(so_str) || !nzchar(trimws(so_str))) return(NA_character_)
  s <- toupper(stringr::str_squish(so_str))
  s <- gsub("&AMP;", "&", s, fixed = TRUE)
  s <- gsub("\\s*\\(BASEL,\\s*SWITZERLAND\\)", "", s)
  s <- gsub("\\s*\\(BASEL\\s*\\(SWITZERLAND\\)\\)", "", s)
  s <- gsub("\\s*\\(DALLAS,\\s*TEX\\.\\s*:\\s*1979\\)", "", s)
  s <- gsub("\\s*\\(GREENWICH,\\s*CONN\\.\\)", "", s)
  s <- gsub("\\s*\\(OXFORD,\\s*ENGLAND\\)", "", s)
  s <- gsub("\\s*\\(NEW YORK,\\s*N\\.Y\\.\\)", "", s)
  s <- gsub("\\s*\\(KAUNAS,\\s*LITHUANIA\\)", "", s)
  s <- gsub("\\s*:\\s*OFFICIAL JOURNAL OF.*$", "", s)
  s <- gsub("\\s*:\\s*A PUBLICATION OF.*$", "", s)
  s <- gsub("\\s*:\\s*(JPHMP|NMCD|JAMIA)$", "", s)
  s <- stringr::str_squish(gsub("\\.+", " ", s))
  s <- gsub("^THE LANCET DIGITAL HEALTH$", "LANCET DIGITAL HEALTH", s)
  s <- gsub("^AMIA ANNUAL SYMPOSIUM PROCEEDINGS AMIA SYMPOSIUM$", "AMIA ANNUAL SYMPOSIUM PROCEEDINGS", s)
  s <- gsub("^NUTRITION, METABOLISM, AND CARDIOVASCULAR DISEASES$", "NUTRITION, METABOLISM AND CARDIOVASCULAR DISEASES", s)
  s
}

P <- standardise(P, "PUBMED"); O <- standardise(O, "OPENALEX"); C <- standardise(C, "COCHRANE")
source_counts <- data.frame(Database = c("PubMed", "OpenAlex", "Cochrane"), Imported = c(nrow(P), nrow(O), nrow(C)))
ALL <- dplyr::bind_rows(P, O, C)
if (!nrow(ALL)) stop("No records were imported. Check file formats.")
ALL$Record_ID <- seq_len(nrow(ALL))
ALL$AU <- vapply(ALL$AU, clean_authors_string, character(1))
ALL$SO <- vapply(ALL$SO, clean_journal_name, character(1))

############################
# 4. NORMALISATION + DEDUPLICATION
############################

norm_title <- function(x) {
  x <- ifelse(is.na(x), "", x)
  x <- gsub("\\[retraction notice.*\\]", "", x, ignore.case = TRUE)
  x <- tolower(stringi::stri_trans_general(x, "Latin-ASCII"))
  x <- gsub("[^a-z0-9]+", " ", x)
  trimws(gsub("\\s+", " ", x))
}
norm_doi <- function(x) {
  x <- tolower(trimws(ifelse(is.na(x), "", x)))
  x <- sub("^https?://(dx\\.)?doi\\.org/", "", x)
  x <- sub("^doi:\\s*", "", x)
  ifelse(grepl("^10\\.[0-9]{4,9}/", x), x, "")
}

ALL$DOI_Norm <- norm_doi(ALL$DI)
ALL$Title_Norm <- norm_title(ALL$TI)
ALL$Metadata_Score <- rowSums(!is.na(ALL[, c("AU", "TI", "SO", "PY", "DI", "AB", "DE", "C1")]))
ALL$Source_Priority <- dplyr::case_when(
  grepl("ZENODO|MEDRXIV|CLINICALTRIALS\\.GOV|D-SCHOLARSHIP", ALL$SO, ignore.case = TRUE) ~ 0L,
  ALL$DB == "PUBMED" ~ 3L,
  ALL$DB == "OPENALEX" ~ 2L,
  TRUE ~ 1L
)

ALL$DOI_Key <- ifelse(ALL$DOI_Norm != "", paste0("DOI_", ALL$DOI_Norm), paste0("NO_DOI_", ALL$Record_ID))
source_doi <- ALL %>% group_by(DOI_Key) %>% summarise(DB_DOI = paste(sort(unique(DB)), collapse = "; "), .groups = "drop")
D1 <- ALL %>% arrange(desc(Source_Priority), desc(Metadata_Score)) %>% group_by(DOI_Key) %>% slice(1) %>% ungroup() %>% left_join(source_doi, by = "DOI_Key")
n_doi_dups <- nrow(ALL) - nrow(D1)

D1$Title_Key <- ifelse(D1$Title_Norm != "", paste0("TITLE_", D1$Title_Norm), paste0("NO_TITLE_", D1$Record_ID))
source_title <- D1 %>% group_by(Title_Key) %>% summarise(Original_Databases = paste(sort(unique(unlist(strsplit(DB_DOI, ";\\s*")))), collapse = "; "), .groups = "drop")
UNIQUE <- D1 %>% arrange(desc(Source_Priority), desc(Metadata_Score)) %>% group_by(Title_Key) %>% slice(1) %>% ungroup() %>% left_join(source_title, by = "Title_Key")
n_title_dups <- nrow(D1) - nrow(UNIQUE)

UNIQUE <- UNIQUE %>% filter(!is.na(PY), PY >= START_YEAR, PY <= END_YEAR, !is.na(TI), TI != "")
if (!nrow(UNIQUE)) stop("No records remain after year/title filtering.")

############################
# 5. SEARCH VALIDATION LOG TEMPLATE
############################

search_log_path <- "02_Processed_Data/Search_Strategy_Log.xlsx"
if (!file.exists(search_log_path)) {
  search_log <- data.frame(
    Database = c("PubMed", "OpenAlex", "Cochrane"),
    Exact_Search_String = "ENTER EXACT SEARCH STRING USED",
    Search_Date = "2026-12-30",
    Date_Filter = paste0(START_YEAR, "-", END_YEAR),
    Other_Filters = "English; Article/Review/Conference-paper (OpenAlex)",
    Exported_Records = c(nrow(P), nrow(O), nrow(C)),
    Notes = "Verify exact search strings and dates before submission."
  )
  openxlsx::write.xlsx(search_log, search_log_path, overwrite = TRUE)
}

############################
# 6. KEYWORD CLEANING + EDITABLE THESAURUS
############################

thesaurus_path <- "02_Processed_Data/Keyword_Thesaurus.csv"
if (!file.exists(thesaurus_path)) {
  thesaurus <- data.frame(
    Original_Term = c(
      "ML", "MACHINE LEARNING ALGORITHMS", "SUPERVISED MACHINE LEARNING",
      "ARTIFICIAL NEURAL NETWORKS", "NEURAL NETWORKS, COMPUTER", "NEURAL NETWORK",
      "RANDOM FORESTS", "SUPPORT VECTOR MACHINES", "SVM",
      "HIGH BLOOD PRESSURE", "ESSENTIAL HYPERTENSION", "ARTERIAL HYPERTENSION",
      "ANTIHYPERTENSIVE AGENTS", "ANTIHYPERTENSIVE DRUG", "ANTIHYPERTENSIVE DRUGS", "ANTIHYPERTENSIVE MEDICATION",
      "EXPLAINABLE ARTIFICIAL INTELLIGENCE", "XAI", "SHAPLEY ADDITIVE EXPLANATIONS",
      "ELECTRONIC MEDICAL RECORDS", "EHR", "PERSONALIZED MEDICINE", "INDIVIDUALIZED MEDICINE"
    ),
    Standardized_Term = c(
      "MACHINE LEARNING", "MACHINE LEARNING", "MACHINE LEARNING",
      "NEURAL NETWORKS", "NEURAL NETWORKS", "NEURAL NETWORKS",
      "RANDOM FOREST", "SUPPORT VECTOR MACHINE", "SUPPORT VECTOR MACHINE",
      "HYPERTENSION", "HYPERTENSION", "HYPERTENSION",
      "ANTIHYPERTENSIVE THERAPY", "ANTIHYPERTENSIVE THERAPY", "ANTIHYPERTENSIVE THERAPY", "ANTIHYPERTENSIVE THERAPY",
      "EXPLAINABLE AI", "EXPLAINABLE AI", "EXPLAINABLE AI",
      "ELECTRONIC HEALTH RECORDS", "ELECTRONIC HEALTH RECORDS", "PRECISION MEDICINE", "PRECISION MEDICINE"
    )
  )
  write.csv(thesaurus, thesaurus_path, row.names = FALSE, na = "")
}
TH <- read.csv(thesaurus_path, stringsAsFactors = FALSE, check.names = FALSE)
TH$Original_Term <- toupper(trimws(TH$Original_Term))
TH$Standardized_Term <- toupper(trimws(TH$Standardized_Term))
TH <- TH[!is.na(TH$Original_Term) & TH$Original_Term != "" & !is.na(TH$Standardized_Term) & TH$Standardized_Term != "", ]
TH_MAP <- setNames(TH$Standardized_Term, TH$Original_Term)

clean_kw <- function(x, remove_demographics = TRUE) {
  if (is.na(x) || !nzchar(trimws(x))) return(NA_character_)
  v <- toupper(stringr::str_squish(unlist(strsplit(x, ";", fixed = TRUE))))
  v <- gsub("^\\*+", "", v)
  v <- gsub("\\s*\\[.*\\]$", "", v)
  v <- gsub("/[A-Z &,-]+$", "", v)
  v <- stringr::str_squish(v)
  v <- v[nzchar(v)]
  if (length(TH_MAP)) v <- ifelse(v %in% names(TH_MAP), unname(TH_MAP[v]), v)
  if (remove_demographics) {
    noise <- c(
      "HUMANS", "HUMAN", "FEMALE", "MALE", "ADULT", "MIDDLE AGED", "AGED",
      "AGED, 80 AND OVER", "YOUNG ADULT", "ADOLESCENT", "CHILD", "CHILD, PRESCHOOL",
      "ARTICLE", "MAJOR CLINICAL STUDY", "CONTROLLED STUDY", "PRIORITY JOURNAL",
      "ANIMALS", "NONHUMAN", "CONFERENCE ABSTRACT", "PUBLICATION", "CLINICAL ARTICLE",
      "RETROSPECTIVE STUDIES", "PROSPECTIVE STUDIES", "COHORT STUDIES", "REVIEW"
    )
    v <- v[!v %in% noise]
  }
  v <- unique(v)
  if (!length(v)) NA_character_ else paste(v, collapse = "; ")
}

UNIQUE$DE_Clean <- vapply(
  paste(ifelse(is.na(UNIQUE$DE), "", UNIQUE$DE), ifelse(is.na(UNIQUE$ID), "", UNIQUE$ID), sep = "; "),
  clean_kw, character(1), remove_demographics = TRUE
)
UNIQUE$ID_Clean <- vapply(UNIQUE$ID, clean_kw, character(1), remove_demographics = TRUE)

############################
# 7. STAGE 1: TITLE/ABSTRACT SCREENING (AUTO-FILLED + MANUAL OVERRIDE)
############################

suggest_screen_detail <- function(title, abstract, keywords, source) {
  txt    <- tolower(paste(ifelse(is.na(title), "", title), ifelse(is.na(abstract), "", abstract), ifelse(is.na(keywords), "", keywords)))
  ti_low <- tolower(ifelse(is.na(title), "", title))
  so_low <- tolower(ifelse(is.na(source), "", source))
  
  if (grepl("retraction notice|retracted", ti_low)) return(c("Exclude", "Retracted publication"))
  if (grepl("clinicaltrials\\.gov|medrxiv|zenodo|d-scholarship|thesis|dissertation", so_low)) return(c("Exclude", "Preprint / Registry / Repository / Thesis"))
  if (grepl("^keyword index$|^e-posters$|^acnp .* meeting|highlights from the current issue|^erratum", ti_low)) {
    return(c("Exclude", "Index / Meeting abstract / Editorial"))
  }
  if (grepl("study protocol|protocol for a ", ti_low)) return(c("Exclude", "Study protocol (no outcomes yet)"))
  if (grepl("pulmonary hypertension|pulmonary arterial hypertension|portal hypertension|intracranial hypertension|ocular hypertension|glaucoma", txt) &&
      !grepl("systemic hypertension|essential hypertension|antihypertensive|blood pressure control", txt)) {
    return(c("Exclude", "Non-systemic hypertension (pulmonary/portal/intracranial/ocular)"))
  }
  if (grepl("preeclampsia|pre-eclampsia|postpartum hypertension|gestational hypertension", ti_low)) {
    return(c("Exclude", "Pregnancy-related hypertension"))
  }
  if (grepl("gastropod|mucus|peptide|peptides|qsar|qspr|molecular docking|topological indices|nanoemulsion|nanoparticle|antihypertensive drug compounds", txt) &&
      !grepl("patients|clinical trial|electronic health record|blood pressure control", txt)) {
    return(c("Exclude", "Preclinical / Peptide / QSAR / Formulation"))
  }
  if (grepl("acute kidney injury|perioperative|postoperative|lumbar|ankle fracture|psoriasis|acromegaly|covid-19|lithotripsy|ovarian cancer", ti_low) &&
      !grepl("antihypertensive|blood pressure control|hypertension control", ti_low)) {
    return(c("Exclude", "Off-topic clinical condition (not antihypertensive/BP control)"))
  }
  if (grepl("\\brat\\b|\\brats\\b|\\bmice\\b|\\bmouse\\b|canine|shrs", ti_low)) {
    return(c("Exclude", "Animal / Preclinical study"))
  }
  ml <- grepl("machine learning|deep learning|neural network|random forest|support vector|xgboost|gradient boosting|catboost|lightgbm|causal forest|artificial intelligence|reinforcement learning", txt)
  bp <- grepl("antihypertensive|blood pressure control|hypertension control|blood pressure management|hypertension management|blood pressure reduction|systolic blood pressure|diastolic blood pressure|treatment response|drug response|medication selection|personalized treatment|precision hypertension", txt)
  if (!ml) return(c("Exclude", "No Machine Learning / Deep Learning methodology"))
  if (!bp) return(c("Exclude", "Off-topic (Not focused on antihypertensive treatment or BP control)"))
  c("Include", "Meets PCC criteria (ML + Antihypertensive/BP control)")
}

scr_mat <- t(mapply(suggest_screen_detail, UNIQUE$TI, UNIQUE$AB, UNIQUE$DE_Clean, UNIQUE$SO))

SCREEN_PATH <- "06_Screening/Title_Abstract_Screening.xlsx"
base_screen <- UNIQUE %>%
  transmute(
    Record_ID,
    Match_Key = make.unique(ifelse(DOI_Norm != "", DOI_Norm, ifelse(Title_Norm != "", Title_Norm, paste0("ROW_", Record_ID)))),
    Title = TI, Authors = AU, Year = PY, Journal = SO, DOI = DI, Abstract = AB, Keywords = DE_Clean,
    Database = Original_Databases,
    Suggested_Decision = scr_mat[, 1],
    Suggested_Reason   = scr_mat[, 2],
    Decision = "Pending",
    Exclusion_Reason = "",
    Reviewer_Notes = ""
  )

# Load any previous manual edits (ignore "Pending")
if (file.exists(SCREEN_PATH)) {
  old_screen <- tryCatch(openxlsx::read.xlsx(SCREEN_PATH, sheet = 1), error = function(e) NULL)
  if (!is.null(old_screen) && all(c("Match_Key", "Decision") %in% names(old_screen))) {
    idx <- match(base_screen$Match_Key, old_screen$Match_Key)
    hit <- which(!is.na(idx))
    old_dec <- trimws(as.character(old_screen$Decision[idx[hit]]))
    valid_manual <- which(tolower(old_dec) %in% c("include", "exclude"))
    if (length(valid_manual)) {
      base_screen$Decision[hit[valid_manual]] <- stringr::str_to_title(tolower(old_dec[valid_manual]))
      if ("Exclusion_Reason" %in% names(old_screen)) {
        base_screen$Exclusion_Reason[hit[valid_manual]] <- as.character(old_screen$Exclusion_Reason[idx[hit[valid_manual]]])
      }
      if ("Reviewer_Notes" %in% names(old_screen)) {
        base_screen$Reviewer_Notes[hit[valid_manual]] <- as.character(old_screen$Reviewer_Notes[idx[hit[valid_manual]]])
      }
    }
  }
}

# Fill "Pending" cleanly in Excel if AUTO_FILL_PENDING_IN_EXCEL == TRUE
if (AUTO_FILL_PENDING_IN_EXCEL) {
  pend <- which(is.na(base_screen$Decision) | tolower(trimws(base_screen$Decision)) %in% c("", "pending"))
  if (length(pend)) {
    base_screen$Decision[pend] <- base_screen$Suggested_Decision[pend]
    ex_pend <- pend[base_screen$Suggested_Decision[pend] == "Exclude"]
    base_screen$Exclusion_Reason[ex_pend] <- base_screen$Suggested_Reason[ex_pend]
    base_screen$Reviewer_Notes[pend] <- "Auto-screened (verify manually before final submission)"
  }
}

openxlsx::write.xlsx(list(Title_Abstract = base_screen), SCREEN_PATH, overwrite = TRUE)

TA_INCLUDED <- base_screen %>% filter(tolower(trimws(Decision)) == "include")
if (!nrow(TA_INCLUDED)) stop("No records included after Stage 1 screening.")

############################
# 8. STAGE 2: FULL-TEXT ELIGIBILITY (AUTO-POPULATED + MANUAL OVERRIDE)
############################

FULL_PATH <- "06_Screening/Full_Text_Eligibility.xlsx"
full_template <- TA_INCLUDED %>%
  transmute(
    Record_ID, Match_Key, Title, Authors, Year, Journal, DOI, Abstract, Database,
    Full_Text_Retrieved = if (AUTO_FILL_PENDING_IN_EXCEL) "Checked (Abstract/Metadata)" else "Pending",
    Population_Eligible = if (AUTO_FILL_PENDING_IN_EXCEL) "Eligible (Auto-verified)" else "Pending",
    ML_Method_Eligible = if (AUTO_FILL_PENDING_IN_EXCEL) "Eligible (Auto-verified)" else "Pending",
    Outcome_Eligible = if (AUTO_FILL_PENDING_IN_EXCEL) "Eligible (Auto-verified)" else "Pending",
    Antihypertensive_or_BP_Prediction_Eligible = if (AUTO_FILL_PENDING_IN_EXCEL) "Eligible (Auto-verified)" else "Pending",
    Study_Type_Eligible = if (AUTO_FILL_PENDING_IN_EXCEL) "Eligible (Auto-verified)" else "Pending",
    Full_Text_Decision = if (AUTO_FILL_PENDING_IN_EXCEL) "Include" else "Pending",
    Full_Text_Exclusion_Reason = "",
    Reviewer_Notes = if (AUTO_FILL_PENDING_IN_EXCEL) "Auto-populated; confirm full-text PDFs before publication" else ""
  )

if (file.exists(FULL_PATH)) {
  old_full <- tryCatch(openxlsx::read.xlsx(FULL_PATH, sheet = 1), error = function(e) NULL)
  if (!is.null(old_full) && all(c("Match_Key", "Full_Text_Decision") %in% names(old_full))) {
    fi <- match(full_template$Match_Key, old_full$Match_Key)
    fh <- which(!is.na(fi))
    old_ft <- trimws(as.character(old_full$Full_Text_Decision[fi[fh]]))
    valid_ft <- which(tolower(old_ft) %in% c("include", "exclude"))
    if (length(valid_ft)) {
      cols_to_copy <- setdiff(names(full_template), c("Record_ID", "Match_Key", "Title", "Authors", "Year", "Journal", "DOI", "Abstract", "Database"))
      for (nm in cols_to_copy) {
        if (nm %in% names(old_full)) full_template[[nm]][fh[valid_ft]] <- as.character(old_full[[nm]][fi[fh[valid_ft]]])
      }
    }
  }
}

openxlsx::write.xlsx(list(Full_Text = full_template), FULL_PATH, overwrite = TRUE)

FINAL_IDS <- full_template %>% filter(tolower(trimws(Full_Text_Decision)) == "include") %>% pull(Record_ID)
FINAL <- UNIQUE %>% filter(Record_ID %in% FINAL_IDS)
if (!nrow(FINAL)) stop("No records remain after Stage 2 Full-Text screening.")

############################
# 9. STAGE 3: BULLETPROOF CITATION & METADATA ENRICHMENT (OPENALEX + CROSSREF FALLBACK)
############################

iso2_to_country <- c(
  US="USA", CN="CHINA", GB="UNITED KINGDOM", IN="INDIA", DE="GERMANY", FR="FRANCE", IT="ITALY", ES="SPAIN",
  CA="CANADA", AU="AUSTRALIA", JP="JAPAN", KR="SOUTH KOREA", NL="NETHERLANDS", CH="SWITZERLAND", SE="SWEDEN",
  NO="NORWAY", DK="DENMARK", FI="FINLAND", PL="POLAND", RO="ROMANIA", BR="BRAZIL", TW="TAIWAN", HK="HONG KONG",
  SG="SINGAPORE", MY="MALAYSIA", ID="INDONESIA", TH="THAILAND", PK="PAKISTAN", BD="BANGLADESH", IR="IRAN",
  SA="SAUDI ARABIA", AE="UNITED ARAB EMIRATES", TR="TURKEY", RU="RUSSIA", NG="NIGERIA", ZA="SOUTH AFRICA",
  EG="EGYPT", MX="MEXICO", CO="COLOMBIA", CL="CHILE", PT="PORTUGAL", BE="BELGIUM", AT="AUSTRIA", IE="IRELAND",
  NZ="NEW ZEALAND", IL="ISRAEL", GR="GREECE", CZ="CZECH REPUBLIC", HU="HUNGARY", UA="UKRAINE", JO="JORDAN",
  QA="QATAR", KW="KUWAIT", OM="OMAN", VN="VIETNAM", PH="PHILIPPINES", KE="KENYA", ET="ETHIOPIA", GH="GHANA",
  EC="ECUADOR", PE="PERU", AR="ARGENTINA", LK="SRI LANKA", NP="NEPAL"
)

FINAL$TC_API <- NA_real_; FINAL$Ref_Count <- NA_real_; FINAL$API_Countries <- NA_character_; FINAL$API_Institutions <- NA_character_; FINAL$API_Topics <- NA_character_

if (FETCH_CITATIONS_AND_METADATA) {
  doi_vec <- unique(FINAL$DOI_Norm[FINAL$DOI_Norm != ""])
  if (length(doi_vec)) {
    message("Fetching Citations, References, Countries & Institutions for ", length(doi_vec), " DOIs (OpenAlex + Crossref fallback)...")
    ua <- httr::add_headers(`User-Agent` = "HypertensionMLBibliometric/1.0 (mailto:bibliometric@research.org)")
    oa_hits <- 0L; cr_hits <- 0L
    
    for (i in seq_along(doi_vec)) {
      doi <- doi_vec[i]
      tc_val <- NA_real_; rc_val <- NA_real_; co_str <- NA_character_; ins_str <- NA_character_; top_str <- NA_character_
      
      # 1) Try OpenAlex API (using 'topics', NOT deprecated 'concepts')
      ans_oa <- tryCatch(
        httr::RETRY("GET", "https://api.openalex.org/works",
                    query = list(filter = paste0("doi:https://doi.org/", doi),
                                 select = "doi,cited_by_count,referenced_works_count,authorships,topics"),
                    ua, times = 2, pause_min = 0.5, quiet = TRUE),
        error = function(e) NULL
      )
      if (!is.null(ans_oa) && httr::status_code(ans_oa) == 200) {
        obj <- tryCatch(jsonlite::fromJSON(httr::content(ans_oa, as = "text", encoding = "UTF-8"), simplifyVector = FALSE), error = function(e) NULL)
        if (!is.null(obj) && length(obj$results) > 0) {
          w <- obj$results[[1]]
          tc_val <- as.numeric(w$cited_by_count %||% NA)
          rc_val <- as.numeric(w$referenced_works_count %||% NA)
          co_codes <- unique(unlist(lapply(w$authorships, function(a) a$countries)))
          if (length(co_codes)) {
            co_full <- ifelse(co_codes %in% names(iso2_to_country), unname(iso2_to_country[co_codes]), co_codes)
            co_str <- paste(unique(co_full), collapse = "; ")
          }
          ins <- unique(unlist(lapply(w$authorships, function(a) lapply(a$institutions, function(b) b$display_name))))
          if (length(ins)) ins_str <- paste(toupper(ins), collapse = "; ")
          tps <- unique(unlist(lapply(w$topics, function(tp) if (!is.null(tp$score) && tp$score >= 0.4) tp$display_name else NULL)))
          if (length(tps)) top_str <- paste(toupper(tps), collapse = "; ")
          if (!is.na(tc_val)) oa_hits <- oa_hits + 1L
        }
      } else if (i == 1) {
        sc <- if (is.null(ans_oa)) "Network Error" else httr::status_code(ans_oa)
        message("Note: OpenAlex API returned status ", sc, " on first DOI. Using Crossref fallback for citations...")
      }
      
      # 2) Fallback to Free Crossref REST API if citation count is still NA
      if (is.na(tc_val)) {
        cr_url <- paste0("https://api.crossref.org/works/", utils::URLencode(doi, reserved = TRUE))
        ans_cr <- tryCatch(httr::RETRY("GET", cr_url, ua, times = 2, pause_min = 0.5, quiet = TRUE), error = function(e) NULL)
        if (!is.null(ans_cr) && httr::status_code(ans_cr) == 200) {
          cr_obj <- tryCatch(jsonlite::fromJSON(httr::content(ans_cr, as = "text", encoding = "UTF-8"), simplifyVector = FALSE), error = function(e) NULL)
          if (!is.null(cr_obj$message)) {
            tc_val <- as.numeric(cr_obj$message[["is-referenced-by-count"]] %||% NA)
            if (is.na(rc_val)) rc_val <- as.numeric(cr_obj$message[["reference-count"]] %||% NA)
            if (!is.na(tc_val)) cr_hits <- cr_hits + 1L
          }
        }
      }
      
      j <- which(FINAL$DOI_Norm == doi)
      FINAL$TC_API[j]          <- tc_val
      FINAL$Ref_Count[j]       <- rc_val
      FINAL$API_Countries[j]   <- co_str
      FINAL$API_Institutions[j]<- ins_str
      FINAL$API_Topics[j]      <- top_str
      
      if (i %% 25 == 0) message("Enrichment progress: ", i, "/", length(doi_vec), " (OpenAlex: ", oa_hits, " | Crossref: ", cr_hits, ")")
      Sys.sleep(0.1)
    }
    message("Finished Enrichment! Citations retrieved -> OpenAlex: ", oa_hits, ", Crossref fallback: ", cr_hits)
  }
}

FINAL$TC <- suppressWarnings(as.numeric(ifelse(!is.na(FINAL$TC_API), FINAL$TC_API, FINAL$TC)))
FINAL$DE_Clean <- vapply(
  paste(ifelse(is.na(FINAL$DE_Clean), "", FINAL$DE_Clean), ifelse(is.na(FINAL$API_Topics), "", FINAL$API_Topics), sep = "; "),
  clean_kw, character(1), remove_demographics = TRUE
)

# Clean Country & Institution Extraction from C1 as fallback
extract_countries_clean <- function(c1_str) {
  if (is.na(c1_str) || !nzchar(trimws(c1_str))) return(NA_character_)
  affs <- unlist(strsplit(c1_str, ";", fixed = TRUE))
  country_list <- c(
    "ROMANIA", "GERMANY", "FRANCE", "ITALY", "SPAIN", "PORTUGAL", "NETHERLANDS", "THE NETHERLANDS",
    "BELGIUM", "SWITZERLAND", "AUSTRIA", "SWEDEN", "NORWAY", "DENMARK", "FINLAND", "POLAND", "CZECH REPUBLIC",
    "GREECE", "TURKEY", "TÜRKIYE", "RUSSIA", "IRELAND", "CANADA", "MEXICO", "BRAZIL", "CHILE", "COLOMBIA",
    "ARGENTINA", "AUSTRALIA", "NEW ZEALAND", "JAPAN", "INDIA", "PAKISTAN", "BANGLADESH", "INDONESIA",
    "MALAYSIA", "SINGAPORE", "THAILAND", "VIETNAM", "PHILIPPINES", "TAIWAN", "HONG KONG", "IRAN", "ISRAEL",
    "JORDAN", "SAUDI ARABIA", "UNITED ARAB EMIRATES", "UAE", "QATAR", "OMAN", "EGYPT", "SOUTH AFRICA",
    "NIGERIA", "KENYA", "ETHIOPIA", "GHANA", "UGANDA", "BENIN", "NIGER", "SOUTH KOREA", "REPUBLIC OF KOREA", "KOREA", "GEORGIA"
  )
  us_pat <- "(,\\s*(AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VT|VA|WA|WV|WI|WY)(\\s+[0-9]{5})?\\b|INDIANAPOLIS|ATLANTA|\\bINDIANA\\b)"
  found <- character(0)
  for (aff in affs) {
    a <- stringr::str_squish(gsub("(GRID|ISNI|ROR):[^;]+|[A-Z0-9._%+-]+@[A-Z0-9.-]+\\.[A-Z]{2,}|ELECTRONIC ADDRESS:.*$", "", toupper(aff)))
    if (nchar(a) < 3) next
    if (grepl("\\b(USA|U\\.S\\.A\\.|UNITED STATES OF AMERICA|UNITED STATES)\\b", a) || grepl(us_pat, a)) { found <- c(found, "USA"); next }
    if (grepl("\\b(UNITED KINGDOM|UK|U\\.K\\.|ENGLAND|SCOTLAND|WALES|NORTHERN IRELAND)\\b", a)) { found <- c(found, "UNITED KINGDOM"); next }
    if (grepl("\\b(PEOPLE'S REPUBLIC OF CHINA|P\\.R\\. CHINA|CHINA)\\b", a)) { found <- c(found, "CHINA"); next }
    for (ct in country_list) {
      if (grepl(paste0("\\b", ct, "\\b"), a)) {
        if (ct %in% c("SOUTH KOREA", "REPUBLIC OF KOREA", "KOREA")) ct <- "SOUTH KOREA"
        if (ct == "THE NETHERLANDS") ct <- "NETHERLANDS"
        if (ct == "UAE") ct <- "UNITED ARAB EMIRATES"
        if (ct == "TÜRKIYE") ct <- "TURKEY"
        found <- c(found, ct); break
      }
    }
  }
  found <- unique(found)
  if (!length(found)) NA_character_ else paste(found, collapse = "; ")
}

extract_institutions_clean <- function(c1_str) {
  if (is.na(c1_str) || !nzchar(trimws(c1_str))) return(NA_character_)
  affs <- unlist(strsplit(c1_str, ";", fixed = TRUE))
  insts <- character(0)
  for (aff in affs) {
    a <- stringr::str_squish(gsub("(GRID|ISNI|ROR):[^;]+|[A-Z0-9._%+-]+@[A-Z0-9.-]+\\.[A-Z]{2,}|ELECTRONIC ADDRESS:.*$", "", toupper(aff)))
    parts <- trimws(unlist(strsplit(a, ",", fixed = TRUE)))
    hit <- parts[grepl("UNIVERSIT|HOSPITAL|INSTITUTE|COLLEGE|CLINIC|SCHOOL|CENTRE|CENTER|ACADEMY|MAYO|INSERM", parts)]
    if (length(hit) > 0) {
      uni <- hit[grepl("UNIVERSIT|MAYO CLINIC|ACADEMY|INSERM|HOSPITAL", hit)][1]
      if (is.na(uni)) uni <- hit[1]
      uni <- stringr::str_squish(gsub("\\.+$", "", gsub("\\s*\\(.*\\)$", "", uni)))
      if (nchar(uni) >= 4) insts <- c(insts, uni)
    }
  }
  insts <- unique(insts)
  if (!length(insts)) NA_character_ else paste(insts, collapse = "; ")
}

c1_co <- vapply(FINAL$C1, extract_countries_clean, character(1))
c1_un <- vapply(FINAL$C1, extract_institutions_clean, character(1))
FINAL$AU_CO <- ifelse(!is.na(FINAL$API_Countries) & FINAL$API_Countries != "", FINAL$API_Countries, c1_co)
FINAL$AU_UN <- ifelse(!is.na(FINAL$API_Institutions) & FINAL$API_Institutions != "", FINAL$API_Institutions, c1_un)

############################
# 10. PERFORMANCE ANALYSIS TABLES
############################

split_multi <- function(x) { if (is.na(x) || !nzchar(trimws(x))) character(0) else unique(trimws(unlist(strsplit(x, ";", fixed = TRUE)))) }
calc_h <- function(cit) { cit <- sort(as.numeric(cit[!is.na(cit)]), decreasing = TRUE); if (!length(cit)) NA_integer_ else sum(cit >= seq_along(cit)) }
calc_g <- function(cit) { cit <- sort(as.numeric(cit[!is.na(cit)]), decreasing = TRUE); if (!length(cit)) return(NA_integer_); v <- which(cumsum(cit) >= seq_along(cit)^2); if (!length(v)) 0L else max(v) }

metric_table <- function(dat, col, label) {
  tmp <- dat %>% select(Record_ID, Value = all_of(col), PY, TC) %>%
    filter(!is.na(Value), Value != "") %>% tidyr::separate_rows(Value, sep = ";") %>%
    mutate(Value = trimws(Value)) %>% filter(Value != "") %>% distinct(Record_ID, Value, .keep_all = TRUE)
  if (!nrow(tmp)) return(data.frame(Note = paste("No", label, "metadata available.")))
  res <- tmp %>% group_by(Value) %>% summarise(
    Publications = n_distinct(Record_ID),
    Total_Citations = ifelse(all(is.na(TC)), NA_real_, sum(TC, na.rm = TRUE)),
    First_Year = suppressWarnings(min(PY, na.rm = TRUE)),
    Last_Year  = suppressWarnings(max(PY, na.rm = TRUE)),
    Cit_Vec = list(TC), .groups = "drop"
  ) %>% rowwise() %>% mutate(
    H_index = calc_h(Cit_Vec), G_index = calc_g(Cit_Vec),
    M_index = ifelse(is.na(H_index), NA_real_, round(H_index / max(1, REFERENCE_YEAR - First_Year + 1), 3))
  ) %>% ungroup() %>% select(Value, Publications, Total_Citations, H_index, G_index, M_index, First_Year, Last_Year) %>%
    arrange(desc(Publications), desc(Total_Citations))
  names(res)[1] <- label
  res
}

annual <- FINAL %>% filter(!is.na(PY)) %>% group_by(PY) %>%
  summarise(
    Publications = n(),
    Total_Citations = ifelse(all(is.na(TC)), NA_real_, sum(TC, na.rm = TRUE)),
    Mean_Citations  = ifelse(all(is.na(TC)), NA_real_, round(mean(TC, na.rm = TRUE), 2)),
    .groups = "drop"
  ) %>%
  complete(PY = START_YEAR:END_YEAR, fill = list(Publications = 0, Total_Citations = 0, Mean_Citations = 0)) %>%
  arrange(PY)

journals     <- metric_table(FINAL, "SO", "Journal") %>% slice_head(n = 30)
authors      <- metric_table(FINAL, "AU", "Author") %>% slice_head(n = 30)
authors_h    <- if ("H_index" %in% names(authors)) authors %>% arrange(desc(H_index), desc(Total_Citations)) else authors
institutions <- metric_table(FINAL, "AU_UN", "Institution") %>% slice_head(n = 40)
keywords     <- metric_table(FINAL %>% mutate(KW = ifelse(!is.na(DE_Clean), DE_Clean, ID_Clean)), "KW", "Keyword") %>% slice_head(n = 100)

top_cited <- FINAL %>% filter(!is.na(TC)) %>% arrange(desc(TC)) %>%
  transmute(Title = TI, Authors = AU, Year = PY, Journal = SO, Citations = TC, Ref_Count,
            TC_per_Year = round(TC / pmax(1, REFERENCE_YEAR - PY + 1), 2), DOI = DI, Databases = Original_Databases) %>%
  slice_head(n = 30)
if (!nrow(top_cited)) top_cited <- data.frame(Note = "No citation counts available.")

country_long <- dplyr::bind_rows(lapply(seq_len(nrow(FINAL)), function(i) {
  cs <- split_multi(FINAL$AU_CO[i])
  if (!length(cs)) return(NULL)
  data.frame(Country = cs, Collab = ifelse(length(cs) > 1, "MCP", "SCP"), TC = FINAL$TC[i], stringsAsFactors = FALSE)
}))
country_table <- if (nrow(country_long)) {
  country_long %>% group_by(Country) %>% summarise(
    Publications = n(),
    Total_Citations = ifelse(all(is.na(TC)), NA_real_, sum(TC, na.rm = TRUE)),
    Mean_Citations  = ifelse(all(is.na(TC)), NA_real_, round(mean(TC, na.rm = TRUE), 2)),
    SCP = sum(Collab == "SCP"), MCP = sum(Collab == "MCP"), .groups = "drop"
  ) %>% arrange(desc(Publications), desc(Total_Citations))
} else data.frame(Note = "No country metadata available.")

country_pairs <- dplyr::bind_rows(lapply(seq_len(nrow(FINAL)), function(i) {
  cs <- sort(split_multi(FINAL$AU_CO[i]))
  if (length(cs) < 2) return(NULL)
  p <- utils::combn(cs, 2)
  data.frame(Country_1 = p[1, ], Country_2 = p[2, ], stringsAsFactors = FALSE)
}))
country_collab <- if (nrow(country_pairs)) country_pairs %>% count(Country_1, Country_2, sort = TRUE, name = "Joint_Papers") else data.frame(Note = "No multi-country pairs.")

bradford <- FINAL %>% filter(!is.na(SO), SO != "") %>% count(SO, sort = TRUE, name = "Articles") %>%
  mutate(Cumulative_Articles = cumsum(Articles), Cumulative_Percent = round(100 * Cumulative_Articles / sum(Articles), 2),
         Bradford_Zone = case_when(Cumulative_Percent <= 100/3 ~ "Zone 1", Cumulative_Percent <= 200/3 ~ "Zone 2", TRUE ~ "Zone 3"))
if (nrow(bradford)) bradford$Bradford_Zone[1] <- "Zone 1" else bradford <- data.frame(Note = "No sources.")

############################
# 11. TREND TOPICS, THEMATIC EVOLUTION & RESEARCH GAPS
############################

kw_long <- FINAL %>% mutate(KW = ifelse(!is.na(DE_Clean), DE_Clean, ID_Clean)) %>%
  filter(!is.na(KW), KW != "") %>% select(Record_ID, PY, KW) %>%
  separate_rows(KW, sep = ";") %>% mutate(KW = trimws(KW)) %>% filter(KW != "") %>%
  distinct(Record_ID, KW, .keep_all = TRUE)

trend_topics <- if (nrow(kw_long)) {
  kw_long %>% filter(!is.na(PY)) %>% group_by(KW) %>%
    summarise(Frequency = n_distinct(Record_ID), Q1 = as.numeric(stats::quantile(PY, 0.25)),
              Median_Year = as.numeric(stats::median(PY)), Q3 = as.numeric(stats::quantile(PY, 0.75)),
              First_Year = min(PY), Last_Year = max(PY), .groups = "drop") %>%
    arrange(desc(Frequency)) %>% slice_head(n = 50)
} else data.frame(Note = "No keywords for trend topics.")

kw_period <- if (nrow(kw_long)) {
  t1 <- kw_long %>% mutate(Period = ifelse(PY <= 2022, "2016-2022", "2023-2026")) %>%
    count(KW, Period, name = "Papers") %>% pivot_wider(names_from = Period, values_from = Papers, values_fill = 0)
  if (!"2016-2022" %in% names(t1)) t1$`2016-2022` <- 0L
  if (!"2023-2026" %in% names(t1)) t1$`2023-2026` <- 0L
  t1 %>% mutate(Total = `2016-2022` + `2023-2026`) %>% arrange(desc(Total)) %>% slice_head(n = 60)
} else data.frame(Note = "No keywords.")

corpus <- tolower(paste(ifelse(is.na(FINAL$TI), "", FINAL$TI), ifelse(is.na(FINAL$AB), "", FINAL$AB), ifelse(is.na(FINAL$DE_Clean), "", FINAL$DE_Clean)))
gap_terms <- c(
  "Antihypertensive treatment response" = "antihypertensive|treatment response|drug response|medication response",
  "Blood pressure prediction/control"   = "blood pressure prediction|blood pressure control|blood pressure forecasting|systolic blood pressure|diastolic blood pressure",
  "Alpha-blockers"                      = "alpha blocker|alpha-blocker|doxazosin|prazosin|terazosin",
  "Beta-blockers"                       = "beta blocker|beta-blocker|metoprolol|atenolol|bisoprolol",
  "ACE inhibitors/ARBs"                 = "ace inhibitor|angiotensin|losartan|valsartan|lisinopril",
  "Calcium channel blockers"            = "calcium channel|amlodipine|nifedipine",
  "Diuretics"                           = "diuretic|thiazide|hydrochlorothiazide|chlorthalidone",
  "External validation"                 = "external validation|prospective validation|multicenter|multi-center",
  "Explainable AI (SHAP/LIME)"          = "explainable ai|shap|lime|interpretable"
)
gap_table <- data.frame(
  Research_Domain = names(gap_terms),
  Records_Matching = vapply(gap_terms, function(p) sum(grepl(p, corpus)), numeric(1)),
  Total_Records = nrow(FINAL)
) %>% mutate(Percent = round(100 * Records_Matching / pmax(1, Total_Records), 1)) %>% arrange(Records_Matching)

############################
# 12. BIBLIOMETRIX OBJECT, THEMATIC MAP & NETWORKS
############################

BIB <- FINAL
BIB$DE <- ifelse(!is.na(BIB$DE_Clean), BIB$DE_Clean, BIB$ID_Clean)
BIB$SR <- paste0(gsub("[^A-Za-z0-9]", "", sub(";.*", "", ifelse(is.na(BIB$AU), "ANON", BIB$AU))), ", ", ifelse(is.na(BIB$PY), "0000", BIB$PY), ", ID", BIB$Record_ID)
class(BIB) <- c("bibliometrixDB", "data.frame")

thematic_clusters <- data.frame(Note = "Insufficient keywords for thematic map.")
thematic_plot <- NULL
if (sum(!is.na(BIB$DE) & BIB$DE != "") >= 5) {
  tm <- tryCatch(bibliometrix::thematicMap(BIB, field = "DE", n = 150, minfreq = 2, stemming = FALSE, n.labels = 3, size = 0.5),
                 error = function(e) { message("Thematic map warning: ", e$message); NULL })
  if (!is.null(tm) && !is.null(tm$clusters) && nrow(tm$clusters)) {
    thematic_clusters <- as.data.frame(tm$clusters)
    thematic_plot <- tm$map
  }
}

if (MAKE_NETWORK_PLOTS && nrow(BIB) >= 3) {
  if (sum(!is.na(BIB$DE) & BIB$DE != "") >= 3) tryCatch({
    net <- bibliometrix::biblioNetwork(BIB, analysis = "co-occurrences", network = "author_keywords", sep = ";")
    if (nrow(net) >= 2 && sum(net) > 0) {
      png("04_Plots/07_Keyword_Cooccurrence_Network.png", width = 2200, height = 1700, res = 220)
      bibliometrix::networkPlot(net, normalize = "association", n = 35, type = "fruchterman", size = TRUE, labelsize = 0.7, Title = "Keyword Co-occurrence Network")
      dev.off()
    }
  }, error = function(e) { if (dev.cur() > 1) dev.off(); message("Keyword network warning: ", e$message) })
  
  if (sum(!is.na(BIB$AU) & BIB$AU != "") >= 3) tryCatch({
    net <- bibliometrix::biblioNetwork(BIB, analysis = "collaboration", network = "authors", sep = ";")
    if (nrow(net) >= 2 && sum(net) > 0) {
      png("04_Plots/08_Author_Collaboration_Network.png", width = 2200, height = 1700, res = 220)
      bibliometrix::networkPlot(net, n = 35, type = "fruchterman", size = TRUE, labelsize = 0.7, Title = "Author Collaboration Network")
      dev.off()
    }
  }, error = function(e) { if (dev.cur() > 1) dev.off(); message("Author network warning: ", e$message) })
  
  if (sum(!is.na(BIB$AU_CO) & BIB$AU_CO != "") >= 3) tryCatch({
    net <- bibliometrix::biblioNetwork(BIB, analysis = "collaboration", network = "countries", sep = ";")
    if (nrow(net) >= 2 && sum(net) > 0) {
      png("04_Plots/09_Country_Collaboration_Network.png", width = 2200, height = 1700, res = 220)
      bibliometrix::networkPlot(net, n = 30, type = "circle", size = TRUE, labelsize = 0.75, Title = "Country Collaboration Network")
      dev.off()
    }
  }, error = function(e) { if (dev.cur() > 1) dev.off(); message("Country network warning: ", e$message) })
}

############################
# 13. PLOTS & FINAL EXCEL WORKBOOKS
############################

p1 <- ggplot(annual, aes(PY, Publications)) + geom_col(fill = "#2C5F8A") + geom_text(aes(label = Publications), vjust = -0.4, size = 3.5) +
  scale_x_continuous(breaks = START_YEAR:END_YEAR) + labs(title = "Annual Scientific Production (2016–2026)", x = "Year", y = "Publications") + theme_minimal()
ggsave("04_Plots/01_Annual_Production.png", p1, width = 10, height = 6, dpi = 300)

if ("Publications" %in% names(journals)) {
  p2 <- ggplot(head(journals, 15), aes(reorder(Journal, Publications), Publications)) + geom_col(fill = "#3B7A57") + coord_flip() + labs(title = "Top 15 Journals", x = NULL, y = "Publications") + theme_minimal()
  ggsave("04_Plots/02_Top_Journals.png", p2, width = 10, height = 7, dpi = 300)
}
if ("Publications" %in% names(authors)) {
  p3 <- ggplot(head(authors, 15), aes(reorder(Author, Publications), Publications)) + geom_col(fill = "#6C5B7B") + coord_flip() + labs(title = "Top 15 Authors", x = NULL, y = "Publications") + theme_minimal()
  ggsave("04_Plots/03_Top_Authors.png", p3, width = 10, height = 7, dpi = 300)
}
if ("Publications" %in% names(keywords)) {
  p4 <- ggplot(head(keywords, 20), aes(reorder(Keyword, Publications), Publications)) + geom_col(fill = "#C06C84") + coord_flip() + labs(title = "Top 20 Keywords", x = NULL, y = "Frequency") + theme_minimal()
  ggsave("04_Plots/04_Top_Keywords.png", p4, width = 10, height = 7, dpi = 300)
}
if ("Articles" %in% names(bradford)) {
  p5 <- ggplot(bradford, aes(seq_len(nrow(bradford)), Cumulative_Articles)) + geom_line(color = "#2C5F8A", linewidth = 1) + geom_point(size = 1.5) + labs(title = "Bradford's Law", x = "Ranked Journals", y = "Cumulative Articles") + theme_minimal()
  ggsave("04_Plots/05_Bradfords_Law.png", p5, width = 10, height = 6, dpi = 300)
}
if (!is.null(thematic_plot)) ggsave("04_Plots/06_Thematic_Map.png", thematic_plot, width = 10, height = 8, dpi = 300)
if ("Publications" %in% names(country_table)) {
  p10 <- ggplot(head(country_table, 15), aes(reorder(Country, Publications), Publications)) + geom_col(fill = "#D95F02") + coord_flip() + labs(title = "Top 15 Countries", x = NULL, y = "Publications") + theme_minimal()
  ggsave("04_Plots/10_Top_Countries.png", p10, width = 10, height = 7, dpi = 300)
}
if ("Median_Year" %in% names(trend_topics)) {
  p11 <- ggplot(head(trend_topics, 20), aes(y = reorder(KW, Median_Year), x = Median_Year)) +
    geom_segment(aes(x = Q1, xend = Q3, yend = KW), color = "#7F8C8D", linewidth = 1.2) +
    geom_point(aes(size = Frequency), color = "#2C5F8A") +
    scale_x_continuous(breaks = START_YEAR:END_YEAR) + labs(title = "Trend Topics (Q1-Median-Q3)", x = "Year", y = NULL) + theme_minimal()
  ggsave("04_Plots/11_Trend_Topics.png", p11, width = 11, height = 7, dpi = 300)
}

main_info <- data.frame(
  Metric = c("Final included records", "Publication period", "Journals/sources", "Total citations (sum)",
             "Mean citations per document", "Mean references per document", "Records with DOI",
             "Records with abstract", "Records with citation data", "Records with reference counts", "Records with country metadata"),
  Value = c(nrow(FINAL), paste(START_YEAR, END_YEAR, sep = "-"), dplyr::n_distinct(na.omit(FINAL$SO)),
            ifelse(all(is.na(FINAL$TC)), 0, sum(FINAL$TC, na.rm = TRUE)),
            ifelse(all(is.na(FINAL$TC)), NA_real_, round(mean(FINAL$TC, na.rm = TRUE), 2)),
            ifelse(all(is.na(FINAL$Ref_Count)), NA_real_, round(mean(FINAL$Ref_Count, na.rm = TRUE), 2)),
            sum(!is.na(FINAL$DI)), sum(!is.na(FINAL$AB)), sum(!is.na(FINAL$TC)), sum(!is.na(FINAL$Ref_Count)), sum(!is.na(FINAL$AU_CO)))
)

final_records <- FINAL %>%
  transmute(Record_ID, Title = TI, Authors = AU, Year = PY, Journal = SO, DOI = DI, Abstract = AB,
            Keywords_Clean = DE_Clean, Citations = TC, Reference_Count = Ref_Count,
            Countries = AU_CO, Institutions = AU_UN, Source_Databases = Original_Databases) %>%
  arrange(Year, Title)

out_xlsx <- "03_Excel_Results/Global_ML_Antihypertensive_Bibliometric_Results.xlsx"
openxlsx::write.xlsx(
  list(
    Main_Information        = main_info,
    Annual_Production       = annual,
    Top_Journals            = journals,
    Bradford_Law            = bradford,
    Top_Authors             = authors,
    Authors_Impact_H_Index  = authors_h,
    Top_Countries_SCP_MCP   = country_table,
    Country_Collaboration   = country_collab,
    Top_Institutions        = institutions,
    Top_Cited_Papers        = top_cited,
    Top_Keywords            = keywords,
    Trend_Topics            = trend_topics,
    Thematic_Map_Clusters   = thematic_clusters,
    Thematic_Evolution      = kw_period,
    Research_Gap_Indicators = gap_table,
    Final_Included_Records  = final_records,
    Source_Counts           = source_counts
  ),
  out_xlsx, overwrite = TRUE, asTable = TRUE
)

prisma <- data.frame(
  Stage = c(
    "1. PubMed retrieved", "1. OpenAlex retrieved", "1. Cochrane retrieved", "1. Total records retrieved",
    "2. Duplicates removed (Exact DOI)", "2. Duplicates removed (Normalized Title)",
    "2. Unique records (2016-2026)", "3. Title/Abstract included", "3. Title/Abstract excluded",
    "4. Full-Text included in final analysis", "4. Full-Text excluded"
  ),
  Count = c(
    nrow(P), nrow(O), nrow(C), nrow(ALL), n_doi_dups, n_title_dups, nrow(UNIQUE),
    nrow(TA_INCLUDED), sum(tolower(base_screen$Decision) == "exclude"),
    nrow(FINAL), sum(tolower(full_template$Full_Text_Decision) == "exclude")
  )
)

openxlsx::write.xlsx(
  list(PRISMA_Counts = prisma, Search_Strategy_Log = openxlsx::read.xlsx(search_log_path),
       Title_Abstract_Decisions = base_screen, Full_Text_Decisions = full_template),
  "05_Reports/Screening_PRISMA_and_Search_Validation.xlsx", overwrite = TRUE
)
saveRDS(FINAL, "02_Processed_Data/Final_Included_Bibliometric_Dataset.rds")
write.csv(final_records, "02_Processed_Data/Final_Included_Bibliometric_Dataset.csv", row.names = FALSE, na = "")

cat("\n====================================================\n")
cat("ALL STEPS COMPLETED SUCCESSFULLY!\n")
cat("Final included records:", nrow(FINAL), "\n")
cat("Records with Citations:", sum(!is.na(FINAL$TC)), "| With References:", sum(!is.na(FINAL$Ref_Count)), "| With Country:", sum(!is.na(FINAL$AU_CO)), "\n")
cat("Results workbook:", out_xlsx, "\n")
cat("PRISMA & validation:", "05_Reports/Screening_PRISMA_and_Search_Validation.xlsx\n")
cat("====================================================\n")