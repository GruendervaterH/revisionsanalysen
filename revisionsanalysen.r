# ============================================================
# Revisionsanalyse ANE (Quartal) – Schritt 1: Datenaufbereitung
# Zweck: Excel-Zeitreihe (wide) -> langes Format (long) für Revisionen
# Ergebnisobjekt: ane_long (berichtsquartal, veroeffentlichung, wert)
# ============================================================

# ---- 0) Pakete
library(readxl)
library(dplyr)
library(tidyr)
library(stringr)
library(lubridate)
library(gt)

# ---- 1) Eingabe: Pfad & Blatt
pfad  <- "~/Revisionsanalysen D25/01_daten/ANE_Q.xlsx"
blatt <- excel_sheets(pfad)[1]

# ---- 2) Excel einlesen
ane_wide <- read_excel(pfad, sheet = blatt)

# ---- 3) Spaltenköpfe bereinigen: Berichtsquartal + Veröffentlichungszeitpunkte
# 3.1 Erste Spalte (Berichtsquartal) benennen
names(ane_wide)[1] <- "berichtsquartal_roh"

# 3.2 Veröffentlichungszeitpunkte: Excel-Seriennummern -> Datum
alte_namen   <- names(ane_wide)
vintage_roh  <- alte_namen[-1]
vintage_num  <- suppressWarnings(as.numeric(vintage_roh))

# Sicherheitscheck: Sind die Spaltenköpfe (außer der ersten) überwiegend numerisch?
if (mean(!is.na(vintage_num)) < 0.9) {
  stop("Spaltenköpfe (außer der ersten) sind nicht überwiegend numerisch. Bitte Datei prüfen.")
}

vintage_date <- as.Date(vintage_num, origin = "1899-12-30")

# Umbenennung in ISO-Format (YYYY-MM-DD) für stabile Weiterverarbeitung
names(ane_wide) <- c("berichtsquartal_roh", format(vintage_date, "%Y-%m-%d"))

# Optionaler Kontrollblick
print(head(names(ane_wide), 12))
print(tail(names(ane_wide), 12))

# ---- 4) Berichtsquartal standardisieren: "YYYY-MM" -> "YYYYQn"
# Annahme: Quartale sind über Startmonat codiert (01, 04, 07, 10)
ane_wide <- ane_wide %>%
  mutate(
    jahr  = as.integer(str_sub(berichtsquartal_roh, 1, 4)),
    monat = as.integer(str_sub(berichtsquartal_roh, 6, 7)),
    quartal = case_when(
      monat == 1  ~ 1L,
      monat == 4  ~ 2L,
      monat == 7  ~ 3L,
      monat == 10 ~ 4L,
      TRUE ~ NA_integer_
    ),
    berichtsquartal = paste0(jahr, "Q", quartal)
  ) %>%
  select(-berichtsquartal_roh, -jahr, -monat, -quartal)

# ---- 4b) Dynamischen Cutoff bestimmen und alte Quartale entfernen
# Logik: Cutoff = "aktuellstes Quartal" (max) in der ersten Vintage-Spalte mit Wert

q_index <- function(x) {
  jahr <- as.integer(str_sub(x, 1, 4))
  q    <- as.integer(str_sub(x, 6, 6))
  jahr * 4L + q
}

# 1) Früheste Veröffentlichungs-Spalte identifizieren
vintage_cols  <- setdiff(names(ane_wide), "berichtsquartal")
vintage_dates <- ymd(vintage_cols)
erste_vintage <- vintage_cols[which.min(vintage_dates)]

# 2) Cutoff-Quartal = MAX quartal mit nicht-fehlendem Wert in erster Vintage-Spalte
cutoff_quartal <- ane_wide %>%
  filter(!is.na(.data[[erste_vintage]])) %>%
  summarise(cutoff = berichtsquartal[which.max(q_index(berichtsquartal))]) %>%
  pull(cutoff)

if (length(cutoff_quartal) == 0 || is.na(cutoff_quartal)) {
  stop("Konnte keinen Cutoff bestimmen (erste Vintage-Spalte enthält keine Werte?).")
}

message("Dynamischer Cutoff: ", cutoff_quartal,
        " (erste Vintage: ", erste_vintage, ")")

# ---- 4c) Diagnose zum Cutoff
diag_cutoff <- ane_wide %>%
  transmute(
    berichtsquartal,
    q_idx = q_index(berichtsquartal),
    hat_wert = !is.na(.data[[erste_vintage]])
  )

# Neueste Beobachtung in der ersten Vintage 
cutoff_idx <- q_index(cutoff_quartal)

# Wie viele Quartale haben in der ersten Vintage schon Werte, liegen aber vor dem Cutoff?
anzahl_vor_cutoff_mit_wert <- diag_cutoff %>%
  filter(hat_wert, q_idx < cutoff_idx) %>%
  summarise(n = n()) %>%
  pull(n)

# Wie viele Quartale würden insgesamt entfernt?
anzahl_entfernt <- diag_cutoff %>%
  filter(q_idx < cutoff_idx) %>%
  summarise(n = n()) %>%
  pull(n)

# Erste/letzte Quartale der gesamten Datei (vor Filter)
quartal_min_vorher <- diag_cutoff %>% summarise(min = berichtsquartal[which.min(q_idx)]) %>% pull(min)
quartal_max_vorher <- diag_cutoff %>% summarise(max = berichtsquartal[which.max(q_idx)]) %>% pull(max)

# Neueste Quartale mit Wert in erster Vintage (zur Kontrolle: sollte = cutoff sein)
neueste_mit_wert <- diag_cutoff %>%
  filter(hat_wert) %>%
  summarise(max = berichtsquartal[which.max(q_idx)]) %>%
  pull(max)

message("Diagnose Cutoff")
message("  Erste Vintage-Spalte: ", erste_vintage)
message("  Quartalsbereich in Datei (vor Filter): ", quartal_min_vorher, " bis ", quartal_max_vorher)
message("  Neueste Beobachtung in erster Vintage: ", neueste_mit_wert)
message("  Gewählter Cutoff: ", cutoff_quartal)
message("  Quartale vor Cutoff, aber bereits mit Wert (Rückrechnung): ", anzahl_vor_cutoff_mit_wert)
message("  Quartale, die insgesamt entfernt werden: ", anzahl_entfernt)

# Einkürzen: nur Quartale ab Cutoff behalten
ane_wide <- ane_wide %>%
  filter(q_index(berichtsquartal) >= q_index(cutoff_quartal))

# ---- 5) Wide -> Long
ane_long <- ane_wide %>%
  pivot_longer(
    cols      = -berichtsquartal,
    names_to  = "veroeffentlichung_roh",
    values_to = "wert"
  ) %>%
  mutate(
    veroeffentlichung = ymd(veroeffentlichung_roh)
  ) %>%
  select(berichtsquartal, veroeffentlichung, wert) %>%
  arrange(berichtsquartal, veroeffentlichung)

# ---- 6) Plausibilitätschecks
stopifnot(!any(is.na(ane_long$veroeffentlichung)))

# Quartale plausibel?
print(tail(distinct(ane_long, berichtsquartal), 10))

# Veröffentlichungen plausibel?
print(range(ane_long$veroeffentlichung))

# ============================================================
# Revisionsanalyse ANE (Quartal) – Schritt 2: MR/MAR für t+1J
# Definition: t+1J = t+4 Quartale (Quartalslogik)
# ============================================================

# ---- Hilfsfunktionen
q_index <- function(x) {
  jahr <- as.integer(str_sub(x, 1, 4))
  q    <- as.integer(str_sub(x, 6, 6))
  jahr * 4L + q
}

index_to_q <- function(i) {
  jahr <- (i - 1L) %/% 4L
  q    <- ((i - 1L) %% 4L) + 1L
  paste0(jahr, "Q", q)
}

# ---- 1) Erstveröffentlichung je Quartal bestimmen (Datum des Vintages)
erststand <- ane_long %>%
  filter(!is.na(wert)) %>%                # <- entscheidend!
  group_by(berichtsquartal) %>%
  summarise(
    v_erst = min(veroeffentlichung),
    x_erst = wert[which.min(veroeffentlichung)],
    .groups = "drop"
  )

erststand2 <- erststand %>%
  mutate(
    q_idx = q_index(berichtsquartal)
  )

erststand2 <- erststand2 %>%
  mutate(
    q_idx_1j = q_idx + 4L,
    berichtsquartal_1j = index_to_q(q_idx_1j)
  )

# v_1j ist einfach die Erstveröffentlichung von (t+4)
vintage_1j <- erststand2 %>%
  select(berichtsquartal, berichtsquartal_1j) %>%
  left_join(
    erststand2 %>%
      select(berichtsquartal, v_erst) %>%
      rename(berichtsquartal_1j = berichtsquartal,
             v_1j = v_erst),
    by = "berichtsquartal_1j"
  )

ane_1j <- ane_long %>%
  inner_join(erststand2 %>% select(berichtsquartal, v_erst, x_erst), by = "berichtsquartal") %>%
  inner_join(vintage_1j %>% select(berichtsquartal, v_1j), by = "berichtsquartal") %>%
  filter(!is.na(v_1j), veroeffentlichung == v_1j) %>%
  transmute(
    berichtsquartal,
    v_erst,
    v_1j,
    x_erst,
    x_1j = wert,
    revision = x_1j - x_erst,
    revision_pct = 100 * (revision / x_erst)
  )

q_start <- ane_1j %>% distinct(berichtsquartal) %>%
  mutate(q_idx = q_index(berichtsquartal)) %>%
  slice_min(q_idx, n = 1, with_ties = FALSE) %>%
  pull(berichtsquartal)

q_ende <- ane_1j %>% distinct(berichtsquartal) %>%
  mutate(q_idx = q_index(berichtsquartal)) %>%
  slice_max(q_idx, n = 1, with_ties = FALSE) %>%
  pull(berichtsquartal)

message("Analysezeitraum (t+1J = t+4Q): ", q_start, " bis ", q_ende)

# ---- 5) MR und MAR berechnen (Mrd. Euro und Prozent)
kennzahlen_1j <- ane_1j %>%
  summarise(
    zeitraum = paste0(min(berichtsquartal), " bis ", max(berichtsquartal)),
    n_quartale = n(),
    
    MR_mrd  = mean(revision, na.rm = TRUE),
    MR_pct  = mean(revision_pct, na.rm = TRUE),
    
    MAR_mrd = mean(abs(revision), na.rm = TRUE),
    MAR_pct = mean(abs(revision_pct), na.rm = TRUE)
  )

stopifnot(kennzahlen_1j$MR_mrd <= kennzahlen_1j$MAR_mrd + 1e-12)
stopifnot(kennzahlen_1j$MR_pct <= kennzahlen_1j$MAR_pct + 1e-12)

kennzahlen_1j

# ============================================================
# Revisionsanalyse ANE (Quartal) – Schritt 3: MR/MAR für t+4J
# Definition: t+4J = t+16 Quartale
# ============================================================

# ---- 1) Erstveröffentlichung je Quartal (wie gehabt, nur nicht-NA!)
erststand <- ane_long %>%
  filter(!is.na(wert)) %>%
  group_by(berichtsquartal) %>%
  summarise(
    v_erst = min(veroeffentlichung),
    x_erst = wert[which.min(veroeffentlichung)],
    .groups = "drop"
  ) %>%
  mutate(
    q_idx = q_index(berichtsquartal),
    q_idx_4j = q_idx + 16L,
    berichtsquartal_4j = index_to_q(q_idx_4j)
  )

# ---- 2) Vintage für t+4J: Erstveröffentlichung von (t+16Q)
vintage_4j <- erststand %>%
  select(berichtsquartal, berichtsquartal_4j) %>%
  left_join(
    erststand %>%
      select(berichtsquartal, v_erst) %>%
      rename(berichtsquartal_4j = berichtsquartal,
             v_4j = v_erst),
    by = "berichtsquartal_4j"
  )

# ---- 3) Wert von t im Vintage v_4j ziehen und Revisionen berechnen
ane_4j <- ane_long %>%
  inner_join(erststand %>% select(berichtsquartal, v_erst, x_erst), by = "berichtsquartal") %>%
  inner_join(vintage_4j %>% select(berichtsquartal, v_4j), by = "berichtsquartal") %>%
  filter(!is.na(v_4j), veroeffentlichung == v_4j) %>%
  transmute(
    berichtsquartal,
    v_erst,
    v_4j,
    x_erst,
    x_4j = wert,
    revision = x_4j - x_erst,
    revision_pct = 100 * (revision / x_erst)
  )

# ---- 4) Analysezeitraum dynamisch ableiten
q_start_4j <- ane_4j %>%
  distinct(berichtsquartal) %>%
  mutate(q_idx = q_index(berichtsquartal)) %>%
  slice_min(q_idx, n = 1, with_ties = FALSE) %>%
  pull(berichtsquartal)

q_ende_4j <- ane_4j %>%
  distinct(berichtsquartal) %>%
  mutate(q_idx = q_index(berichtsquartal)) %>%
  slice_max(q_idx, n = 1, with_ties = FALSE) %>%
  pull(berichtsquartal)

message("Analysezeitraum (t+4J = t+16Q): ", q_start_4j, " bis ", q_ende_4j)

# ---- 5) MR/MAR berechnen (Mrd. Euro und Prozent)
kennzahlen_4j <- ane_4j %>%
  summarise(
    zeitraum = paste0(q_start_4j, " bis ", q_ende_4j),
    n_quartale = n(),
    
    MR_mrd  = mean(revision, na.rm = TRUE),
    MR_pct  = mean(revision_pct, na.rm = TRUE),
    
    MAR_mrd = mean(abs(revision), na.rm = TRUE),
    MAR_pct = mean(abs(revision_pct), na.rm = TRUE)
  )

stopifnot(kennzahlen_4j$MR_mrd <= kennzahlen_4j$MAR_mrd + 1e-12)
stopifnot(kennzahlen_4j$MR_pct <= kennzahlen_4j$MAR_pct + 1e-12)

kennzahlen_4j

# ============================================================
# Kennzahlensatz 3 (GR-frei): MR/MAR für t+1J (t+4 Quartale)
# Abgrenzung nach BERICHTSQUARTALEN (nicht Veröffentlichungsquartalen)
# Zeitraum: 2019Q2 bis 2023Q1 (inkl.)
# Voraussetzung: ane_long existiert (berichtsquartal, veroeffentlichung, wert)
# ============================================================

# ---- 1) Erstveröffentlichung je Berichtsquartal (erste NICHT-fehlende Beobachtung)
erststand <- ane_long %>%
  filter(!is.na(wert)) %>%
  group_by(berichtsquartal) %>%
  summarise(
    v_erst = min(veroeffentlichung),
    x_erst = wert[which.min(veroeffentlichung)],
    .groups = "drop"
  ) %>%
  mutate(
    q_idx = q_index(berichtsquartal),
    berichtsquartal_1j = index_to_q(q_idx + 4L)   # t+1J = t+4 Quartale
  )

# ---- 2) Vintage für t+1J: Erstveröffentlichung von (t+4Q)
vintage_1j <- erststand %>%
  select(berichtsquartal, berichtsquartal_1j) %>%
  left_join(
    erststand %>%
      select(berichtsquartal, v_erst) %>%
      rename(
        berichtsquartal_1j = berichtsquartal,
        v_1j = v_erst
      ),
    by = "berichtsquartal_1j"
  )

# ---- 3) Wert von t im Vintage v_1j ziehen -> genau eine Zeile pro Berichtsquartal
ane_1j <- ane_long %>%
  inner_join(erststand %>% select(berichtsquartal, v_erst, x_erst), by = "berichtsquartal") %>%
  inner_join(vintage_1j %>% select(berichtsquartal, v_1j), by = "berichtsquartal") %>%
  filter(!is.na(v_1j), veroeffentlichung == v_1j) %>%
  transmute(
    berichtsquartal,
    v_erst,
    v_1j,
    x_erst,
    x_1j = wert,
    revision = x_1j - x_erst,
    revision_pct = 100 * (revision / x_erst)
  ) %>%
  # Sicherheitsnetz: falls irgendwo Duplikate auftauchen, auf eine Zeile je Quartal zwingen
  group_by(berichtsquartal) %>%
  slice_min(order_by = v_1j, n = 1, with_ties = FALSE) %>%
  ungroup()

# ---- 4) GR-freie Abgrenzung: NUR nach Berichtsquartalen filtern
gr_q_start <- "2019Q2"
gr_q_end   <- "2023Q1"

ane_1j_grfrei <- ane_1j %>%
  filter(
    q_index(berichtsquartal) >= q_index(gr_q_start),
    q_index(berichtsquartal) <= q_index(gr_q_end)
  )

# ---- 5) Diagnose: Anzahl Berichtsquartale und Zeitraum (sollte klein sein, nicht 1344)
diag_grfrei <- ane_1j_grfrei %>%
  summarise(
    n_quartale = n_distinct(berichtsquartal),
    q_start = min(berichtsquartal),
    q_end   = max(berichtsquartal)
  )

print(diag_grfrei)

# ---- 6) Kennzahlen: MR/MAR (Mrd. Euro und Prozent)
kennzahlen_1j_grfrei <- ane_1j_grfrei %>%
  summarise(
    zeitraum = paste0(min(berichtsquartal), " bis ", max(berichtsquartal)),
    n_quartale = n_distinct(berichtsquartal),
    
    MR_mrd  = mean(revision, na.rm = TRUE),
    MR_pct  = mean(revision_pct, na.rm = TRUE),
    
    MAR_mrd = mean(abs(revision), na.rm = TRUE),
    MAR_pct = mean(abs(revision_pct), na.rm = TRUE)
  )

kennzahlen_1j_grfrei

# ---- 7) Plausibilitätscheck: MR <= MAR
stopifnot(kennzahlen_1j_grfrei$MR_mrd <= kennzahlen_1j_grfrei$MAR_mrd + 1e-12)
stopifnot(kennzahlen_1j_grfrei$MR_pct <= kennzahlen_1j_grfrei$MAR_pct + 1e-12)

# ============================================================
# Revisionsmaße (Quartalswerte) als Tabellengrafik (PNG)
# Voraussetzung: ane_long existiert (berichtsquartal, veroeffentlichung, wert)
# ============================================================

# ---- 1) Erstveröffentlichung je Berichtsquartal (erste NICHT-fehlende Beobachtung)
erststand <- ane_long %>%
  filter(!is.na(wert)) %>%
  group_by(berichtsquartal) %>%
  summarise(
    v_erst = min(veroeffentlichung),
    x_erst = wert[which.min(veroeffentlichung)],
    .groups = "drop"
  ) %>%
  mutate(q_idx = q_index(berichtsquartal))

# ---- 2) Datensatz für t+K Quartale (K=4 für t+1, K=16 für t+4)
build_tplus <- function(K_quartale) {
  
  tmp <- erststand %>%
    mutate(berichtsquartal_plus = index_to_q(q_idx + K_quartale))
  
  vintage_plus <- tmp %>%
    select(berichtsquartal, berichtsquartal_plus) %>%
    left_join(
      erststand %>%
        select(berichtsquartal, v_erst) %>%
        rename(berichtsquartal_plus = berichtsquartal,
               v_plus = v_erst),
      by = "berichtsquartal_plus"
    )
  
  ane_plus <- ane_long %>%
    inner_join(erststand %>% select(berichtsquartal, v_erst, x_erst), by = "berichtsquartal") %>%
    inner_join(vintage_plus %>% select(berichtsquartal, v_plus), by = "berichtsquartal") %>%
    filter(!is.na(v_plus), veroeffentlichung == v_plus) %>%
    transmute(
      berichtsquartal,
      x_erst,
      x_plus = wert,
      revision = x_plus - x_erst,
      revision_pct = 100 * (revision / x_erst)
    ) %>%
    group_by(berichtsquartal) %>%
    slice_min(order_by = berichtsquartal, n = 1, with_ties = FALSE) %>%
    ungroup()
  
  ane_plus
}

# ---- 3) Kennzahlenfunktion
calc_kennzahlen <- function(dat) {
  q_start <- dat %>% distinct(berichtsquartal) %>% mutate(i = q_index(berichtsquartal)) %>%
    slice_min(i, n = 1, with_ties = FALSE) %>% pull(berichtsquartal)
  q_end <- dat %>% distinct(berichtsquartal) %>% mutate(i = q_index(berichtsquartal)) %>%
    slice_max(i, n = 1, with_ties = FALSE) %>% pull(berichtsquartal)
  
  dat %>%
    summarise(
      zeitraum = paste0(q_start, " bis ", q_end),
      n = n_distinct(berichtsquartal),
      
      MR_mrd  = mean(revision, na.rm = TRUE),
      MR_pct  = mean(revision_pct, na.rm = TRUE),
      
      MAR_mrd = mean(abs(revision), na.rm = TRUE),
      MAR_pct = mean(abs(revision_pct), na.rm = TRUE)
    )
}

# ---- 4) Drei Varianten erzeugen
ane_t1 <- build_tplus(4L)     # t+1 = t+4 Quartale
ane_t4 <- build_tplus(16L)    # t+4 = t+16 Quartale

ane_t1_grfrei <- ane_t1 %>%
  filter(
    q_index(berichtsquartal) >= q_index(gr_q_start),
    q_index(berichtsquartal) <= q_index(gr_q_end)
  )

# ---- 5) Ergebnistabelle bauen
tab <- bind_rows(
  calc_kennzahlen(ane_t1_grfrei) %>% mutate(variante = "1) t+1 (ohne Generalrevisionen)"),
  calc_kennzahlen(ane_t1)        %>% mutate(variante = "2) t+1 (längster Zeitraum)"),
  calc_kennzahlen(ane_t4)        %>% mutate(variante = "3) t+4 (längster Zeitraum)")
) %>%
  select(
    variante, zeitraum, n,
    MR_mrd, MR_pct,
    MAR_mrd, MAR_pct
  ) %>%
  mutate(
    MR_mrd  = round(MR_mrd, 2),
    MR_pct  = round(MR_pct, 2),
    MAR_mrd = round(MAR_mrd, 2),
    MAR_pct = round(MAR_pct, 2)
  )

# ---- 6) Als hübsche Grafik mit gt aufbereiten
gt_tab <- tab %>%
  gt(rowname_col = "variante") %>%
  tab_header(
    title = "Revisionsmaße Arbeitnehmerentgelt (Quartalswerte)",
    subtitle = "Mittlere Revision (MR) und mittlere absolute Revision (MAR)"
  ) %>%
  cols_label(
    zeitraum = "Beobachtungsperiode",
    n = "Anzahl Beobachtungen (n)",
    MR_mrd = "MR (Mrd. €)",
    MR_pct = "MR (%)",
    MAR_mrd = "MAR (Mrd. €)",
    MAR_pct = "MAR (%)"
  ) %>%
  fmt_number(
    columns = c(MR_mrd, MR_pct, MAR_mrd, MAR_pct),
    decimals = 2
  ) %>%
  tab_style(
    style = cell_text(weight = "bold"),
    locations = cells_column_labels(everything())
  ) %>%
  tab_style(
    style = list(cell_text(weight = "bold")),
    locations = cells_title(groups = "title")
  ) %>%
  tab_options(
    table.font.size = 11,
    heading.title.font.size = 13,
    heading.subtitle.font.size = 11,
    column_labels.font.size = 11,
    row_group.font.size = 11,
    data_row.padding = px(6),
    table.border.top.width = px(2),
    table.border.bottom.width = px(2)
  ) %>%
  tab_source_note(
    source_note = "Hinweis: t+1 = 4 Quartale, t+4 = 16 Quartale."
  )

gt_tab

