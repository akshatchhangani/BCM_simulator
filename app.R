# =====================================================================
# NovaServe BCM - People Strategy Simulator
# Cost vs return of the 2% correction budget, retention and bench plan.
# Needs: install.packages(c("shiny","readxl")).  Run in RStudio: open app.R, click Run App.
# Reads the mock data workbook BCM_PowerBI_Upload.xlsx (same folder, or upload it in the app).
# All money inputs are in Rs lakh; results are shown in Rs crore
# (1 crore = 100 lakh).
# =====================================================================

library(shiny)
library(readxl)

DATA_FILE <- "BCM_PowerBI_Upload.xlsx"   # keep this file in the same folder as app.R

# ---------- case defaults (from the ELP case + stated assumptions) ----------
DEF <- list(
  hc = 6200, b3_hc = 1980, b3_att = 27, b4_hc = 1120, b4_att = 22,
  overall_att = 21, reg_share = 38, target_rate = 7,
  avg_sal = 14, b3b4_sal = 15, bench_sal = 10, mult_low = 1.5, mult_high = 2,
  budget_pct = 2, ret_share = 60, recipients = 500,
  bench_pct = 11, cost_cut = 30, legacy_share = 58,
  placed = 100, reskilled = 80, redeployed = 25,
  reskill_cost = 0, other_cost = 0
)

cr  <- function(x, d = 1) paste0("Rs ", formatC(x, format = "f", digits = d, big.mark = ","), " cr")
lk  <- function(x, d = 1) paste0("Rs ", formatC(x, format = "f", digits = d, big.mark = ","), " L")
num <- function(x, d = 0) formatC(x, format = "f", digits = d, big.mark = ",")
pct <- function(x, d = 1) paste0(formatC(x, format = "f", digits = d), "%")

tile <- function(title, value, sub, col) {
  th <- switch(col, "#b42318" = "danger", "#2e7d32" = "success", "#e36c09" = "warning", "primary")
  bslib::value_box(title = title, value = value, p(sub), theme = th)
}

# ---------------------- mock-data loader and analysis ----------------------
load_bcm <- function(path) {
  rd <- function(s) as.data.frame(read_excel(path, sheet = s))
  E <- rd("Employees"); X <- rd("Exits"); B <- rd("Bench_Current"); BL <- rd("Bench_LastYear")
  M <- rd("Manager_Roster"); G <- rd("Engagement"); R <- rd("Open_Requisitions")
  I <- rd("Exit_Interviews"); T <- rd("HR_Tickets"); P <- rd("Attrition_Periods")
  BM <- rd("Industry_Benchmark")
  P <- P[!is.na(P$Period), ]
  months_cur <- P$Months[P$Period == "Current YTD"]; if (!length(months_cur)) months_cur <- 6
  ann <- 12 / months_cur
  cur <- X[X$Period == "Current YTD", ]
  hc  <- nrow(E)
  band_hc <- table(E$Band_Group)
  d <- list(E = E, X = X, cur = cur, B = B, BL = BL, M = M, G = G, R = R, I = I, T = T, BM = BM, ann = ann)
  d$hc <- hc
  d$b3_hc <- as.numeric(band_hc["B3"]); d$b4_hc <- as.numeric(band_hc["B4"])
  d$b3_att <- sum(cur$Band_Group == "B3") * ann / d$b3_hc * 100
  d$b4_att <- sum(cur$Band_Group == "B4") * ann / d$b4_hc * 100
  d$overall_att <- nrow(cur) * ann / hc * 100
  d$reg_share <- mean(cur$Regretted == "Yes") * 100
  d$avg_sal  <- mean(E$Annual_CTC_INR) / 1e5
  d$b3b4_sal <- mean(E$Annual_CTC_INR[E$Band_Group %in% c("B3", "B4")]) / 1e5
  d$bench_sal <- mean(B$Annual_CTC_INR) / 1e5
  d$bench_pct <- nrow(B) / hc * 100
  d$legacy_share <- mean(B$Skill_Category == "Legacy") * 100
  # retention-eligible: top-two rated B3/B4 below grade-country median
  top <- E[E$Band_Group %in% c("B3", "B4") & E$Top_Two_Rating == "Yes", ]
  d$top_b34 <- top
  # manager effect
  nm <- M[M$Promoted_to_Manager_Last_12M == "Yes", ]
  d$untrained <- nm[nm$Manager_Training_Completed == "No", ]
  d$n_untrained <- nrow(d$untrained)
  others <- M[!(M$Promoted_to_Manager_Last_12M == "Yes" & M$Manager_Training_Completed == "No"), ]
  d$att_untrained <- mean(d$untrained$Team_Attrition_Annualised)
  d$att_others <- mean(others$Team_Attrition_Annualised)
  d$mgr_ratio <- d$att_untrained / d$att_others
  d$oo_untrained <- mean(d$untrained$Avg_1on1s_per_Month)
  d$oo_others <- mean(others$Avg_1on1s_per_Month)
  # engagement
  fav <- function(df) mean(df$Favourable == "Yes") * 100
  d$fav_fy26 <- fav(G[G$Survey_Year == "FY26", ]); d$fav_fy27 <- fav(G[G$Survey_Year == "FY27", ])
  # requisitions
  snaps <- sort(unique(as.Date(R$Snapshot_Date)))
  d$req_last <- sum(as.Date(R$Snapshot_Date) == max(snaps) & R$GenAI_Data_Cloud == "Yes")
  d$req_prev <- if (length(snaps) > 1) sum(as.Date(R$Snapshot_Date) == min(snaps) & R$GenAI_Data_Cloud == "Yes") else NA
  # tickets per month
  tp <- aggregate(Ticket_ID ~ Period, T, length); tm <- aggregate(Month ~ Period, T, function(z) length(unique(z)))
  tp$per_month <- tp$Ticket_ID / tm$Month[match(tp$Period, tm$Period)]
  d$tickets <- tp
  # exit comments + theme lexicon (optional sheets)
  sh <- excel_sheets(path)
  if (all(c("Exit_Comments", "Theme_Lexicon") %in% sh)) {
    d$C <- rd("Exit_Comments")[, c("Exit_ID", "Band_Group", "Regretted", "Primary_Reason_Coded", "Exit_Comment")]
    d$LEX <- rd("Theme_Lexicon"); names(d$LEX) <- c("Theme", "Keywords")
  }
  d
}

# ------------------------- simple, transparent NLP -------------------------
STOP <- c("a","an","the","and","or","but","to","of","in","on","for","with","was","were","is","are","be","been","it","its",
  "i","my","me","we","our","you","your","they","their","them","this","that","there","as","at","by","from","so","not","no",
  "had","have","has","which","what","when","would","could","after","all","about","same","very","much","more","than","into",
  "only","just","kept","also","get","got","felt","feel","still","because","being","did","do","does","never","any","those",
  "people","nothing","things","went","two","three","years","year","role","work","team","getting","need","hard","say","new")
norm_txt <- function(x) paste0(" ", trimws(gsub("\\s+", " ", gsub("[^a-z0-9]+", " ", tolower(x)))), " ")
tokens <- function(x) { w <- strsplit(trimws(norm_txt(x)), " ", fixed = TRUE); lapply(w, function(z) z[nchar(z) > 1 & !(z %in% STOP)]) }
theme_hits <- function(txt, LEX) {
  nt <- norm_txt(txt)
  sapply(seq_len(nrow(LEX)), function(i) {
    terms <- trimws(strsplit(LEX$Keywords[i], ";", fixed = TRUE)[[1]]); terms <- terms[terms != ""]
    pats <- ifelse(grepl("\\*$", terms), paste0("\\b", sub("\\*$", "", terms)), paste0("\\b", terms, "\\b"))
    grepl(paste(pats, collapse = "|"), nt, perl = TRUE)
  })
}

try_load <- function(path) tryCatch(load_bcm(path), error = function(e) NULL)

# ---------------------------------- UI ----------------------------------
library(bslib)

THEME <- bs_theme(
  version = 5, primary = "#1F3864", secondary = "#5B6B82", success = "#2E7D32",
  danger = "#B42318", warning = "#E36C09", info = "#2F5597",
  bg = "#FFFFFF", fg = "#1D2330",
  base_font = font_collection("Inter", "Segoe UI", "Helvetica Neue", "Arial", "sans-serif"),
  heading_font = font_collection("Inter", "Segoe UI", "Helvetica Neue", "Arial", "sans-serif"),
  "font-size-base" = "0.9rem", "border-radius" = "0.6rem", "card-border-radius" = "0.8rem"
)

CSS <- "
  body { background: #F4F6FA; }
  .navbar { box-shadow: 0 2px 10px rgba(31,56,100,.18); }
  .navbar-brand .brand-sub { font-weight: 400; opacity: .75; margin-left: .35rem; }
  .bslib-sidebar-layout > .sidebar { background: #FFFFFF; border-right: 1px solid #E6EAF0; }
  .sidebar .accordion-button { font-weight: 600; color: #1F3864; padding: .6rem .9rem; }
  .sidebar .accordion-body { padding: .6rem .9rem .2rem; }
  .sidebar .form-label, .sidebar label { font-size: .78rem; color: #4A5568; font-weight: 500; }
  .sidebar .form-control { padding: .3rem .55rem; font-size: .85rem; }
  .sidebar .shiny-input-container { margin-bottom: .55rem; }
  .card { border: 1px solid #E6EAF0; box-shadow: 0 1px 4px rgba(16,24,40,.06); }
  .card-header { background: #FFFFFF; font-weight: 600; color: #1F3864; border-bottom: 1px solid #EEF1F5; }
  .card-header .sub { font-weight: 400; color: #6B7A90; font-size: .78rem; margin-left: .4rem; }
  table.shiny-table { width: 100% !important; margin-bottom: 0; font-size: .84rem; }
  table.shiny-table th { background: #F1F4F9; color: #1F3864; font-weight: 600; border-color: #E6EAF0 !important; }
  table.shiny-table td { border-color: #EEF1F5 !important; vertical-align: top; }
  .table-striped > tbody > tr:nth-of-type(odd) > * { --bs-table-accent-bg: #FAFBFD; }
  caption { caption-side: bottom; font-size: .75rem; color: #6B7A90; padding-top: .4rem; }
  .bslib-value-box .value-box-title { font-size: .72rem; text-transform: uppercase; letter-spacing: .05em; opacity: .85; }
  .bslib-value-box .value-box-value { font-size: 1.7rem; font-weight: 700; }
  .bslib-value-box p { font-size: .78rem; margin: 0; opacity: .9; }
  .note { font-size: .78rem; color: #6B7A90; }
  .calc-bar { max-width: 520px; margin: .5rem auto 2rem; text-align: center; }
  .calc-bar .btn { padding: .8rem; font-size: 1.15rem; }
  .lv-strip { display: grid; grid-template-columns: repeat(4, 1fr); gap: .5rem; margin-bottom: 1rem; }
  @media (max-width: 767.98px) { .lv-strip { grid-template-columns: repeat(2, 1fr); } }
  .warn { color: #B42318; font-weight: 600; } .ok { color: #2E7D32; font-weight: 600; }
  .verdict-box { border-left: 5px solid #2E7D32; background: #F3FAF4; padding: .8rem 1rem; border-radius: .5rem; }
  .verdict-box.bad { border-left-color: #B42318; background: #FDF3F2; }
  .mock-pill { background: #FFF4E5; color: #9A4A00; border: 1px solid #F5C98B; border-radius: 999px; padding: .15rem .6rem; font-size: .72rem; }
  .irs--shiny .irs-bar, .irs--shiny .irs-single { background: #1F3864; border-color: #1F3864; }
  /* ---- phones and small tablets: always show the menu as a row of tabs ---- */
  @media (max-width: 991.98px) {
    .navbar-brand .brand-sub, .navbar .mock-pill { display: none; }
    .navbar .navbar-toggle, .navbar .navbar-toggler { display: none !important; }
    .card-body { overflow-x: auto; }
    table.shiny-table { font-size: .78rem; }
    .navbar-collapse { display: flex !important; flex-basis: 100%; }
    .navbar-nav { flex-direction: row !important; flex-wrap: wrap; gap: .15rem .9rem; padding: .25rem 0 .4rem; }
    .navbar-nav .nav-link { padding: .35rem 0 !important; font-size: .9rem; }
    .navbar-nav .dropdown-menu { position: absolute !important; z-index: 2000; }
    .bslib-value-box .value-box-value { font-size: 1.2rem; }
    .bslib-value-box { min-height: 0 !important; }
    .bslib-value-box .value-box-area { padding: .6rem .8rem !important; }
  }
"

two <- function(...) layout_columns(col_widths = c(6, 6), gap = "0.5rem", ...)
three <- function(...) layout_columns(col_widths = c(4, 4, 4), gap = "0.5rem", ...)
crd <- function(title, ..., sub = NULL) card(card_header(title, if (!is.null(sub)) span(class = "sub", sub)), card_body(fillable = FALSE, ...))

lever_card <- function(title, ...) card(card_header(title), card_body(fillable = FALSE, ...))

levers_page <- nav_panel("Levers",
  div(class = "note mb-2", "Set the levers below and press Calculate at the bottom of the page. The strip then shows the headline result, and the Summary tab (last) has the full picture. Group-level only - no individual is scored."),
  uiOutput("lv_strip"),
  layout_columns(col_widths = c(4, 4, 4),
    lever_card("Start here",
      div(class = "d-grid gap-2",
          actionButton("use_data", "Use mock data for assumptions", class = "btn-success"),
          actionButton("reset", "Reset to slide defaults", class = "btn-outline-primary"),
          actionButton("go_summary", "See the summary \u2192", class = "btn-primary")),
      div(class = "mt-2", uiOutput("data_status")),
      fileInput("datafile", "Upload a data file (optional)", accept = ".xlsx", buttonLabel = "Upload", placeholder = "BCM_PowerBI_Upload.xlsx")),
    lever_card("2% correction budget",
      sliderInput("budget_pct", "Budget (% of salary cost)", 0, 5, DEF$budget_pct, step = 0.1),
      sliderInput("ret_share", "Retention share (%) - rest to equity", 0, 100, DEF$ret_share, step = 5),
      numericInput("recipients", "People receiving retention corrections", DEF$recipients, min = 1)),
    lever_card("Retention target",
      sliderInput("target_rate", "Target regretted rate, B3+B4 (%)", 0, 15, DEF$target_rate, step = 0.1),
      two(numericInput("mult_low", "Replacement x salary (low)", DEF$mult_low, min = 0, step = 0.1),
          numericInput("mult_high", "Replacement x salary (high)", DEF$mult_high, min = 0, step = 0.1)))
  ),
  layout_columns(col_widths = c(4, 4, 4),
    lever_card("Bench levers",
      three(numericInput("placed", "Placed faster", DEF$placed, min = 0),
            numericInput("reskilled", "Reskilled", DEF$reskilled, min = 0),
            numericInput("redeployed", "Redeployed", DEF$redeployed, min = 0)),
      three(numericInput("bench_pct", "Bench %", DEF$bench_pct, min = 0, max = 100),
            numericInput("cost_cut", "Cost cut %", DEF$cost_cut, min = 0, max = 100),
            numericInput("legacy_share", "Legacy %", DEF$legacy_share, min = 0, max = 100))),
    lever_card("Pay assumptions (Rs lakh / year)",
      three(numericInput("avg_sal", "BU avg", DEF$avg_sal, min = 0),
            numericInput("b3b4_sal", "B3/B4 avg", DEF$b3b4_sal, min = 0),
            numericInput("bench_sal", "Bench avg", DEF$bench_sal, min = 0)),
      div(class = "note", "Optional extra costs (keep 0 to match the slide):"),
      two(numericInput("reskill_cost", "Reskilling / person (Rs L)", DEF$reskill_cost, min = 0, step = 0.1),
          numericInput("other_cost", "Other costs (Rs cr)", DEF$other_cost, min = 0, step = 0.5))),
    lever_card("Workforce (from the case)",
      numericInput("hc", "BCM headcount", DEF$hc, min = 1),
      two(numericInput("b3_hc", "B3 headcount", DEF$b3_hc, min = 0), numericInput("b3_att", "B3 attrition %", DEF$b3_att, min = 0, max = 100)),
      two(numericInput("b4_hc", "B4 headcount", DEF$b4_hc, min = 0), numericInput("b4_att", "B4 attrition %", DEF$b4_att, min = 0, max = 100)),
      two(numericInput("overall_att", "BU attrition %", DEF$overall_att, min = 0, max = 100), numericInput("reg_share", "Regretted share %", DEF$reg_share, min = 0, max = 100)))
  ),
  div(class = "calc-bar",
      actionButton("calculate", "Calculate", class = "btn-warning btn-lg fw-bold w-100"),
      uiOutput("calc_status"))
)

ui <- page_navbar(
  title = span("NovaServe BCM", span(class = "brand-sub", "People Strategy Simulator")),
  id = "nav", theme = THEME, fillable = FALSE, bg = "#1F3864",
  header = tags$head(tags$style(HTML(CSS))),
  levers_page,
  nav_menu("Plan detail",
    nav_panel("Calculation steps", crd("Every step, its formula and its exact result", tableOutput("steps"))),
    nav_panel("Bench path",
      layout_columns(col_widths = c(5, 7),
        crd("Checks", uiOutput("bench_checks"), tableOutput("bench_tbl")),
        crd("From today's bench to the target", plotOutput("bench_plot", height = "360px")))),
    nav_panel("Sensitivity",
      crd("Net annual return (Rs cr)", tableOutput("sens1"), sub = "by exits avoided and replacement multiplier; negative = costs more than it saves"),
      crd("Retention correction per person", tableOutput("sens2"), sub = "% of B3/B4 salary, by split and number of recipients"))
  ),
  nav_menu("Mock data insights",
    nav_panel("Data baseline", crd("Mock data vs slide assumptions", tableOutput("d_base"), sub = "current-year exits annualised")),
    nav_panel("Hotspots",
      layout_columns(col_widths = c(6, 6),
        crd("Manager effect", tableOutput("d_mgr")),
        crd("'My manager supports my growth'", tableOutput("d_eng"), sub = "% favourable")),
      layout_columns(col_widths = c(6, 6),
        crd("Regretted attrition by legacy entity", tableOutput("d_ent"), sub = "annualised"),
        crd("Regretted exits by skill family", tableOutput("d_skill"), sub = "current year, top 8")),
      crd("Exit-interview reasons", tableOutput("d_reasons"), sub = "multi-select, % of interviews")),
    nav_panel("Pay equity",
      crd("Median compa-ratio by legacy entity and band", tableOutput("d_compa"), sub = "salary / grade-country median; below 1.00 = under median"),
      layout_columns(col_widths = c(6, 6),
        crd("Retention pool: top-rated B3/B4 below market",
            two(sliderInput("ret_thr", "Count below compa-ratio", 0.80, 1.05, 1.00, step = 0.01),
                sliderInput("ret_to", "Lift to compa-ratio", 0.90, 1.10, 1.00, step = 0.01)),
            tableOutput("d_ret")),
        crd("Equity pool: acquired-entity staff below a floor",
            two(sliderInput("eq_floor", "Equity floor (compa-ratio)", 0.80, 1.00, 0.90, step = 0.01),
                div(style = "padding-top:1.6rem;", checkboxInput("eq_b34", "Only B3 and B4", TRUE))),
            tableOutput("d_eq")))),
    nav_panel("Bench & skills",
      layout_columns(col_widths = c(7, 5),
        crd("Bench by skill category", tableOutput("d_bench")),
        crd("Days unbilled", tableOutput("d_days"))),
      crd("Open GenAI / data / cloud roles", tableOutput("d_req"))),
    nav_panel("Exit themes (NLP)",
      div(class = "mb-2", span(class = "mock-pill", "Mock comments - synthetic, generated from the coded reasons"),
          span(class = "note ms-2", "Themes come from the keyword lexicon in sheet Theme_Lexicon; edit it in Excel to refine.")),
      uiOutput("nlp_kpis"),
      layout_columns(col_widths = c(6, 6),
        crd("Broader themes in the comments", plotOutput("nlp_plot", height = "300px")),
        crd("Theme shares", tableOutput("nlp_themes"))),
      crd("What the coded reason misses", tableOutput("nlp_coded")),
      layout_columns(col_widths = c(4, 4, 4),
        crd("Most frequent words", tableOutput("nlp_words")),
        crd("Most frequent word pairs", tableOutput("nlp_bigrams")),
        crd("Themes that appear together", tableOutput("nlp_pairs"))),
      crd("Read example comments",
          two(uiOutput("nlp_pick"), numericInput("nlp_n", "How many", 5, min = 1, max = 20)),
          tableOutput("nlp_examples"))),
    nav_panel("HR ops",
      layout_columns(col_widths = c(5, 7),
        crd("HR tickets per month", tableOutput("d_tix")),
        crd("Current-year tickets by category", tableOutput("d_tixcat"))))
  ),
  nav_panel("Assumptions",
    crd("What is from the case, and what is assumed",
      tags$ul(
        tags$li("Case figures: headcount, band attrition, regretted share, bench % and legacy-skill share."),
        tags$li("Salaries and the replacement multiplier are planning assumptions (the case gives none); Finance replaces them."),
        tags$li("Exits avoided = baseline regretted exits in B3+B4 minus the target rate x B3+B4 headcount."),
        tags$li("Bench saving = people taken off the bench by the three levers x bench salary, checked against the CFO's % target."),
        tags$li("The attrition result comes from the whole plan (managers, careers, pay); comparison groups show how much pay contributed."),
        tags$li("Base-pay corrections recur every year; so does the avoided replacement cost for every year people stay."),
        tags$li("Mock-data insights and exit comments are synthetic and illustrative.")))
  ),
  nav_panel("Summary",
    div(class = "note mb-2", "Illustrative planning model. Results reflect the levers as of your last Calculate. Group-level only - no individual is scored."),
    three(uiOutput("t_cost"), uiOutput("t_s1"), uiOutput("t_s2")),
    two(uiOutput("t_net"), uiOutput("t_roi")),
    uiOutput("verdict"),
    layout_columns(col_widths = c(5, 7),
      crd("Correction size", tableOutput("conc"), sub = "concentrated vs spread"),
      crd("Three success measures", tableOutput("measures")))
  ),
  nav_spacer(),
  nav_item(span(class = "mock-pill", "Illustrative model"))
)

# -------------------------------- SERVER --------------------------------
server <- function(input, output, session) {

  observeEvent(input$go_summary, nav_select("nav", "Summary"))

  output$lv_strip <- renderUI({
    x <- v()
    div(class = "lv-strip",
      tile("Budget", cr(x$budget_cr), paste0(pct(x$i$ret_share, 0), " retention / ", pct(100 - x$i$ret_share, 0), " equity"), "#b42318"),
      tile("Exits avoided", num(x$avoided), paste0("B3+B4: ", num(x$reg_base), " -> ", num(x$reg_target), " a year"), "#1f3864"),
      tile("Total saving", paste0(cr(x$save_low, 0), "-", sub("Rs ", "", cr(x$save_high, 0))), "retention + bench", "#2e7d32"),
      tile("Net return", paste0(cr(x$net_low, 0), "-", sub("Rs ", "", cr(x$net_high, 0))),
           if (is.na(x$roi_low)) "" else paste0(num(x$roi_low, 1), "x-", num(x$roi_high, 1), "x per rupee"),
           if (x$net_low >= 0) "#1f3864" else "#b42318"))
  })
  # ------------------------------- data -------------------------------
  dat <- reactive({
    if (!is.null(input$datafile)) return(try_load(input$datafile$datapath))
    if (file.exists(DATA_FILE)) return(try_load(DATA_FILE))
    NULL
  })
  need_d <- function() { d <- dat(); validate(need(!is.null(d), "Load BCM_PowerBI_Upload.xlsx (upload it, or put it next to app.R).")); d }

  output$data_status <- renderUI({
    d <- dat()
    if (is.null(d)) div(class = "warn", "No data loaded - using slide assumptions.")
    else div(class = "ok", paste0("Mock data loaded: ", num(d$hc), " employees, ", num(nrow(d$X)), " exits."))
  })

  observeEvent(input$use_data, {
    d <- dat(); if (is.null(d)) return()
    rec <- sum(d$top_b34$Compa_Ratio < input$ret_thr)
    upd <- list(hc = d$hc, b3_hc = d$b3_hc, b4_hc = d$b4_hc,
                b3_att = round(d$b3_att, 1), b4_att = round(d$b4_att, 1),
                overall_att = round(d$overall_att, 1), reg_share = round(d$reg_share, 1),
                avg_sal = round(d$avg_sal, 1), b3b4_sal = round(d$b3b4_sal, 1), bench_sal = round(d$bench_sal, 1),
                bench_pct = round(d$bench_pct, 1), legacy_share = round(d$legacy_share, 1), recipients = rec)
    for (n in names(upd)) updateNumericInput(session, n, value = upd[[n]])
    showNotification("Assumptions now come from the mock data. Use 'Reset to slide defaults' to go back.", type = "message")
  })

  output$d_base <- renderTable({
    d <- need_d()
    data.frame(
      Metric = c("Headcount", "B3 attrition % (annualised)", "B4 attrition %", "BU attrition %", "Regretted share of exits %",
                 "Average salary (Rs L)", "B3/B4 average salary (Rs L)", "Bench average salary (Rs L)",
                 "Bench % of BU", "Legacy-skill share of bench %", "Untrained new managers",
                 "Manager effect (team attrition ratio)", "Open GenAI/data/cloud roles", "Tickets per month (current)"),
      `From mock data` = c(num(d$hc), pct(d$b3_att), pct(d$b4_att), pct(d$overall_att), pct(d$reg_share),
                           num(d$avg_sal, 1), num(d$b3b4_sal, 1), num(d$bench_sal, 1),
                           pct(d$bench_pct), pct(d$legacy_share), num(d$n_untrained),
                           paste0(num(d$mgr_ratio, 2), "x"), num(d$req_last),
                           num(max(d$tickets$per_month))),
      `Slide assumption` = c("6,200", "27%", "22%", "21%", "38%", "14", "15", "10", "11%", "58%", "~180", "1.6x", "~310", "~1,150"),
      check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_mgr <- renderTable({
    d <- need_d()
    data.frame(Group = c("Untrained new managers", "All other managers"),
               Managers = c(num(d$n_untrained), num(nrow(d$M) - d$n_untrained)),
               `Team attrition (annualised)` = c(pct(d$att_untrained * 100), pct(d$att_others * 100)),
               `One-on-ones per month` = c(num(d$oo_untrained, 2), num(d$oo_others, 2)),
               check.names = FALSE)
  }, striped = TRUE, bordered = TRUE, caption = "Ratio shown on the Data baseline tab")

  output$d_ent <- renderTable({
    d <- need_d(); E <- d$E; cur <- d$cur
    ents <- sort(unique(E$Source_Entity))
    data.frame(Entity = ents,
               Headcount = sapply(ents, function(e) num(sum(E$Source_Entity == e))),
               `Regretted exits / yr` = sapply(ents, function(e) num(sum(cur$Source_Entity == e & cur$Regretted == "Yes") * d$ann)),
               `Regretted rate` = sapply(ents, function(e) pct(sum(cur$Source_Entity == e & cur$Regretted == "Yes") * d$ann / sum(E$Source_Entity == e) * 100)),
               check.names = FALSE, row.names = NULL)
  }, striped = TRUE, bordered = TRUE)

  output$d_skill <- renderTable({
    d <- need_d(); r <- d$cur[d$cur$Regretted == "Yes", ]
    t <- sort(table(r$Skill_Family), decreasing = TRUE)[1:min(8, length(unique(r$Skill_Family)))]
    data.frame(`Skill family` = names(t), `Regretted exits (YTD)` = as.integer(t), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_eng <- renderTable({
    d <- need_d(); G <- d$G
    yrs <- sort(unique(G$Survey_Year))
    out <- data.frame(Survey = yrs, `All staff` = sapply(yrs, function(y) pct(mean(G$Favourable[G$Survey_Year == y] == "Yes") * 100, 0)), check.names = FALSE)
    for (c in c("Untrained new manager", "Other manager")) {
      out[[c]] <- sapply(yrs, function(y) { s <- G$Favourable[G$Survey_Year == y & G$Manager_Cohort == c]
        if (length(s) < 10) "n/a" else pct(mean(s == "Yes") * 100, 0) })
    }
    out
  }, striped = TRUE, bordered = TRUE)

  output$d_reasons <- renderTable({
    d <- need_d(); I <- d$I
    cols <- c(Compensation = "Reason_Compensation", `Career growth / role clarity` = "Reason_Career_Growth",
              `Manager relationship` = "Reason_Manager", `New-technology work` = "Reason_New_Tech", `Personal only` = "Reason_Personal_Only")
    data.frame(Reason = names(cols), `% of interviews` = sapply(cols, function(c) pct(mean(I[[c]], na.rm = TRUE) * 100, 0)),
               check.names = FALSE, row.names = NULL)
  }, striped = TRUE, bordered = TRUE, caption = "Based only on leavers who completed an interview")

  output$d_compa <- renderTable({
    d <- need_d(); E <- d$E
    bands <- c("B1-B2", "B3", "B4", "B5+"); ents <- sort(unique(E$Source_Entity))
    out <- data.frame(Entity = ents)
    for (b in bands) out[[b]] <- sapply(ents, function(e) num(median(E$Compa_Ratio[E$Source_Entity == e & E$Band_Group == b]), 3))
    out
  }, striped = TRUE, bordered = TRUE)

  output$d_ret <- renderTable({
    d <- need_d(); x <- v(); t <- d$top_b34
    el <- t[t$Compa_Ratio < input$ret_thr, ]
    gap <- pmax(0, input$ret_to * el$Grade_Country_Median_INR - el$Annual_CTC_INR)
    cost_cr <- sum(gap) / 1e7
    data.frame(Item = c("Top-two-rated B3/B4", "Of whom below the threshold", "Cost to lift them all (Rs cr)",
                        "Average lift per person", "Retention pool (Rs cr)", "Pool covers"),
               Value = c(num(nrow(t)), num(nrow(el)), num(cost_cr, 2),
                         if (nrow(el)) paste0(lk(mean(gap) / 1e5, 2), " (", pct(mean(gap / el$Annual_CTC_INR) * 100), " of salary)") else "-",
                         num(x$ret_cr, 2),
                         if (cost_cr > 0) pct(min(100, x$ret_cr / cost_cr * 100), 0) else "100%"),
               check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_eq <- renderTable({
    d <- need_d(); x <- v(); E <- d$E
    a <- E[!grepl("^NovaServe", E$Source_Entity), ]
    if (isTRUE(input$eq_b34)) a <- a[a$Band_Group %in% c("B3", "B4"), ]
    el <- a[a$Compa_Ratio < input$eq_floor, ]
    gap <- pmax(0, input$eq_floor * el$Grade_Country_Median_INR - el$Annual_CTC_INR)
    cost_cr <- sum(gap) / 1e7
    data.frame(Item = c("Acquired-entity staff in scope", "Below the floor", "Cost to lift to the floor (Rs cr)",
                        "Equity pool (Rs cr)", "Pool covers", "Note"),
               Value = c(num(nrow(a)), num(nrow(el)), num(cost_cr, 2), num(x$eq_cr, 2),
                         if (cost_cr > 0) pct(min(100, x$eq_cr / cost_cr * 100), 0) else "100%",
                         "If the pool can't cover all, prioritise the largest verified gaps; the rest needs the grade framework"),
               check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_bench <- renderTable({
    d <- need_d(); B <- d$B
    t <- table(B$Skill_Category)
    data.frame(Category = names(t), People = as.integer(t), Share = pct(as.numeric(t) / nrow(B) * 100),
               `Annual salary cost (Rs cr)` = sapply(names(t), function(k) num(sum(B$Annual_CTC_INR[B$Skill_Category == k]) / 1e7, 1)),
               check.names = FALSE, row.names = NULL)
  }, striped = TRUE, bordered = TRUE,
     caption = "Bench last year: see Data baseline. Total annual salary of the current bench is the cost base for the 30% target.")

  output$d_days <- renderTable({
    d <- need_d(); b <- d$B$Days_Unbilled
    br <- cut(b, c(30, 60, 90, 120, 180, Inf), right = TRUE, labels = c("31-60", "61-90", "91-120", "121-180", "180+"))
    t <- table(br)
    data.frame(`Days unbilled` = names(t), People = as.integer(t), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_req <- renderTable({
    d <- need_d(); R <- d$R; R$Snap <- as.character(as.Date(R$Snapshot_Date))
    hot <- R[R$GenAI_Data_Cloud == "Yes", ]
    snaps <- sort(unique(R$Snap))
    data.frame(Snapshot = snaps,
               `GenAI/data/cloud roles open` = sapply(snaps, function(s) sum(hot$Snap == s)),
               `Planned as external hire` = sapply(snaps, function(s) sum(hot$Snap == s & hot$Hiring_Preference == "External")),
               `Average days open` = sapply(snaps, function(s) num(mean(hot$Days_Open[hot$Snap == s]))),
               check.names = FALSE, row.names = NULL)
  }, striped = TRUE, bordered = TRUE)


  # --------------------------- exit themes (NLP) ---------------------------
  nlp <- reactive({
    d <- need_d()
    validate(need(!is.null(d$C), "This workbook has no Exit_Comments / Theme_Lexicon sheets."))
    C <- d$C[!is.na(d$C$Exit_Comment) & nchar(d$C$Exit_Comment) > 0, ]
    H <- theme_hits(C$Exit_Comment, d$LEX); if (is.null(dim(H))) H <- matrix(H, nrow = nrow(C))
    colnames(H) <- d$LEX$Theme
    list(C = C, H = H, tok = tokens(C$Exit_Comment), LEX = d$LEX)
  })

  output$nlp_kpis <- renderUI({
    z <- nlp(); n <- nrow(z$C); k <- rowSums(z$H)
    three(tile("Comments analysed", num(n), "completed exit interviews with text", "#1f3864"),
          tile("Themes per comment", num(mean(k), 2), "average; most leavers give more than one reason", "#1f3864"),
          tile("No theme matched", pct(mean(k == 0) * 100), "add keywords in Theme_Lexicon to cover these", if (mean(k == 0) > 0) "#e36c09" else "#2e7d32"))
  })

  theme_tbl <- reactive({
    z <- nlp(); C <- z$C; H <- z$H
    sh <- function(idx) if (sum(idx) < 10) NA else colMeans(H[idx, , drop = FALSE]) * 100
    all <- colMeans(H) * 100
    reg <- sh(C$Regretted == "Yes"); b34 <- sh(C$Band_Group %in% c("B3", "B4"))
    out <- data.frame(Theme = colnames(H), Comments = colSums(H), All = all,
                      Regretted = if (length(reg) == 1) NA else reg, `B3 and B4` = if (length(b34) == 1) NA else b34,
                      check.names = FALSE, row.names = NULL)
    out[order(-out$Comments), ]
  })

  output$nlp_plot <- renderPlot({
    t <- theme_tbl(); t <- t[order(t$All), ]
    par(mar = c(4, 16, 1, 2))
    bp <- barplot(t$All, names.arg = t$Theme, horiz = TRUE, las = 1, col = "#2f5597", border = NA,
                  xlab = "% of comments mentioning the theme", xlim = c(0, max(t$All) * 1.2))
    text(t$All, bp, labels = pct(t$All, 0), pos = 4, cex = 0.85)
  })

  output$nlp_themes <- renderTable({
    t <- theme_tbl()
    f <- function(x) ifelse(is.na(x), "hidden (<10)", pct(x, 0))
    data.frame(Theme = t$Theme, Comments = as.integer(t$Comments), `% of all` = f(t$All),
               `% of regretted leavers` = f(t$Regretted), `% of B3 and B4` = f(t$`B3 and B4`), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE, caption = "Multi-theme: a comment can count under several themes. Groups under 10 are hidden.")

  output$nlp_coded <- renderTable({
    z <- nlp(); C <- z$C; H <- z$H
    work <- colnames(H)[!grepl("personal", colnames(H), ignore.case = TRUE)]
    codes <- sort(unique(C$Primary_Reason_Coded))
    data.frame(`Coded primary reason` = codes,
               Comments = sapply(codes, function(k) sum(C$Primary_Reason_Coded == k)),
               `Also mention another work theme` = sapply(codes, function(k) {
                 idx <- C$Primary_Reason_Coded == k
                 if (sum(idx) < 10) return("hidden (<10)")
                 own <- H[idx, work, drop = FALSE]
                 pct(mean(rowSums(own) >= ifelse(grepl("personal", k, ignore.case = TRUE), 1, 2)) * 100, 0) }),
               check.names = FALSE, row.names = NULL)
  }, striped = TRUE, bordered = TRUE,
     caption = "For 'Personal reasons': share whose text names any work theme. For other codes: share naming two or more work themes.")

  output$nlp_words <- renderTable({
    w <- sort(table(unlist(nlp()$tok)), decreasing = TRUE)[1:15]
    data.frame(Word = names(w), Count = as.integer(w))
  }, striped = TRUE, bordered = TRUE)

  output$nlp_bigrams <- renderTable({
    bg <- unlist(lapply(nlp()$tok, function(z) if (length(z) > 1) paste(z[-length(z)], z[-1]) else character(0)))
    b <- sort(table(bg), decreasing = TRUE)[1:15]
    data.frame(`Word pair` = names(b), Count = as.integer(b), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$nlp_pairs <- renderTable({
    H <- nlp()$H; th <- colnames(H); res <- NULL
    for (a in 1:(length(th) - 1)) for (b in (a + 1):length(th)) {
      n <- sum(H[, a] & H[, b]); if (n > 0) res <- rbind(res, data.frame(`Theme A` = th[a], `Theme B` = th[b], Comments = n, check.names = FALSE))
    }
    if (is.null(res)) return(data.frame(Note = "No overlapping themes"))
    head(res[order(-res$Comments), ], 8)
  }, striped = TRUE, bordered = TRUE)

  output$nlp_pick <- renderUI({ selectInput("nlp_theme", "Theme", choices = colnames(nlp()$H)) })

  output$nlp_examples <- renderTable({
    z <- nlp(); req(input$nlp_theme)
    idx <- which(z$H[, input$nlp_theme])
    if (!length(idx)) return(data.frame(Note = "No comments for this theme"))
    idx <- head(idx, max(1, input$nlp_n))
    data.frame(Band = z$C$Band_Group[idx], Regretted = z$C$Regretted[idx], Comment = z$C$Exit_Comment[idx])
  }, striped = TRUE, bordered = TRUE)

  output$d_tix <- renderTable({
    d <- need_d(); t <- d$tickets
    data.frame(Period = t$Period, Tickets = num(t$Ticket_ID), `Per month` = num(t$per_month), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$d_tixcat <- renderTable({
    d <- need_d(); T <- d$T; cp <- grep("Current", unique(T$Period), value = TRUE)[1]
    t <- sort(table(T$Category[T$Period == cp]), decreasing = TRUE)
    data.frame(Category = names(t), Tickets = as.integer(t), Share = pct(as.numeric(t) / sum(t) * 100), check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)


  observeEvent(input$reset, {
    for (n in names(DEF)) {
      if (n %in% c("target_rate", "budget_pct", "ret_share")) updateSliderInput(session, n, value = DEF[[n]])
      else updateNumericInput(session, n, value = DEF[[n]])
    }
  })

  # ---- results only update when Calculate is pressed ----
  snap <- eventReactive(input$calculate, setNames(lapply(names(DEF), function(n) input[[n]]), names(DEF)))
  dirty <- reactiveVal(FALSE)
  observeEvent(lapply(names(DEF), function(n) input[[n]]), dirty(TRUE), ignoreInit = TRUE)
  observeEvent(input$calculate, dirty(FALSE), priority = -1)
  output$calc_status <- renderUI({
    if (is.null(input$calculate) || input$calculate == 0) div(class = "note mt-1", "Results appear after you press Calculate.")
    else if (dirty()) div(class = "warn mt-1", "Levers changed - press Calculate to update the results.")
    else div(class = "ok mt-1", "Results are up to date.")
  })

  v <- reactive({
    validate(need(!is.null(input$calculate) && input$calculate > 0, "Set the levers on the Levers tab, then press Calculate."))
    sv <- snap()
    g <- function(x) { y <- sv[[x]]; if (is.null(y) || is.na(y)) 0 else y }
    r <- list(i = sv)
    # salary and budget
    r$salary_cr   <- g("hc") * g("avg_sal") / 100
    r$budget_cr   <- r$salary_cr * g("budget_pct") / 100
    r$ret_cr      <- r$budget_cr * g("ret_share") / 100
    r$eq_cr       <- r$budget_cr - r$ret_cr
    # retention
    r$b34_hc      <- g("b3_hc") + g("b4_hc")
    r$b3_exits    <- g("b3_hc") * g("b3_att") / 100
    r$b4_exits    <- g("b4_hc") * g("b4_att") / 100
    r$b34_exits   <- r$b3_exits + r$b4_exits
    r$reg_base    <- r$b34_exits * g("reg_share") / 100
    r$rate_base   <- if (r$b34_hc > 0) r$reg_base / r$b34_hc * 100 else 0
    r$reg_target  <- r$b34_hc * g("target_rate") / 100
    r$avoided     <- max(0, r$reg_base - r$reg_target)
    r$repl_low    <- g("b3b4_sal") * g("mult_low")
    r$repl_high   <- g("b3b4_sal") * g("mult_high")
    r$s1_low      <- r$avoided * r$repl_low / 100
    r$s1_high     <- r$avoided * r$repl_high / 100
    # per 10% cut, BU-wide
    r$bu_reg      <- g("hc") * g("overall_att") / 100 * g("reg_share") / 100
    r$ten_pct     <- r$bu_reg * 0.10
    r$ten_low     <- r$ten_pct * r$repl_low / 100
    r$ten_high    <- r$ten_pct * r$repl_high / 100
    # bench
    r$bench_n     <- g("hc") * g("bench_pct") / 100
    r$bench_cost  <- r$bench_n * g("bench_sal") / 100
    r$target_off  <- r$bench_n * g("cost_cut") / 100
    r$target_sav  <- r$bench_cost * g("cost_cut") / 100
    r$levers      <- g("placed") + g("reskilled") + g("redeployed")
    r$s2          <- r$levers * g("bench_sal") / 100
    r$bench_after <- r$bench_n - r$levers
    r$bench_after_pct <- if (g("hc") > 0) r$bench_after / g("hc") * 100 else 0
    r$cut_achieved <- if (r$bench_n > 0) r$levers / r$bench_n * 100 else 0
    r$legacy_n    <- r$bench_n * g("legacy_share") / 100
    r$nonlegacy_n <- r$bench_n - r$legacy_n
    # extra costs
    r$extra_cr    <- g("reskilled") * g("reskill_cost") / 100 + g("other_cost")
    r$cost_total  <- r$budget_cr + r$extra_cr
    # totals
    r$save_low    <- r$s1_low + r$s2
    r$save_high   <- r$s1_high + r$s2
    r$net_low     <- r$save_low - r$cost_total
    r$net_high    <- r$save_high - r$cost_total
    r$roi_low     <- if (r$cost_total > 0) r$save_low / r$cost_total else NA
    r$roi_high    <- if (r$cost_total > 0) r$save_high / r$cost_total else NA
    # correction size
    r$per_person_L <- if (g("recipients") > 0) r$ret_cr * 100 / g("recipients") else 0
    r$per_person_pct <- if (g("b3b4_sal") > 0) r$per_person_L / g("b3b4_sal") * 100 else 0
    r$spread_pct  <- if (r$salary_cr > 0) r$ret_cr / r$salary_cr * 100 else 0
    r
  })

  output$t_cost <- renderUI({ x <- v(); tile("Cost: correction budget", cr(x$budget_cr),
      paste0("retention ", cr(x$ret_cr), " + equity ", cr(x$eq_cr),
             if (x$extra_cr > 0) paste0("; extra ", cr(x$extra_cr)) else ""), "#b42318") })
  output$t_s1 <- renderUI({ x <- v(); tile("Saving 1: regretted exits avoided",
      paste0(cr(x$s1_low), " - ", sub("Rs ", "", cr(x$s1_high))),
      paste0(num(x$avoided, 1), " fewer exits x ", lk(x$repl_low), "-", sub("Rs ", "", lk(x$repl_high))), "#2e7d32") })
  output$t_s2 <- renderUI({ x <- v(); tile("Saving 2: bench cost reduced", cr(x$s2),
      paste0(num(x$levers), " fewer on bench x ", lk(x$i$bench_sal)), "#2e7d32") })
  output$t_net <- renderUI({ x <- v(); col <- if (x$net_low >= 0) "#1f3864" else "#b42318"
      tile("Net annual return", paste0(cr(x$net_low), " - ", sub("Rs ", "", cr(x$net_high))),
           "total savings minus all costs", col) })
  output$t_roi <- renderUI({ x <- v()
      tile("Return per rupee spent",
           if (is.na(x$roi_low)) "n/a" else paste0(num(x$roi_low, 2), "x - ", num(x$roi_high, 2), "x"),
           "total savings / total cost", "#1f3864") })

  output$verdict <- renderUI({
    x <- v()
    covers <- x$s1_low >= x$budget_cr
    covers_hi <- x$s1_high >= x$budget_cr
    msg1 <- if (covers) span(class = "ok", "The retention saving alone covers the budget, even at the low estimate.")
            else if (covers_hi) span(class = "warn", "The retention saving covers the budget only at the high estimate.")
            else span(class = "warn", "The retention saving alone does NOT cover the budget.")
    tags$div(class = if (covers) "verdict-box mb-3" else "verdict-box bad mb-3",
      p(class = "mb-1", msg1, " Retention saving ", cr(x$s1_low), " - ", sub("Rs ", "", cr(x$s1_high)),
        " vs budget ", cr(x$budget_cr), ". Bench saving of ", cr(x$s2), " comes on top."),
      p("Each 10% cut in BU-wide regretted exits = about ", num(x$ten_pct, 1),
        " fewer replacements = ", cr(x$ten_low), " - ", sub("Rs ", "", cr(x$ten_high)), "."))
  })

  output$conc <- renderTable({
    x <- v()
    data.frame(
      `Approach` = c("Concentrated", "Spread across everyone"),
      `People` = c(num(x$i$recipients), num(x$i$hc)),
      `Per person` = c(lk(x$per_person_L, 2), lk(x$ret_cr * 100 / max(1, x$i$hc), 2)),
      `Raise` = c(pct(x$per_person_pct), pct(x$spread_pct, 2)),
      check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$measures <- renderTable({
    x <- v()
    data.frame(
      Measure = c("1. Regretted attrition rate, B3+B4", "2. Manager effectiveness", "3. Bench (net cost)"),
      Baseline = c(paste0(pct(x$rate_base), " (", num(x$reg_base), " exits/yr)"), "49%",
                   paste0(pct(x$i$bench_pct), " (", num(x$bench_n), " people, ", cr(x$bench_cost), ")")),
      Target = c(paste0(pct(x$i$target_rate), " (", num(x$reg_target), " exits, ", num(x$avoided), " fewer)"), "65%+",
                 paste0(pct(x$bench_after_pct), " (cost -", pct(x$cut_achieved, 0), ")")),
      check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$steps <- renderTable({
    x <- v(); i <- x$i
    data.frame(
      Step = c("Total salary cost", "Correction budget", "Retention pool", "Equity pool",
               "B3 exits", "B4 exits", "B3+B4 exits", "Regretted exits (baseline)",
               "Regretted rate (baseline)", "Regretted exits (target)", "Exits avoided",
               "Replacement cost per exit", "Saving 1: retention",
               "BU regretted exits", "Per 10% cut",
               "Bench people", "Bench cost", "CFO target: people off bench", "CFO target: saving",
               "Levers: people off bench", "Saving 2: bench", "Extra costs",
               "Total cost", "Total saving", "Net return", "Return per rupee"),
      Formula = c(
        paste0(num(i$hc), " x ", lk(i$avg_sal)),
        paste0(cr(x$salary_cr), " x ", pct(i$budget_pct)),
        paste0(cr(x$budget_cr), " x ", pct(i$ret_share, 0)),
        paste0(cr(x$budget_cr), " - ", cr(x$ret_cr)),
        paste0(num(i$b3_hc), " x ", pct(i$b3_att, 0)),
        paste0(num(i$b4_hc), " x ", pct(i$b4_att, 0)),
        paste0(num(x$b3_exits, 1), " + ", num(x$b4_exits, 1)),
        paste0(num(x$b34_exits, 1), " x ", pct(i$reg_share, 0)),
        paste0(num(x$reg_base, 1), " / ", num(x$b34_hc)),
        paste0(num(x$b34_hc), " x ", pct(i$target_rate)),
        paste0(num(x$reg_base, 1), " - ", num(x$reg_target, 1)),
        paste0(lk(i$b3b4_sal), " x ", i$mult_low, " to ", i$mult_high),
        paste0(num(x$avoided, 1), " x ", lk(x$repl_low), " to ", lk(x$repl_high)),
        paste0(num(i$hc), " x ", pct(i$overall_att, 0), " x ", pct(i$reg_share, 0)),
        paste0(num(x$bu_reg, 1), " x 10% = ", num(x$ten_pct, 1), " exits x replacement cost"),
        paste0(num(i$hc), " x ", pct(i$bench_pct, 0)),
        paste0(num(x$bench_n, 1), " x ", lk(i$bench_sal)),
        paste0(num(x$bench_n, 1), " x ", pct(i$cost_cut, 0)),
        paste0(cr(x$bench_cost, 2), " x ", pct(i$cost_cut, 0)),
        paste0(i$placed, " placed + ", i$reskilled, " reskilled + ", i$redeployed, " redeployed"),
        paste0(num(x$levers), " x ", lk(i$bench_sal)),
        paste0(i$reskilled, " x ", lk(i$reskill_cost), " + ", cr(i$other_cost)),
        paste0(cr(x$budget_cr, 2), " + ", cr(x$extra_cr, 2)),
        paste0("Saving 1 + Saving 2"),
        "Total saving - total cost",
        "Total saving / total cost"),
      Result = c(cr(x$salary_cr, 2), cr(x$budget_cr, 2), cr(x$ret_cr, 2), cr(x$eq_cr, 2),
                 num(x$b3_exits, 1), num(x$b4_exits, 1), num(x$b34_exits, 1), num(x$reg_base, 1),
                 pct(x$rate_base, 2), num(x$reg_target, 1), num(x$avoided, 1),
                 paste0(lk(x$repl_low, 2), " to ", lk(x$repl_high, 2)),
                 paste0(cr(x$s1_low, 2), " to ", cr(x$s1_high, 2)),
                 num(x$bu_reg, 1),
                 paste0(cr(x$ten_low, 2), " to ", cr(x$ten_high, 2)),
                 num(x$bench_n, 1), cr(x$bench_cost, 2), num(x$target_off, 1), cr(x$target_sav, 2),
                 num(x$levers), cr(x$s2, 2), cr(x$extra_cr, 2),
                 cr(x$cost_total, 2),
                 paste0(cr(x$save_low, 2), " to ", cr(x$save_high, 2)),
                 paste0(cr(x$net_low, 2), " to ", cr(x$net_high, 2)),
                 if (is.na(x$roi_low)) "n/a" else paste0(num(x$roi_low, 2), "x to ", num(x$roi_high, 2), "x")),
      check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$bench_checks <- renderUI({
    x <- v(); i <- x$i
    chk <- function(ok, good, bad) if (ok) p(span(class = "ok", "OK: "), good) else p(span(class = "warn", "Check: "), bad)
    tagList(
      chk(x$levers >= x$target_off - 0.5,
          paste0("The levers take ", num(x$levers), " people off the bench, meeting the CFO target of ~", num(x$target_off), "."),
          paste0("The levers take ", num(x$levers), " people off the bench, short of the CFO target of ~", num(x$target_off), ".")),
      chk(i$placed <= x$nonlegacy_n,
          paste0("Placed faster (", i$placed, ") fits within the ~", num(x$nonlegacy_n), " non-legacy bench staff."),
          paste0("Placed faster (", i$placed, ") is more than the ~", num(x$nonlegacy_n), " non-legacy bench staff.")),
      chk(i$reskilled + i$redeployed <= x$legacy_n,
          paste0("Reskilled + redeployed (", i$reskilled + i$redeployed, ") fits within the ~", num(x$legacy_n), " legacy-skill staff."),
          paste0("Reskilled + redeployed (", i$reskilled + i$redeployed, ") is more than the ~", num(x$legacy_n), " legacy-skill staff.")),
      chk(x$levers <= x$bench_n,
          "The levers don't exceed the bench.", "The levers exceed the total bench.")
    )
  })

  output$bench_tbl <- renderTable({
    x <- v(); i <- x$i
    data.frame(
      Item = c("Bench today", "Legacy-skill bench", "Non-legacy bench", "Placed faster", "Reskilled",
               "Redeployed", "Total off bench", "Bench after", "Cost cut achieved", "Residual vs CFO target"),
      Value = c(paste0(num(x$bench_n), " (", pct(i$bench_pct, 0), ")"), num(x$legacy_n), num(x$nonlegacy_n),
                num(i$placed), num(i$reskilled), num(i$redeployed), num(x$levers),
                paste0(num(x$bench_after), " (", pct(x$bench_after_pct), ")"), pct(x$cut_achieved),
                num(max(0, x$target_off - x$levers))),
      check.names = FALSE)
  }, striped = TRUE, bordered = TRUE)

  output$bench_plot <- renderPlot({
    x <- v(); i <- x$i
    vals <- c(x$bench_n, -i$placed, -i$reskilled, -i$redeployed, x$bench_after)
    labs <- c("Bench today", "Placed", "Reskilled", "Redeployed", "Bench after")
    cols <- c("#1f3864", "#e36c09", "#2f5597", "#2e75b6", "#2e7d32")
    par(mar = c(4, 4, 1, 1))
    bp <- barplot(abs(vals), names.arg = labs, col = cols, border = NA, ylab = "People",
                  ylim = c(0, max(abs(vals)) * 1.15))
    text(bp, abs(vals), labels = num(abs(vals)), pos = 3, cex = 0.9)
    abline(h = x$bench_n - x$target_off, lty = 2, col = "#b42318")
    legend("topright", legend = "CFO target level", lty = 2, col = "#b42318", bty = "n", cex = 0.85)
  })

  output$sens1 <- renderTable({
    x <- v(); i <- x$i
    exits <- c(40, 60, 80, 100, 120)
    mults <- c(1, 1.5, 2, 2.5)
    m <- sapply(mults, function(k) exits * i$b3b4_sal * k / 100 + x$s2 - x$cost_total)
    df <- data.frame(`Exits avoided` = exits, check.names = FALSE)
    for (j in seq_along(mults)) df[[paste0("x", mults[j], " salary")]] <- formatC(m[, j], format = "f", digits = 1)
    df
  }, striped = TRUE, bordered = TRUE)

  output$sens2 <- renderTable({
    x <- v(); i <- x$i
    splits <- c(50, 60, 70, 80)
    recips <- c(250, 500, 750, 1000)
    df <- data.frame(`Recipients` = recips, check.names = FALSE)
    for (s in splits) {
      pool_L <- x$budget_cr * s / 100 * 100
      df[[paste0(s, ":", 100 - s)]] <- paste0(formatC(pool_L / recips / i$b3b4_sal * 100, format = "f", digits = 1), "%")
    }
    df
  }, striped = TRUE, bordered = TRUE)
}

shinyApp(ui, server)
