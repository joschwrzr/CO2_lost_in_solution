# -------------------------------------------------
# app.R  –  Shiny‑App (einspaltiges Layout)
# -------------------------------------------------
library(shiny)
library(openxlsx)      # zum Lesen/Schreiben von .xlsx
library(dplyr)         # (optional) für Daten‑Manipulation
library(shinythemes)   # für das Theme "readable"
library(DT)

tbl_original <- data.frame(
  # 1. Spalte: Zeilen‑Bezeichnung (kann später als erste Spalte angezeigt werden)
  Category = c(
    "Meaning",
    "Units",
    "If your soil is acidic, you need to fill in these columns",
    "If your soil is nearly neutral or alkaline (pH > 6), you need to fill in these columns",
    "If you need to correct for ionic strength, you need to fill in these columns"
  ),
  # 2.–10. Spalten: die eigentlichen Spalten‑namen deiner Vorlage
  UI = c(
    "",                     # UI hat keine eigene Bedeutung/Einheit
    "",                     # UI hat keine Einheit
    "",                     # UI wird bei den X‑Markierungen nicht verwendet
    "",                     # UI wird bei den X‑Markierungen nicht verwendet
    ""                      # UI wird bei den X‑Markierungen nicht verwendet
  ),
  Delta_CO2_in_ppm = c(
    "Measured CO₂ concentration or the difference between the two time points (ΔCO₂)",
    "ppm",
    "X",
    "X",
    "X"
  ),
  Headspace_Volume_in_mL = c(
    "Headspace volume of the container the soil is incubated in",
    "mL",
    "X",
    "X",
    "X"
  ),
  Atmospheric_Pressure_in_atm = c(
    "Atmospheric pressure",
    "atm",
    "X",
    "X",
    "X"
  ),
  Temperature_in_DegreesOfCelsius = c(
    "Temperature at which the soil is incubated",
    "°C",
    "X",
    "X",
    "X"
  ),
  Soil_Weight_in_grams = c(
    "Fresh weight of the soil inside the container",
    "g",
    "X",
    "X",
    "X"
  ),
  Dry_Weight_nondimensional = c(
    "Relative amount of dry soil per a unit of fresh soil (after drying)",
    "nondimensional",
    "X",
    "X",
    "X"
  ),
  pH = c(
    "Measured soil pH",
    "",                     # pH hat keine Einheit
    "",                     # bei saurem Boden nicht nötig
    "X",
    "X"
  ),
  Conductivity_in_mS_per_cm = c(
    "Measured electrical conductivity of soil solution",
    "mS × cm⁻¹",
    "",                     # bei saurem Boden nicht nötig
    "",
    "X"
  ),
  stringsAsFactors = FALSE
)

tbl_extra <- data.frame(
  Category = c(
    "Meaning",
    "Units",
    "If your soil is acidic, you will see these columns",
    "If your soil is nearly neutral or alkaline (pH > 6), you will see these columns",
    "If you need to correct for ionic strength, you will see these columns"
  ),
  SoilMoisture_in_mL = c(
    "Soil moisture calculated from fresh soil weight and dry content",
    "mL",
    "X",
    "X",
    "X"
  ),
  IonicStrength_in_mol_per_L = c(
    "Ionic strength of soil solution calculated from electrical conductivity",
    "$mol \\times L^{-1}$",
    "",
    "",
    "X"
  ),
  pK0 = c(
    "Henry's law constant $pK_H$",
    "-",
    "X",
    "X",
    "X"
  ),
  pK1 = c(
    "First dissociation constant of $CO_2(aq)^{*}$, i.e. $pK_1$",
    "-",
    "",
    "X",
    "X"
  ),
  pK2 = c(
    "Second dissociation constant of $CO_2(aq)^{*}$, i.e. $pK_2$",
    "-",
    "",
    "X",
    "X"
  ),
  log_gamma_HCO3 = c(
    "Activity coefficient of $HCO_3^{-}$",
    "-",
    "",
    "",
    "X"
  ),
  log_gamma_CO3 = c(
    "Activity coefficient of $CO_3^{-2}$",
    "-",
    "",
    "",
    "X"
  ),
  log_gamma_H = c(
    "Activity coefficient of $H^{+}$",
    "-",
    "",
    "",
    "X"
  ),
  CO2_gasseous_in_mmol = c(
    "Amount of $CO_2$ in the headspace of the container",
    "mmol",
    "X",
    "X",
    "X"
  ),
  H2CO3_in_mmol = c(
    "Amount of $CO_2(aq)^{*}$ dissolved in soil solution",
    "mmol",
    "X",
    "X",
    "X"
  ),
  HCO3_in_mmol = c(
    "Amount of $HCO_3^{-}$ dissolved in soil solution",
    "$mmol$",
    "",
    "X",
    "X"
  ),
  CO3_in_mmol = c(
    "Amount of $CO_3^{-2}$ dissolved in soil solution",
    "$mmol$",
    "",
    "X",
    "X"
  ),
  InorganicC_in_mmol = c(
    "Amount of total inorganic carbon inside the container",
    "$mmol$",
    "X",
    "X",
    "X"
  ),
  InorganicC_in_mmol_per_g_DrySoil = c(
    "Scaled amount of total inorganic carbon inside the container",
    "$mmol \\times g(DW)^{-1}$",
    "X",
    "X",
    "X"
  ),
  stringsAsFactors = FALSE
)

# ---------- UI ----------
ui <- fluidPage(
  theme = shinytheme("readable"),
  tags$head(
    tags$script(HTML("
    window.MathJax = {
      tex: { inlineMath: [['$', '$'], ['\\\\(', '\\\\)']] },
      options: { skipHtmlTags: ['script','noscript','style','textarea','pre'] }
    };
  ")),
    tags$script(
      src = "https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js",
      async = NA
    ),
    tags$style(HTML("
    .container-fluid {font-size: 18px;}
    .well {background-color:#f8f9fa;}
    h1, h2, h3, h4 {margin-top: 30px;}
    .scroll-table {overflow-x:auto; margin-top:15px;}
    table {border-collapse:collapse; width:150%;}
    th, td {border:1px solid #ddd; padding:6px; text-align:left;}
    th {background:#eaeaea;}
 
    /* Feste Breite fuer die Category-Spalte in beiden DT-Tabellen.
       !important ist notwendig, damit diese Regel die generische
       'table {width:150%;}'-Regel oben und DataTables' eigene
       Auto-Width-Berechnung zuverlaessig ueberschreibt. */
    table.dataTable td.category-col,
    table.dataTable th.category-col {
      width: 150px !important;
      max-width: 150px !important;
      white-space: normal;
    }
  "))
  ),
  # ---- Titel ----
  titlePanel("CO2 - Lost in Solution"),
  
  # ---- Einleitung / Theorie (Step 1) ----
  h2("Inorganic Carbon Budget Calculator"),
  p("Calculating the entire inorganic C budget of a closed container may seem
    tedious. This calculator can do all the calculations at once. It only
    requires the user to go through a few simple steps."),
  
  h3("Step 1: Read the theory section"),
  p("It is recommended to read the theory section first to understand the",
    tags$a(
      href = "https://joschwrzr.github.io/CO2_lost_in_solution/",
      target = "_blank",
      "theory section"
    ),
    "underlying principles, and why they matter. Two key factors that affect
    the calculations are soil pH and ionic strength. The model will ask
    whether to include their effects — typically unnecessary for acidic
    soils, but essential for neutral to alkaline or saline systems."),
  # p("This document and the calculator work with the R libraries ", strong("ggplot2"), ", ", strong("dplyr"), ", ", strong("gridExtra"), ", ", strong("knitr"), ", ", strong("shiny"), " and ", strong("openxlsx"), ". ", "Make sure these libraries are installed and loaded (although you probably won’t see this message without these libraries loaded anyway)."),
  
  # -------------------------------------------------
  #   STEP 2 – TEMPLATE‑TABELLE
  # -------------------------------------------------
  h3("Step 2: Download and fill the xlsx file"),
  downloadButton("getFile", "Get the file to fill in"),
  p("By clicking on the button", strong("Get the file to fill in"),"the Excel file
    with the required column names will be downloaded. The user is asked to copy-paste all required information to that file and then upload it back later. Not all the columns need to be filled - see below. The structure of the file looks like this:
"),
  
  # Ausgabe‑Platz für die Tabelle
  DT::DTOutput("tbl"),
  
  h3("Step 3: Upload the file with your data"),
  
  p("Once the excel file contains all required data, it is uploaded back to this calculator. User can select if the pH and ionic strength correction is needed. If the button", strong("Is your soil acidic (i.e. pH ~ 5 or lower)?"),"is checked, the uploaded file does not require information about the soil pH and electrical conductivity. If the button" , strong("Do you need to correct for ionic strength (probably not)?"), "is checked, all columns of the file need to be filled."),
  
  p("First four lines of uploaded file is shown so the user can check if the upload was successful and all columns are filled correctly."),
  
  checkboxInput("acidic",
                "Is your soil acidic (i.e. pH ~ 5 or lower)?",
                value = FALSE),
  checkboxInput("saline",
                "Do you need to correct for ionic strength (probably not)?",
                value = FALSE),
  tags$hr(),
  
  # 3️⃣  Datei‑Upload (Step 3)
  fileInput("file",
            "Upload the file with your data filled in",
            accept = ".xlsx"),
  tags$hr(),
  
  #h4("First rows of the uploaded file"),
  tableOutput("preview"),
  #tags$hr(),
  
  # -------------------------------------------------
  #   STEP 4 – ERGEBNIS‑TABELLE
  # -------------------------------------------------
  h3("Step 4: Download the file with all calculations"),
  # ---- Ergebnis‑Download ----
  downloadButton("downloadData", "Get the file back"),
  p("The calculator will add additional columns to the uploaded file. These additional columns are:"),
  # DataTable‑Ausgabe (escape = FALSE → MathJax darf die $…$‑Formeln rendern)
  # Hinweis: kein withMathJax() hier, da MathJax bereits manuell im <head> geladen wird.
  # Zwei MathJax-Versionen gleichzeitig (Shiny lädt sonst zusätzlich MathJax v2)
  # führen dazu, dass MathJax.typesetPromise() (nur in v3 vorhanden) nicht existiert
  # und die Formeln in der Tabelle nie nachgerendert werden.
  DT::DTOutput("tbl_step4"),
  tags$hr(),
  
  # ---- Hinweis zu möglichen Fehlermeldungen ----
  p("It may happen that something goes wrong and file contains",strong("error fields"),". This may happen when something is filled incorrectly or electrical conductivity of soil is very low. The electrical conductivity must be higher then", HTML("$\\frac{6 \\times 10^{-4}}{0.015} = 0.04$"), ".")
)
# ---------- SERVER ----------
server <- function(input, output, session) {
  output$tbl <- DT::renderDT({
    datatable(
      tbl_original,
      rownames = FALSE,
      escape = FALSE,          # wichtig: verhindert das Escapen von $…$‑Formeln
      options = list(
        pageLength = 10,
        autoWidth = TRUE,                                    # wichtig fuer korrekte Gesamtbreiten-Berechnung bei scrollX
        scrollX = TRUE,                                      # Tabelle darf breiter als der Container werden,
        # sonst presst table-layout:auto die feste Breite wieder zusammen
        columnDefs = list(
          list(targets = 0, width = '150px', className = 'category-col')   # Breite UND Klasse direkt an DataTables uebergeben
        ),
        #drawCallback ist eine Option von DataTables: Die übergebene Funktion wird jedes Mal automatisch ausgeführt, wenn die Tabelle neu gerendert wird – also beim ersten Laden, aber auch bei Seitenwechsel, 
        #Sortieren, Filtern usw.
        #DT::JS(...) ist dabei wichtig: Es sagt R, dass der übergebene String als echter JavaScript-Code interpretiert werden soll, statt ihn als einfachen Text in die JSON-Konfiguration zu schreiben. Ohne DT::JS() würde DataTables versuchen, den String als String-Wert zu behandeln statt als Funktion.
        drawCallback = DT::JS(
          "function(settings) {
               var api = new $.fn.dataTable.Api(settings);
               if (window.MathJax && MathJax.startup && MathJax.startup.promise) {
                 MathJax.startup.promise.then(function() {
                   return MathJax.typesetPromise();
                 }).then(function() {
                   // Spaltenbreiten (Header <-> Body) neu synchronisieren,
                   // nachdem MathJax die Zellinhalte veraendert hat
                   api.columns.adjust();
                 });
               }
           }"
        )
      )
    )
  })
  # ---- 1) Leere Vorlage erzeugen -----------------------------------------
  output$getFile <- downloadHandler(
    filename = function() {
      paste0("sourcefile_", Sys.Date(), ".xlsx")
    },
    content = function(file) {
      sf <- data.frame(
        UI = numeric(),
        Delta_CO2_in_ppm = numeric(),
        Headspace_Volume_in_mL = numeric(),
        Atmospheric_Pressure_in_atm = numeric(),
        Temperature_in_DegreesOfCelsius = numeric(),
        Soil_Weight_in_grams = numeric(),
        Dry_Weight_nondimensional = numeric(),
        pH = numeric(),
        Conductivity_in_mS_per_cm = numeric()
      )
      write.xlsx(sf, file)
    }
  )
  
  # ---- 2) Vorschau der hochgeladenen Datei ---------------------------------
  output$preview <- renderTable({
    req(input$file)
    read.xlsx(input$file$datapath)
#    read.xlsx(input$file$datapath) %>% head(10)
  })
  
  # ---- 3) Berechnungen + Ergebnis‑Download ---------------------------------
  output$downloadData <- downloadHandler(
    filename = function() {
      paste0("calculated_", Sys.Date(), ".xlsx")
    },
    content = function(file) {
      req(input$file)
      
      # ---- Daten einlesen ---------------------------------------------------
      df <- read.xlsx(input$file$datapath)
      colnames(df) <- c("ui", "D_co2", "V", "p", "Temp",
                        "soil", "dw", "ph", "ec")
      
      # ---- Gemeinsame Zwischenschritte --------------------------------------
      df$Vs <- df$soil * (1 - df$dw)   # Soil moisture in mL
      
      # -------------------------------------------------
      #   CASE 1: Saure Böden, ohne Ionenstärke‑Korrektur
      # -------------------------------------------------
      if (isTRUE(input$acidic) && !isTRUE(input$saline)) {
        df$pK0 <- 108.386 + 0.01985076 * (df$Temp + 273.15) -
          6919.53/(df$Temp + 273.15) -
          40.45154 * log10(df$Temp + 273.15) +
          669365/(df$Temp + 273.15)^2
        
        df$CO2gas <- with(df, D_co2 * 1e-6 * p * V / 0.082 / (Temp + 273.15))
        df$H2CO3  <- with(df, D_co2 * 1e-6 * p * Vs * 10^pK0)
        df$IC     <- df$CO2gas + df$H2CO3
        df$ICperDrySoil <- df$IC / df$soil / df$dw
        
        colnames(df) <- c('UI',
                          'Delta_CO2_in_ppm',
                          'Headspace_Volume_in_mL',
                          'Atmospheric_Pressure_in_atm',
                          'Temperature_in_DegreesOfCelsius',
                          'Soil_Weight_in_grams',
                          'Dry_Weight_nondimensional',
                          'pH', 'Conductivity_in_mS_per_cm',
                          'SoilMoisture_in_mL', 'pK0', 'CO2_gasseous_in_mmol',
                          'H2CO3_in_mmol', 'InorganicC_in_mmol',
                          'InorganicC_in_mmol_per_g_DrySoil')
        write.xlsx(df, file)
        return()
      }
      
      # -------------------------------------------------
      #   CASE 2: Korrektur für Ionenstärke (saline = TRUE)
      # -------------------------------------------------
      if (isTRUE(input$saline)) {
        df$pK0 <- 108.386 + 0.01985076 * (df$Temp + 273.15) -
          6919.53/(df$Temp + 273.15) -
          40.45154 * log10(df$Temp + 273.15) +
          669365/(df$Temp + 273.15)^2
        
        df$pK1 <- -356.3094 - 0.06091964 * (df$Temp + 273.15) +
          21834.37/(df$Temp + 273.15) +
          126.8339 * log10(df$Temp + 273.15) -
          1684915/(df$Temp + 273.15)^2
        
        df$pK2 <- -107.8871 - 0.03252849 * (df$Temp + 273.15) +
          5151.79/(df$Temp + 273.15) +
          38.92561 * log10(df$Temp + 273.15) -
          563713.9/(df$Temp + 273.15)^2
        
        # Ionic strength from EC (eq. 54)
        df$I <- 0.015 * df$ec - 6e-4
        
        # Activity coefficients (eqs. 51‑53)
        df$lgammaHCO3 <- (-0.5072 * 1^2 * sqrt(df$I) /
                            (1 + 0.3282 * 5.4 * sqrt(df$I)))
        df$lgammaCO3  <- (-0.5072 * 2^2 * sqrt(df$I) /
                            (1 + 0.3282 * 5.4 * sqrt(df$I)))
        df$lgammaH    <- (-0.5072 * 1^2 * sqrt(df$I) /
                            (1 + 0.3282 * 9   * sqrt(df$I)))
        
        df$CO2gas <- with(df, D_co2 * 1e-6 * p * V / 0.082 / (Temp + 273.15))
        df$H2CO3  <- with(df, D_co2 * 1e-6 * p * Vs * 10^pK0)
        df$HCO3   <- with(df,
                          D_co2 * 1e-6 * p * Vs *
                            10^(pK0 + pK1 + ph - df$lgammaH - df$lgammaHCO3))
        df$CO3    <- with(df,
                          D_co2 * 1e-6 * p * Vs *
                            10^(pK0 + pK1 + pK2 + 2*ph -
                                  2*df$lgammaH - df$lgammaCO3))
        df$IC     <- df$CO2gas + df$H2CO3 + df$HCO3 + df$CO3
        df$ICperDrySoil <- df$IC / df$soil / df$dw
        
        colnames(df) <- c('UI','Delta_CO2_in_ppm',
                          'Headspace_Volume_in_mL',
                          'Atmospheric_Pressure_in_atm',
                          'Temperature_in_DegreesOfCelsius',
                          'Soil_Weight_in_grams',
                          'Dry_Weight_nondimensional',
                          'pH','Conductivity_in_mS_per_cm',
                          'SoilMoisture_in_mL',
                          'IonicStrength_in_mol_per_L',
                          'pK0','pK1','pK2',
                          'log_gamma_HCO3','log_gamma_CO3','log_gamma_H',
                          'CO2_gasseous_in_mmol',
                          'H2CO3_in_mmol','HCO3_in_mmol','CO3_in_mmol',
                          'InorganicC_in_mmol',
                          'InorganicC_in_mmol_per_g_DrySoil')
        write.xlsx(df, file)
        return()
      }
      
      # -------------------------------------------------
      #   CASE 3: Neutral/alkaline, keine Ionenstärke‑Korrektur
      # -------------------------------------------------
      df$pK0 <- 108.386 + 0.01985076 * (df$Temp + 273.15) -
        6919.53/(df$Temp + 273.15) -
        40.45154 * log10(df$Temp + 273.15) +
        669365/(df$Temp + 273.15)^2
      
      df$pK1 <- -356.3094 - 0.06091964 * (df$Temp + 273.15) +
        21834.37/(df$Temp + 273.15) +
        126.8339 * log10(df$Temp + 273.15) -
        1684915/(df$Temp + 273.15)^2
      
      df$pK2 <- -107.8871 - 0.03252849 * (df$Temp + 273.15) +
        5151.79/(df$Temp + 273.15) +
        38.92561 * log10(df$Temp + 273.15) -
        563713.9/(df$Temp + 273.15)^2
      
      df$CO2gas <- with(df, D_co2 * 1e-6 * p * V / 0.082 / (Temp + 273.15))
      df$H2CO3  <- with(df, D_co2 * 1e-6 * p * Vs * 10^pK0)
      df$HCO3   <- with(df, D_co2 * 1e-6 * p * Vs * 10^(pK0 + pK1 + ph))
      df$CO3    <- with(df, D_co2 * 1e-6 * p * Vs * 10^(pK0 + pK1 + pK2 + 2*ph))
      df$IC     <- df$CO2gas + df$H2CO3 + df$HCO3 + df$CO3
      df$ICperDrySoil <- df$IC / df$soil / df$dw
      
      colnames(df) <- c('UI','Delta_CO2_in_ppm',
                        'Headspace_Volume_in_mL',
                        'Atmospheric_Pressure_in_atm',
                        'Temperature_in_DegreesOfCelsius',
                        'Soil_Weight_in_grams',
                        'Dry_Weight_nondimensional',
                        'pH','Conductivity_in_mS_per_cm',
                        'SoilMoisture_in_mL',
                        'pK0','pK1','pK2',
                        'CO2_gasseous_in_mmol',
                        'H2CO3_in_mmol','HCO3_in_mmol','CO3_in_mmol',
                        'InorganicC_in_mmol',
                        'InorganicC_in_mmol_per_g_DrySoil')
      
      write.xlsx(df, file)
    }
  )
  
  # ---- 4) DataTable‑Ausgabe für Step 4 ----
  output$tbl_step4 <- DT::renderDT({
    datatable(
      tbl_extra,
      rownames = FALSE,
      escape = FALSE,          # wichtig: verhindert das Escapen von $…$‑Formeln
      options = list(
        pageLength = 10,
        autoWidth = TRUE,                                  # wichtig fuer korrekte Gesamtbreiten-Berechnung bei scrollX
        scrollX = TRUE,                                    # Tabelle darf breiter als der Container werden
        columnDefs = list(
          list(targets = 0, width = '150px', className = 'category-col')   # Breite UND Klasse direkt an DataTables uebergeben
        ),
        # Nach jedem Zeichnen der Tabelle MathJax neu typisieren lassen.
        # Wartet auf MathJax.startup.promise, damit es egal ist, ob das
        # (async geladene) MathJax-Skript schon fertig ist oder nicht.
        drawCallback = DT::JS(
          "function(settings) {
               var api = new $.fn.dataTable.Api(settings);
               if (window.MathJax && MathJax.startup && MathJax.startup.promise) {
                 MathJax.startup.promise.then(function() {
                   return MathJax.typesetPromise();
                 }).then(function() {
                   // Kurze Verzoegerung, damit der Browser das Layout nach dem
                   // (umfangreichen) MathJax-Rendering vollstaendig fertigstellt,
                   // bevor die Spaltenbreiten neu synchronisiert werden.
                   setTimeout(function() {
                     api.columns.adjust();
                   }, 150);
                 });
               }
           }"
        )
      )
    )
  })
  
}

# ---------- LAUNCH ----------
shinyApp(ui = ui, server = server)
