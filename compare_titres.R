# ==============================================================================
# ===== Compare NT50 and IC50 Titres ===========================================
# ==============================================================================

suppressPackageStartupMessages({
  library(tidyverse)
  library(scales)
  library(plotly)
  library(readxl)
})

# ----- Command Line Arguments -------------------------------------------------

args <- commandArgs(trailingOnly = TRUE)

if (length(args) < 3) {
  stop("Usage: Rscript compare_titres.R <excel_file> <ic50_csv> <output_dir> [cv_threshold_pct] [assay_mode] [include_lod]")
}

excel_file <- args[1]
ic50_csv   <- args[2]
output_dir <- args[3]
# NT50 / IC50 pairs whose coefficient of variation (%) exceeds this are disagreements
cv_threshold <- if (length(args) >= 4 && args[4] != "") as.numeric(args[4]) else 15
assay_mode <- if (length(args) >= 5 && args[5] != "") tolower(args[5]) else "triplicate"
include_lod <- if (length(args) >= 6) tolower(args[6]) == "true" else FALSE

# Create output directory if needed
if (!dir.exists(output_dir)) {
  dir.create(output_dir, recursive = TRUE)
}

# ==============================================================================
# ===== 1. Extract NT50 by Linear Interpolation from Plate Sheets =============
# ==============================================================================

cat("── Extracting NT50 by linear interpolation from Excel ──\n")

sheets <- excel_sheets(excel_file)
plate_sheets <- sheets[grepl("^Plate\\d+$", sheets)]
plate_numbers <- as.numeric(gsub("^Plate", "", plate_sheets))
plate_sheets <- plate_sheets[order(plate_numbers)]

if (length(plate_sheets) == 0) {
  stop("No Plate sheets found in Excel file.")
}

# Section definitions: pseudotype cell, sample cell, data columns (1-indexed from A=1)
if (assay_mode == "duplicate") {
  quad_defs <- list(
    list(pt_cell = "B3", sid_cell = "B4", data_cols = 2:3,   name = "S1"),  # B, C
    list(pt_cell = "D3", sid_cell = "D4", data_cols = 4:5,   name = "S2"),  # D, E
    list(pt_cell = "F3", sid_cell = "F4", data_cols = 6:7,   name = "S3"),  # F, G
    list(pt_cell = "H3", sid_cell = "H4", data_cols = 8:9,   name = "S4"),  # H, I
    list(pt_cell = "J3", sid_cell = "J4", data_cols = 10:11, name = "S5"),  # J, K
    list(pt_cell = "L3", sid_cell = "L4", data_cols = 12:13, name = "S6")   # L, M
  )
} else {
  quad_defs <- list(
    list(pt_cell = "B3", sid_cell = "B4", data_cols = 2:4,   name = "Q1"),  # B, C, D
    list(pt_cell = "E3", sid_cell = "E4", data_cols = 5:7,   name = "Q2"),  # E, F, G
    list(pt_cell = "H3", sid_cell = "H4", data_cols = 8:10,  name = "Q3"),  # H, I, J
    list(pt_cell = "K3", sid_cell = "K4", data_cols = 11:13, name = "Q4")   # K, L, M
  )
}

# Helper: a label cell's value (e.g. "B3") from the sheet's label rows 3-4,
# which are read once per sheet (as text) rather than one read_excel() per cell.
read_label_block <- function(sheet_name) {
  tryCatch(
    suppressMessages(read_excel(excel_file, sheet = sheet_name, range = "A3:M4",
                                col_names = FALSE, col_types = "text")),
    error = function(e) NULL
  )
}
read_cell <- function(label_block, cell_ref) {
  if (is.null(label_block)) return(NA_character_)
  col <- match(gsub("[0-9]", "", cell_ref), LETTERS)
  row <- as.integer(gsub("[A-Z]", "", cell_ref)) - 2
  if (is.na(col) || col > ncol(label_block) || row < 1 || row > nrow(label_block)) return(NA_character_)
  val <- label_block[[col]][row]
  if (length(val) == 0 || is.na(val) || trimws(as.character(val)) == "") return(NA_character_)
  return(trimws(as.character(val)))
}

unlabelled_counter <- 1
nt50_rows <- list()
lod_lower_bounds <- c()  # A5 dilution values across plates
lod_upper_bounds <- c()  # A11 dilution values across plates

for (sheet_name in plate_sheets) {

  # Dilution series (A5:A12) and full data block (B5:M12, 8 rows x 12 cols) in
  # one read. readxl guesses types per column, so this matches separate reads.
  plate_block <- tryCatch(
    suppressMessages(read_excel(excel_file, sheet = sheet_name, range = "A5:M12", col_names = FALSE)),
    error = function(e) NULL
  )
  dilutions <- if (is.null(plate_block)) rep(NA_real_, 8) else plate_block[[1]]
  dilutions <- as.numeric(dilutions)
  lod_lower_bounds <- c(lod_lower_bounds, dilutions[1])  # A5  = lowest dilution
  lod_upper_bounds <- c(lod_upper_bounds, dilutions[7])  # A11 = highest dilution (A12 is NSC row)

  if (is.null(plate_block)) next
  raw_block <- plate_block[, 2:13]
  label_block <- read_label_block(sheet_name)

  # Coerce to numeric matrix
  data_matrix <- as.data.frame(lapply(raw_block, as.numeric))

  for (qi in seq_along(quad_defs)) {
    quad      <- quad_defs[[qi]]
    quad_name <- quad$name

    pt_val  <- read_cell(label_block, quad$pt_cell)
    sid_val <- read_cell(label_block, quad$sid_cell)

    # Skip unused quadrants (no pseudotype name)
    if (is.na(pt_val)) next

    pseudotype_name <- pt_val

    if (is.na(sid_val)) {
      sample_name <- paste0("Unlabelled", unlabelled_counter)
      unlabelled_counter <- unlabelled_counter + 1
    } else {
      sample_name <- sid_val
    }

    # Data columns are offset by 1 because raw_block starts at col B (col index 1 in data_matrix)
    col_indices <- quad$data_cols - 1  # convert from spreadsheet col to data_matrix col

    nt50_replicates <- c()
    n_ran           <- 0L   # replicates with a valid NSC that ran the interpolation
    n_lower_bound   <- 0L   # replicates already above target at the lowest dilution (≤A5)
    n_upper_bound   <- 0L   # replicates never above target within the series (≥A11)

    for (ci in col_indices) {
      lum <- data_matrix[[ci]]  # 8 values (rows 5-12)

      if (length(lum) < 8 || is.na(lum[8])) next

      nsc_value <- lum[8]
      if (is.na(nsc_value) || nsc_value <= 0) next

      n_ran <- n_ran + 1L
      target <- nsc_value * 0.5
      nt50_val <- NA_real_

      # First crossing, matching the template's P16 cells: the first dilution
      # (lowest upwards, rows 5-11, not NSC) whose CPS rises above target.
      # Later dips back below target are ignored. NA counts as not above.
      above <- which(!is.na(lum[1:7]) & lum[1:7] > target)

      if (length(above) == 0) {
        # never rises above target → titre ≥ highest dilution (A11)
        n_upper_bound <- n_upper_bound + 1L
      } else if (above[1] == 1L) {
        # already above target at the lowest dilution → titre ≤ A5
        n_lower_bound <- n_lower_bound + 1L
      } else {
        first <- above[1]
        y1 <- lum[first - 1]
        y2 <- lum[first]
        x1 <- dilutions[first - 1]
        x2 <- dilutions[first]
        if (!is.na(y1) && !is.na(x1) && !is.na(x2) && y2 != y1) {
          nt50_val <- (target - y1) / (y2 - y1) * (x2 - x1) + x1
        }
      }

      if (!is.na(nt50_val)) {
        nt50_replicates <- c(nt50_replicates, nt50_val)
      }
    }

    # Determine NT50 value and display label
    if (length(nt50_replicates) > 0) {
      nt50_avg   <- round(mean(nt50_replicates))
      nt50_label <- as.character(nt50_avg)
    } else if (n_upper_bound > 0L && n_upper_bound > n_lower_bound) {
      # No in-range replicates; mostly above the highest dilution (A11).
      # Same tie-break as the template's average cells.
      nt50_avg   <- NA_real_
      nt50_label <- paste0(">", if (!is.na(dilutions[7])) dilutions[7] else "ULOD")
    } else if (n_lower_bound > 0L) {
      # No in-range replicates; below the lowest dilution (A5)
      nt50_avg   <- NA_real_
      nt50_label <- paste0("<", if (!is.na(dilutions[1])) dilutions[1] else "LOD")
    } else {
      nt50_avg   <- NA_real_
      nt50_label <- NA_character_
    }

    nt50_rows[[length(nt50_rows) + 1]] <- data.frame(
      Plate      = sheet_name,
      Quadrant   = quad_name,
      Pseudotype = pseudotype_name,
      Sample_ID  = sample_name,
      NT50       = nt50_avg,
      NT50_label = nt50_label,
      stringsAsFactors = FALSE
    )
  }
}

if (length(nt50_rows) == 0) {
  stop("No samples found in Plate sheets.")
}

nt50_data <- bind_rows(nt50_rows) %>%
  mutate(NT50_numeric = as.numeric(NT50))

cat(sprintf("  Extracted %d NT50 values from %d plate(s)\n",
            nrow(nt50_data), length(plate_sheets)))

lod_lower_dil <- min(lod_lower_bounds, na.rm = TRUE)  # A5  — lower LOD boundary
lod_upper_dil <- max(lod_upper_bounds, na.rm = TRUE)  # A11 — upper LOD boundary


# ==============================================================================
# ===== 2. Load IC50 Data =====================================================
# ==============================================================================

ic50_all <- read_csv(ic50_csv, show_col_types = FALSE) %>%
  select(Plate, Quadrant, Sample, Virus, IC50_Titre = Titre, Quality,
         Lower, Upper, Slope, IC50, LOD_Flag) %>%
  mutate(across(c(Sample, Virus), as.character))

n_excluded_lod      <- sum(is.na(ic50_all$IC50_Titre) & !is.na(ic50_all$LOD_Flag))
n_excluded_poor_fit <- sum(is.na(ic50_all$IC50_Titre) &  is.na(ic50_all$LOD_Flag))
n_lod_excluded      <- n_excluded_lod + n_excluded_poor_fit  # kept for backwards compat

# Keep all IC50 rows (including poor fits / outside LOD) so the CSV includes everything
ic50_data <- ic50_all


# ==============================================================================
# ===== 3. Merge Datasets =====================================================
# ==============================================================================

nt50_data <- nt50_data %>%
  select(Plate, Quadrant, Pseudotype, Sample_ID, NT50_numeric, NT50_label) %>%
  mutate(across(c(Pseudotype, Sample_ID), as.character))

# Left join so every NT50 row is retained — poor fits get NA IC50_Titre
merged_all <- nt50_data %>%
  left_join(
    ic50_data,
    by = c("Plate" = "Plate", "Quadrant" = "Quadrant",
           "Pseudotype" = "Virus", "Sample_ID" = "Sample")
  )

# If no IC50 values matched at all, try case-insensitive matching
if (!any(!is.na(merged_all$IC50_Titre))) {
  cat("Warning: No exact matches found. Trying case-insensitive matching...\n")

  nt50_data <- nt50_data %>%
    mutate(
      Pseudotype_lower = tolower(trimws(Pseudotype)),
      Sample_ID_lower  = tolower(trimws(Sample_ID))
    )

  ic50_data <- ic50_data %>%
    mutate(
      Virus_lower  = tolower(trimws(Virus)),
      Sample_lower = tolower(trimws(Sample))
    )

  merged_all <- nt50_data %>%
    left_join(
      ic50_data,
      by = c("Plate" = "Plate", "Quadrant" = "Quadrant",
             "Pseudotype_lower" = "Virus_lower",
             "Sample_ID_lower" = "Sample_lower")
    ) %>%
    select(Plate, Quadrant, Pseudotype, Sample_ID, NT50_numeric, NT50_label,
           Virus, Sample, IC50_Titre, Quality, Lower, Upper, Slope, IC50, LOD_Flag)
}

# Compute agreement columns for all rows (NA where IC50 is missing).
# cv_percent is the coefficient of variation of the two titres:
#   sample SD / mean x 100, which for a pair reduces to sqrt(2) * |a - b| / (a + b) x 100
merged_all <- merged_all %>%
  mutate(
    IC50_label = ifelse(!is.na(IC50_Titre), as.character(round(IC50_Titre)), NA_character_),
    log10_NT50 = ifelse(
      !is.na(NT50_numeric) & NT50_numeric > 0, log10(NT50_numeric), NA_real_),
    log10_IC50 = ifelse(
      !is.na(IC50_Titre)   & IC50_Titre   > 0, log10(IC50_Titre),   NA_real_),
    cv_percent = ifelse(
      !is.na(NT50_numeric) & NT50_numeric > 0 &
      !is.na(IC50_Titre)   & IC50_Titre   > 0,
      sqrt(2) * abs(NT50_numeric - IC50_Titre) / (NT50_numeric + IC50_Titre) * 100,
      NA_real_),
    disagreement = ifelse(!is.na(cv_percent), cv_percent > cv_threshold, NA)
  )

# Valid pairs only — used for statistics and plotting
merged_data <- merged_all %>%
  filter(!is.na(NT50_numeric), !is.na(IC50_Titre),
         NT50_numeric > 0, IC50_Titre > 0)


cat(sprintf("Successfully merged %d samples across %d viruses\n",
            nrow(merged_data),
            length(unique(merged_data$Pseudotype))))


# ==============================================================================
# ===== 4. Statistics ==========================================================
# ==============================================================================

if (nrow(merged_data) > 0) {

  correlation <- cor(merged_data$log10_NT50, merged_data$log10_IC50,
                     use = "complete.obs")

  lm_fit    <- lm(log10_IC50 ~ log10_NT50, data = merged_data)
  r_squared <- summary(lm_fit)$r.squared

  # Per-pseudotype r and R² (requires ≥3 points per pseudotype)
  pt_stats <- merged_data %>%
    group_by(Pseudotype) %>%
    filter(n() >= 3) %>%
    summarise(
      n   = n(),
      r   = cor(log10_NT50, log10_IC50, use = "complete.obs"),
      r2  = summary(lm(log10_IC50 ~ log10_NT50))$r.squared,
      .groups = "drop"
    )
  has_multi_pt <- length(unique(merged_data$Pseudotype)) > 1 && nrow(pt_stats) > 0

  top_mismatches <- merged_data %>%
    arrange(desc(cv_percent)) %>%
    head(5) %>%
    select(Plate, Quadrant, Sample = Sample_ID, Virus = Pseudotype, NT50 = NT50_numeric,
           IC50_Titre, CV_Percent = cv_percent, Quality)

  agreement_labels <- c(
    "FALSE" = sprintf("Agreement (CV \u2264%g%%)", cv_threshold),
    "TRUE"  = sprintf("Disagreement (CV >%g%%)", cv_threshold)
  )

  stats <- data.frame(
    n_samples            = nrow(merged_data),
    n_lod_excluded       = n_lod_excluded,
    n_excluded_lod       = n_excluded_lod,
    n_excluded_poor_fit  = n_excluded_poor_fit,
    correlation          = correlation,
    r_squared            = r_squared,
    n_disagreements      = sum(merged_data$disagreement),
    percent_disagreement = 100 * mean(merged_data$disagreement),
    cv_threshold_percent = cv_threshold,
    median_cv_percent    = median(merged_data$cv_percent)
  )

  # ── Static Plot (PNG) ──────────────────────────────────────────────────────

  plot_file <- file.path(output_dir, "titre_comparison.png")

  p <- ggplot(merged_data, aes(x = NT50_numeric, y = IC50_Titre)) +
    geom_point(aes(color = disagreement), size = 3, alpha = 0.7) +
    geom_abline(slope = 1, intercept = 0, linetype = "dashed",
                color = "gray40", linewidth = 0.8) +
    geom_smooth(method = "lm", se = TRUE, color = "#28a745",
                fill = "#28a74533", linewidth = 1) +
    scale_x_log10(
      breaks = scales::trans_breaks("log10", function(x) 10^x),
      labels = scales::trans_format("log10", scales::math_format(10^.x))
    ) +
    scale_y_log10(
      breaks = scales::trans_breaks("log10", function(x) 10^x),
      labels = scales::trans_format("log10", scales::math_format(10^.x))
    ) +
    scale_color_manual(
      values = c("FALSE" = "#3498db", "TRUE" = "#e74c3c"),
      labels = agreement_labels,
      name = ""
    ) +
    annotation_logticks() +
    labs(
      title    = "NT50 vs IC50 Titre Comparison",
      subtitle = sprintf("n = %d | r = %.3f | R\u00b2 = %.3f",
                         nrow(merged_data), correlation, r_squared),
      x = "NT50 (Linear Interpolation)",
      y = "NT50 / IC50 (Curve Fitting)"
    ) +
    theme_minimal(base_size = 12) +
    theme(
      panel.grid.minor = element_blank(),
      panel.border     = element_rect(color = "black", fill = NA),
      plot.title       = element_text(hjust = 0.5, face = "bold", size = 14),
      plot.subtitle    = element_text(hjust = 0.5, color = "gray40", size = 11),
      legend.position  = "bottom"
    )

  if (has_multi_pt) {
    pt_label <- paste(
      apply(pt_stats, 1, function(row) {
        sprintf("%s  r=%.2f  R\u00b2=%.2f  (n=%s)",
                row[["Pseudotype"]], as.numeric(row[["r"]]),
                as.numeric(row[["r2"]]), row[["n"]])
      }),
      collapse = "\n"
    )
    p <- p + annotate(
      "text",
      x = Inf, y = -Inf,
      label    = pt_label,
      hjust    = 1.05, vjust = -0.4,
      size     = 2.7,  color = "gray30",
      lineheight = 1.4, fontface = "plain"
    )
  }

  ggsave(plot_file, p, width = 8, height = 7, dpi = 300, units = "in")

  # ── Interactive Plot (HTML) ────────────────────────────────────────────────

  interactive_plot_file <- file.path(output_dir, "titre_comparison_interactive.html")

  hover_text <- paste0(
    "<b>Sample:</b> ", merged_data$Sample_ID, "<br>",
    "<b>Pseudotype:</b> ", merged_data$Pseudotype, "<br>",
    "<b>NT50:</b> ", round(merged_data$NT50_numeric, 1), "<br>",
    "<b>IC50:</b> ", round(merged_data$IC50_Titre, 1), "<br>",
    "<b>CV:</b> ", round(merged_data$cv_percent, 1), "%<br>",
    "<b>Quality:</b> ", merged_data$Quality
  )

  disagreement_label <- unname(agreement_labels[as.character(merged_data$disagreement)])
  legend_label <- paste0(merged_data$Pseudotype, " - ", disagreement_label)

  x_range <- seq(log10(min(merged_data$NT50_numeric)),
                 log10(max(merged_data$NT50_numeric)),
                 length.out = 100)
  y_fitted <- predict(lm_fit, newdata = data.frame(log10_NT50 = x_range))
  regression_data <- data.frame(x = 10^x_range, y = 10^y_fitted)

  p_interactive <- plot_ly() %>%
    add_trace(
      x = merged_data$NT50_numeric,
      y = merged_data$IC50_Titre,
      color = legend_label,
      text = hover_text, hoverinfo = "text",
      type = "scatter", mode = "markers",
      marker = list(size = 8, opacity = 0.7)
    ) %>%
    add_segments(
      x = min(merged_data$NT50_numeric),
      y = min(merged_data$NT50_numeric),
      xend = max(merged_data$NT50_numeric),
      yend = max(merged_data$NT50_numeric),
      line = list(color = "gray", dash = "dash", width = 2),
      showlegend = FALSE, hoverinfo = "skip",
      name = "Perfect Agreement", inherit = FALSE
    ) %>%
    add_lines(
      data = regression_data, x = ~x, y = ~y,
      line = list(color = "#28a745", width = 2),
      showlegend = FALSE, hoverinfo = "skip",
      name = "Linear Regression", inherit = FALSE
    ) %>%
    layout(
      title = list(
        text = sprintf(
          "NT50 vs IC50 Titre Comparison<br><sub>n = %d | r = %.3f | R\u00b2 = %.3f</sub>",
          nrow(merged_data), correlation, r_squared
        ),
        x = 0.5, xanchor = "center"
      ),
      xaxis = list(title = "NT50 (Linear Interpolation)", type = "log",
                   showgrid = FALSE, showline = TRUE, linecolor = "black",
                   linewidth = 1, ticks = "outside", exponentformat = "power"),
      yaxis = list(title = "NT50 / IC50 (Curve Fitting)", type = "log",
                   showgrid = FALSE, showline = TRUE, linecolor = "black",
                   linewidth = 1, ticks = "outside", exponentformat = "power"),
      legend = list(title = list(text = ""), orientation = "h",
                    y = -0.15, x = 0.5, xanchor = "center"),
      hovermode = "closest",
      plot_bgcolor = "white", paper_bgcolor = "white",
      annotations = if (has_multi_pt) {
        pt_html <- paste(
          apply(pt_stats, 1, function(row) {
            sprintf("<b>%s</b>: r=%.3f, R\u00b2=%.3f (n=%s)",
                    row[["Pseudotype"]], as.numeric(row[["r"]]),
                    as.numeric(row[["r2"]]), row[["n"]])
          }),
          collapse = "<br>"
        )
        list(list(
          x = 0.99, y = 0.01, xref = "paper", yref = "paper",
          text      = pt_html,
          showarrow = FALSE,
          align     = "right",
          xanchor   = "right",
          yanchor   = "bottom",
          font      = list(size = 11, color = "gray30"),
          bgcolor   = "rgba(255,255,255,0.85)",
          bordercolor = "rgba(0,0,0,0.15)",
          borderwidth = 1,
          borderpad   = 4
        ))
      } else list()
    ) %>%
    config(displayModeBar = TRUE, displaylogo = FALSE)

  plotly_json <- plotly::plotly_json(p_interactive, jsonedit = FALSE)

  html_template <- sprintf('
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8" />
    <script src="https://cdn.plot.ly/plotly-2.27.0.min.js" charset="utf-8"></script>
</head>
<body>
    <div id="plot" style="width:100%%%%;height:600px;"></div>
    <script>
        var plotData = %s;
        Plotly.newPlot("plot", plotData.data, plotData.layout, plotData.config);
    </script>
</body>
</html>
', plotly_json)

  writeLines(html_template, interactive_plot_file)

  # ── Write Outputs ──────────────────────────────────────────────────────────

  # Export full dataset — includes poor fits (NA IC50) so no samples go missing
  merged_export <- merged_all %>%
    select(
      Plate,
      Quadrant,
      Pseudotype,
      Sample_ID,
      `NT50 (Linear Interpolation)` = NT50_label,
      `NT50 / IC50 (Curve Fitting)` = IC50_label,
      `Sigmoid Quality` = Quality,
      log10_NT50,
      log10_IC50,
      cv_percent,
      disagreement
    )

  # When toggle is OFF, label LOD samples with < / > prefix instead of plain numbers
  if (!include_lod) {
    merged_export <- merged_export %>%
      mutate(`NT50 / IC50 (Curve Fitting)` = case_when(
        `Sigmoid Quality` == "Below LOD" ~ paste0("<", round(lod_lower_dil)),
        `Sigmoid Quality` == "Above LOD" ~ paste0(">", round(lod_upper_dil)),
        TRUE ~ `NT50 / IC50 (Curve Fitting)`
      ))
  }

  write_csv(stats,          file.path(output_dir, "comparison_stats.csv"))
  write_csv(merged_export,  file.path(output_dir, "merged_titres.csv"))
  write_csv(top_mismatches, file.path(output_dir, "top_mismatches.csv"))

  cat("Comparison complete!\n")
  cat("Correlation:", correlation, "\n")
  cat("R-squared:", r_squared, "\n")
  cat("Static plot saved to:", plot_file, "\n")
  cat("Interactive plot saved to:", interactive_plot_file, "\n")

} else {
  stop("No matching data found between NT50 and IC50 datasets")
}