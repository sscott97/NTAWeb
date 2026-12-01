script_start <- Sys.time()
cat("⏱ Script started at: ", script_start, "\n")



library(readxl)
library(ggplot2)
library(dplyr)
library(tidyr)
library(cowplot)
library(grid)


####### AUTOMATION #######

args <- commandArgs(trailingOnly = TRUE)
excel_file <- args[1]
output_plot <- args[2]
include_timestamp <- tolower(args[3]) == "true"
q1_colour <- args[4]
q2_colour <- args[5]
q3_colour <- args[6]
q4_colour <- args[7]
plot_title <- args[8]
q1_flag <- tolower(args[9]) == "true"
q2_flag <- tolower(args[10]) == "true"
q3_flag <- tolower(args[11]) == "true"
q4_flag <- tolower(args[12]) == "true"
assay_mode <- if (!is.na(args[13]) && args[13] != "") tolower(args[13]) else "triplicate"
s5_flag <- if (length(args) >= 14 && !is.na(args[14]) && args[14] != "") tolower(args[14]) == "true" else TRUE
s6_flag <- if (length(args) >= 15 && !is.na(args[15]) && args[15] != "") tolower(args[15]) == "true" else TRUE
s5_colour <- if (length(args) >= 16 && !is.na(args[16]) && args[16] != "") args[16] else "#6aa84f"
s6_colour <- if (length(args) >= 17 && !is.na(args[17]) && args[17] != "") args[17] else "#c27ba0"
# Optional custom summary-graph labels: JSON object like {"Q1":"Pre-vaccine"}; blank/missing = default
custom_labels <- list()
if (length(args) >= 18 && !is.na(args[18]) && args[18] != "") {
  custom_labels <- tryCatch(jsonlite::fromJSON(args[18]), error = function(e) list())
  if (!is.list(custom_labels)) custom_labels <- list()
}
custom_legend_title <- if (length(args) >= 19 && !is.na(args[19])) trimws(args[19]) else ""
# Optional: "true" = render the summary graph only (skip per-plate PNGs). Used by
# on-demand regeneration, which only returns the summary graph.
summary_only <- length(args) >= 20 && !is.na(args[20]) && tolower(args[20]) == "true"

if (is.na(plot_title) || plot_title == "") {
  plot_title <- tools::file_path_sans_ext(basename(output_plot))
}

if (is.na(include_timestamp)) stop("Error: include_timestamp argument missing or invalid.")
if (!file.exists(excel_file)) stop("Error: Excel file not found.")

sheets <- excel_sheets(excel_file)
plate_sheets <- sheets[grepl("^Plate\\d+$", sheets)]
plate_numbers <- as.numeric(gsub("^Plate\\s*", "", plate_sheets))
if (any(is.na(plate_numbers))) stop("Error: Failed to extract plate numbers correctly.")
plate_sheets <- plate_sheets[order(plate_numbers)]
if (length(plate_sheets) == 0) stop("Error: No 'Plate' sheets found.")

# Section definitions for each mode
if (assay_mode == "duplicate") {
  section_names <- c("S1", "S2", "S3", "S4", "S5", "S6")
  pt_cells      <- c("B3", "D3", "F3", "H3", "J3", "L3")
  sid_cells     <- c("B4", "D4", "F4", "H4", "J4", "L4")
  col_ranges    <- list(1:2, 3:4, 5:6, 7:8, 9:10, 11:12)
  section_colours <- c(q1_colour, q2_colour, q3_colour, q4_colour, s5_colour, s6_colour)
  names(section_colours) <- section_names
  section_flags <- c(S1 = q1_flag, S2 = q2_flag, S3 = q3_flag, S4 = q4_flag, S5 = s5_flag, S6 = s6_flag)
} else {
  section_names <- c("Q1", "Q2", "Q3", "Q4")
  pt_cells      <- c("B3", "E3", "H3", "K3")
  sid_cells     <- c("B4", "E4", "H4", "K4")
  col_ranges    <- list(1:3, 4:6, 7:9, 10:12)
  section_colours <- c(Q1 = q1_colour, Q2 = q2_colour, Q3 = q3_colour, Q4 = q4_colour)
  section_flags <- c(Q1 = q1_flag, Q2 = q2_flag, Q3 = q3_flag, Q4 = q4_flag)
}

# Value of an Excel cell (e.g. "B3") from a block read starting at row 3, column A
label_cell <- function(block, cell) {
  if (is.null(block)) return(NA)
  col <- match(gsub("[0-9]", "", cell), LETTERS)
  row <- as.integer(gsub("[A-Z]", "", cell)) - 2
  if (is.na(col) || col > ncol(block) || row < 1 || row > nrow(block)) return(NA)
  block[[col]][row]
}

####### FUNCTION TO PROCESS A SINGLE PLATE #######
process_plate <- function(sheet_name) {
  # Label rows 3-4 are read once per sheet (as text) instead of one
  # read_excel() call per label cell — each call re-opens the workbook.
  label_block <- tryCatch(
    suppressMessages(read_excel(excel_file, sheet = sheet_name, range = "A3:M4",
                                col_names = FALSE, col_types = "text")),
    error = function(e) NULL
  )
  safe_read_cell <- function(cell) {
    val <- label_cell(label_block, cell)
    if (length(val) == 0 || is.na(val) || val == "") return(NA)
    return(val)
  }

  # Dilutions (column A) and well data (B-M), rows 5-12, in one read. readxl
  # guesses types per column, so this matches reading A5:A12 and B5:M12 apart.
  plate_block <- suppressMessages(
    read_excel(excel_file, sheet = sheet_name, range = "A5:M12", col_names = FALSE)
  )
  dilutions <- plate_block[[1]]

  cat("📊 Dilutions read from", sheet_name, ":", paste(dilutions, collapse = ", "), "\n")
  cat("   NA values?", any(is.na(dilutions)), "\n")

  data <- plate_block[, 2:13]

  data[] <- lapply(data, as.numeric)

  sample_ids <- setNames(
    sapply(pt_cells, function(cell) safe_read_cell(cell)),
    section_names
  )

  pseudotypes <- setNames(
    sapply(sid_cells, function(cell) safe_read_cell(cell)),
    section_names
  )

  if (assay_mode == "duplicate") {
    # Labels are sample IDs only; pseudotype name is shared and shown in caption
    full_labels <- sapply(section_names, function(s) {
      sid <- trimws(as.character(pseudotypes[s]))  # sid_cells hold the sample IDs
      if (is.na(sid) || sid == "" || sid == "NA") return(s)
      return(sid)
    })
  } else {
    full_labels <- sapply(section_names, function(s) {
      sid <- trimws(as.character(sample_ids[s]))
      psd <- trimws(as.character(pseudotypes[s]))
      if (is.na(sid) || sid == "" || is.na(psd) || psd == "") {
        return(s)
      } else {
        return(paste(sid, psd, sep = " + "))
      }
    })
  }

  print(full_labels)

  Titration <- setNames(
    lapply(col_ranges, function(cols) data[, cols, drop = FALSE]),
    section_names
  )

  plot_data <- bind_rows(lapply(section_names, function(s) {
    data.frame(
      Dilution  = dilutions,
      Mean      = rowMeans(Titration[[s]], na.rm = TRUE),
      Min       = apply(Titration[[s]], 1, min, na.rm = TRUE),
      Max       = apply(Titration[[s]], 1, max, na.rm = TRUE),
      Titration = s,
      FullLabel = full_labels[s],
      Plate     = sheet_name
    )
  }))

  return(plot_data)
}

####### PROCESS ALL PLATES #######
all_data <- bind_rows(lapply(plate_sheets, process_plate))
all_data$Plate <- factor(all_data$Plate, levels = plate_sheets, ordered = TRUE)
all_data$Dilution <- factor(all_data$Dilution, levels = unique(all_data$Dilution))

# In duplicate mode, extract the shared pseudotype name for use in plot captions
pt_caption <- ""
legend_name <- "Pseudotype + Sample ID"
if (assay_mode == "duplicate") {
  pt_val <- tryCatch(
    suppressMessages(
      read_excel(excel_file, sheet = plate_sheets[1], range = pt_cells[1], col_names = FALSE)[[1]]
    ),
    error = function(e) NA
  )
  pt_name <- if (length(pt_val) > 0 && !is.na(pt_val) && trimws(as.character(pt_val)) != "")
    trimws(as.character(pt_val)) else ""
  pt_caption <- if (nchar(pt_name) > 0) paste("Pseudotype:", pt_name) else ""
  legend_name <- "Sample ID"
}

active_sections <- names(which(section_flags))
if (length(active_sections) == 0) stop("Error: No sections selected for plotting.")

all_data <- all_data[all_data$Titration %in% active_sections, ]
if (nrow(all_data) == 0) stop("Error: No data left after applying section filters.")

color_map <- section_colours[active_sections]

# Summary graph uses section names (Q1-4 for triplicate, S1-6 for duplicate)
# unless the user supplied a custom label for that section.
summary_labels <- setNames(sapply(active_sections, function(s) {
  v <- custom_labels[[s]]
  if (!is.null(v) && length(v) == 1 && !is.na(v) && trimws(as.character(v)) != "")
    trimws(as.character(v)) else s
}, USE.NAMES = FALSE), active_sections)
summary_legend_title <- if (nchar(custom_legend_title) > 0) custom_legend_title else
  if (assay_mode == "duplicate") "Section" else "Quadrant"

####### UTILITY TO BUILD PLOT + LEGEND SIDE BY SIDE #######
# bg: outer background fill — use "transparent" for web display, "white" for Excel embedding
make_fixed_plot <- function(base_plot, legend_width = 0.35, total_width = 8, height = 4, bg = "white") {
  legend <- cowplot::get_legend(base_plot)
  legend_bg <- ggdraw() + theme(plot.background = element_rect(fill = bg, color = NA)) +
    draw_plot(legend, 0, 0, 1, 1)
  plot_bg <- ggdraw() + theme(plot.background = element_rect(fill = bg, color = NA)) +
    draw_plot(base_plot + theme(legend.position = "none"), 0, 0, 1, 1)
  cowplot::plot_grid(plot_bg, legend_bg, ncol = 2, rel_widths = c(1, legend_width))
}

####### SUMMARY PLOT #######
summary_base <- ggplot(all_data, aes(x = Dilution, y = Mean, color = Titration, group = Titration)) +
  geom_line() +
  geom_point() +
  geom_errorbar(aes(ymin = Min, ymax = Max), width = 0.2) +
  scale_x_discrete(labels = function(x) ifelse(x == "0", "NSC", x)) +
  scale_y_log10(breaks = scales::log_breaks(n = 6), limits = c(10, NA)) +
  scale_color_manual(values = color_map, labels = summary_labels,
                     name = summary_legend_title) +
  labs(title = plot_title, x = "Sample Dilution", y = "Mean luminescence (cps)",
       caption = pt_caption) +
  facet_wrap(~ Plate) +
  theme_minimal(base_size = 12) +
  theme(
    panel.grid.major = element_blank(),
    panel.grid.minor = element_blank(),
    panel.border = element_rect(color = "black", fill = NA),
    plot.background = element_rect(fill = "white", color = NA),
    panel.background = element_rect(fill = "white"),
    text = element_text(color = "black"),
    axis.text.y = element_text(color = "black"),
    axis.text.x = element_text(angle = 45, vjust = 1, hjust = 1),
    axis.ticks = element_line(color = "black"),
    strip.text = element_text(color = "black"),
    plot.title = element_text(hjust = 0.5),
    plot.caption = element_text(hjust = 0, size = 10, face = "italic", color = "black",
                                margin = margin(t = 6)),
    legend.position = "right",
    legend.justification = "top",
    legend.background = element_rect(fill = "white", color = NA),
    legend.key = element_rect(fill = "white", color = NA)
  )

summary_combined <- make_fixed_plot(summary_base, legend_width = 0.35, total_width = 12, height = 9, bg = "white")
ggsave(output_plot, summary_combined, width = 12, height = 9, dpi = 96, limitsize = FALSE, bg = "white")

####### PER-PLATE PLOTS #######
for (plate in if (summary_only) character(0) else plate_sheets) {
  plate_data <- all_data[all_data$Plate == plate, ]
  if (nrow(plate_data) == 0) next

  plate_data$FullLabel <- sapply(plate_data$Titration, function(s) {
    val <- unique(plate_data$FullLabel[plate_data$Titration == s])
    val <- val[!is.na(val) & val != ""]
    if (length(val) == 0) return(s)
    return(val[1])
  })

  legend_labels <- sapply(unique(plate_data$Titration), function(s) {
    val <- unique(plate_data$FullLabel[plate_data$Titration == s])
    val <- val[!is.na(val) & val != ""]
    if (length(val) == 0) return(s)
    return(val[1])
  })
  names(legend_labels) <- unique(plate_data$Titration)


  plate_base <- ggplot(plate_data, aes(x = Dilution, y = Mean, color = Titration, group = Titration)) +
    geom_line() +
    geom_point() +
    geom_errorbar(aes(ymin = Min, ymax = Max), width = 0.2) +
    scale_x_discrete(labels = function(x) ifelse(x == "0", "NSC", x)) +
    scale_y_log10(breaks = scales::log_breaks(n = 6), limits = c(10, NA)) +
    scale_color_manual(values = color_map, labels = legend_labels, name = legend_name) +
    labs(title = plate, x = "Sample Dilution", y = "Mean luminescence (cps)",
         caption = pt_caption) +
    theme_minimal(base_size = 12) +
    theme(
      panel.grid.major = element_blank(),
      panel.grid.minor = element_blank(),
      panel.border = element_rect(color = "black", fill = NA),
      plot.background = element_rect(fill = "white"),
      panel.background = element_rect(fill = "white"),
      text = element_text(color = "black"),
      axis.text.y = element_text(color = "black"),
      axis.text.x = element_text(angle = 45, vjust = 1, hjust = 1),
      axis.ticks = element_line(color = "black"),
      strip.text = element_text(color = "black"),
      plot.title = element_text(hjust = 0.5),
      plot.caption = element_text(hjust = 0, size = 9, face = "italic", color = "black",
                                  margin = margin(t = 4)),
      legend.position = "right",
      legend.justification = "top"
    )

  # Combine with fixed panel and separate white legend area
  plate_combined <- make_fixed_plot(plate_base, legend_width = 0.4, total_width = 8, height = 4)

  plate_filename <- file.path(dirname(output_plot), paste0(plate, ".png"))
  ggsave(plate_filename, plate_combined, width = 8.5, height = 4, dpi = 150, limitsize = FALSE, bg = "white")
}

cat("🔎 Checked file path in R:", excel_file, "\n")
cat("🔎 file.exists(excel_file):", file.exists(excel_file), "\n")

script_end <- Sys.time()
elapsed <- difftime(script_end, script_start, units = "secs")
cat("⏱ Script finished at: ", script_end, "\n")
cat("⏱ Total runtime: ", round(elapsed, 2), " seconds\n")
