# Patient file updater
# Open this script in RStudio and click Source. Select the latest route workbook.
# The first run installs readxl and openxlsx from CRAN if they are missing.
#
# All workbooks go in one folder, even if you choose a different input folder
# tomorrow. To use a different folder, change the line below before the first run.
# For example, use output_folder <- "D:/Work/Patient_Files" on Windows.

run_patient_update <- function() {
  output_folder <- file.path(Sys.getenv("USERPROFILE", unset = path.expand("~")), "Patient_Files")
  first_name_first <- TRUE  # Set to FALSE to keep the original Location order.

  prompt <- "Open up your most recently updated opitiomo root file"
  cat(prompt, "\n", sep = "")
  flush.console()
  if (.Platform$OS.type == "windows") {
    filters <- matrix(c("Excel workbooks", "*.xls;*.xlsx;*.xlsm",
                        "All files", "*.*"), ncol = 2, byrow = TRUE)
    input <- utils::choose.files(caption = prompt, multi = FALSE, filters = filters)
  } else {
    input <- tryCatch(file.choose(), error = function(e) character())
  }
  if (!length(input) || !nzchar(input[1])) {
    cat("Selection canceled. No files were changed.\n")
    return(invisible(NULL))
  }
  input <- normalizePath(input[1], winslash = "/", mustWork = TRUE)
  if (!tolower(tools::file_ext(input)) %in% c("xls", "xlsx", "xlsm") ||
      startsWith(basename(input), "~$")) {
    stop("Choose the route workbook (.xls, .xlsx or .xlsm).", call. = FALSE)
  }

  packages <- c("readxl", "openxlsx")
  missing <- packages[!vapply(packages, requireNamespace, logical(1), quietly = TRUE)]
  if (length(missing)) {
    cat("Installing the required R packages.\n")
    utils::install.packages(missing, repos = "https://cloud.r-project.org")
    if (!all(vapply(packages, requireNamespace, logical(1), quietly = TRUE))) {
      stop("Install readxl and openxlsx in RStudio, then click Source again.", call. = FALSE)
    }
  }

  fields <- c("Location", "Meals", "Date", "Status")
  # readxl recognizes Excel date cells, including workbooks using the 1904 system.
  # Also accept ordinary Excel serials, ISO dates and US month/day/year text.
  date_number <- function(x) {
    if (!length(x) || is.na(x)) return(NA_real_)
    if (inherits(x, "POSIXt")) return(as.numeric(as.Date(x, tz = "UTC")))
    if (inherits(x, "Date")) return(as.numeric(x))
    x <- trimws(as.character(x))
    if (grepl("^[0-9]{4,5}([.][0-9]+)?$", x)) {
      return(floor(as.numeric(x)) + as.numeric(as.Date("1899-12-30")))
    }
    x <- sub("[ T][0-9]{1,2}:[0-9]{2}.*$", "", x)
    x <- gsub("[-.]", "/", x)
    if (grepl("^[0-9]{4}/[0-9]{1,2}/[0-9]{1,2}$", x)) {
      return(as.numeric(as.Date(x, format = "%Y/%m/%d")))
    }
    if (grepl("^[0-9]{1,2}/[0-9]{1,2}/[0-9]{4}$", x)) {
      return(as.numeric(as.Date(x, format = "%m/%d/%Y")))
    }
    if (grepl("^[0-9]{1,2}/[0-9]{1,2}/[0-9]{2}$", x)) {
      return(as.numeric(as.Date(x, format = "%m/%d/%y")))
    }
    NA_real_
  }

  clean_rows <- function(d, source_sheet = FALSE) {
    d <- as.data.frame(d, stringsAsFactors = FALSE)
    blank <- is.na(d$Location) | !nzchar(trimws(d$Location))
    if (any(blank)) {
      if (!source_sheet) stop("An existing row has no Location.")
      cat("Skipped", sum(blank), "rows with blank Location.\n")
    }
    rows <- which(!blank)
    d <- d[rows, fields, drop = FALSE]
    d$Location <- trimws(d$Location)
    d$Date <- as.Date(vapply(d$Date, date_number, numeric(1)), origin = "1970-01-01")
    if (anyNA(d$Date)) {
      bad <- rows[is.na(d$Date)] + 1L
      stop("Check the missing or invalid Date in data row(s) ",
           paste(head(bad, 10), collapse = ", "), " (header counted as row 1).", call. = FALSE)
    }
    rownames(d) <- NULL
    d
  }

  # Match headers by name and skip unneeded columns, even if their order changes.
  sheets <- readxl::excel_sheets(input)
  if (!length(sheets)) stop("This workbook has no worksheets.", call. = FALSE)
  last_sheet <- tail(sheets, 1)
  cat("Reading the rightmost tab,", last_sheet, "\n")
  headers <- names(readxl::read_excel(input, sheet = last_sheet, n_max = 0,
                                     .name_repair = "minimal", progress = FALSE))
  keys <- tolower(gsub("[^A-Za-z0-9]", "", headers))
  keys[keys %in% c("ofmeals", "numberofmeals")] <- "meals"
  wanted <- tolower(fields)
  counts <- vapply(wanted, function(k) sum(keys == k), integer(1))
  if (any(counts != 1L)) {
    stop("The rightmost tab needs exactly one column for each of these fields: ",
         paste(fields[counts != 1L], collapse = ", "), ". # Meals is accepted.", call. = FALSE)
  }
  types <- rep("skip", length(headers))
  types[match(wanted, keys)] <- c("text", "text", "list", "text")
  route <- readxl::read_excel(input, sheet = last_sheet, col_types = types,
                              .name_repair = "minimal", progress = FALSE)
  names(route) <- fields[match(keys[types != "skip"], wanted)]
  route <- clean_rows(route, source_sheet = TRUE)
  if (!nrow(route)) stop("The rightmost tab has no rows with a Location.", call. = FALSE)

  # Keep the original Location in column A. Only the filename is rearranged.
  # Example: Smith, Jamie (East) becomes Jamie_Smith_East.xlsx.
  file_stem <- function(location) {
    name <- location
    if (first_name_first && grepl("^[^,]+,[^,]+$", name) && !grepl("^[0-9]", name)) {
      parts <- trimws(strsplit(name, ",", fixed = TRUE)[[1]])
      first <- sub("\\s*\\(.*$", "", parts[2])
      tag <- substring(parts[2], nchar(first) + 1L)
      name <- paste(first, parts[1], tag)
    }
    name <- gsub("[,()]", "", name)
    name <- gsub('[<>:"/\\\\|?*[:cntrl:]]', " ", name)
    name <- gsub("[[:space:]]+", "_", trimws(name))
    name <- sub("[. ]+$", "", substr(name, 1L, 120L))
    if (!nzchar(name)) name <- "Location"
    if (grepl("^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\\.|$)", toupper(name))) {
      name <- paste0("_", name)
    }
    name
  }

  # Only replace simple one-sheet patient histories with the expected columns.
  read_history <- function(path) {
    if (length(readxl::excel_sheets(path)) != 1L) stop("The file contains other worksheets.")
    d <- readxl::read_xlsx(path, col_types = c("text", "text", "list", "text"),
                          .name_repair = "minimal", progress = FALSE)
    if (!identical(names(d), fields)) stop("The existing columns do not match the four patient columns.")
    d <- clean_rows(d)
    if (length(unique(d$Location)) > 1L) stop("The existing file contains multiple locations.")
    d
  }

  if (!dir.exists(output_folder) && !dir.create(output_folder, recursive = TRUE, mode = "0700")) {
    stop("Could not create the output folder. Check its path and permissions.", call. = FALSE)
  }
  folder <- normalizePath(output_folder, winslash = "/", mustWork = TRUE)
  cat("Patient files folder\n", folder, "\n", sep = "")
  if (file.access(folder, 2) != 0) stop("The output folder is read-only.", call. = FALSE)
  if (identical(tolower(dirname(input)), tolower(folder)) && identical(headers, fields)) {
    stop("You selected a patient file. Select the original route workbook.", call. = FALSE)
  }

  # Use the Location inside the workbook to resolve filename collisions.
  # Look for an existing numbered file before creating a new one.
  files <- list.files(folder, pattern = "\\.xlsx$", ignore.case = TRUE, all.files = TRUE)
  files <- files[!startsWith(files, "~$")]
  stems <- tolower(tools::file_path_sans_ext(files))
  destination <- function(location) {
    stem <- file_stem(location)
    key <- tolower(stem)
    hits <- which(stems == key | startsWith(stems, paste0(key, "_")))
    suffix <- substring(stems[hits], nchar(key) + 1L)
    hits <- hits[grepl("^(_[0-9]+)?$", suffix)]
    for (i in hits) {
      path <- file.path(folder, files[i])
      if (tolower(path) == tolower(input)) stop("The selected route file is also an output filename.")
      d <- read_history(path)
      if ((!nrow(d) && stems[i] == key) || (nrow(d) && d$Location[1] == location)) {
        return(list(path = path, old = d))
      }
    }
    candidate <- stem
    number <- 1L
    while (tolower(candidate) %in% stems) {
      number <- number + 1L
      candidate <- paste0(stem, "_", number)
    }
    list(path = file.path(folder, paste0(candidate, ".xlsx")), old = NULL)
  }

  # Write and verify a temporary workbook before replacing any existing file.
  header_style <- openxlsx::createStyle(
    fgFill = "#233B50", fontColour = "#FFFFFF", textDecoration = "bold",
    halign = "center", valign = "center", fontSize = 10
  )
  date_style <- openxlsx::createStyle(numFmt = "mm/dd/yyyy", halign = "center", valign = "center")
  save_history <- function(d, path, existing) {
    if (file.exists(file.path(folder, paste0("~$", basename(path))))) {
      stop("Close the patient file in Excel and run again.")
    }
    temp <- tempfile("patient-", tmpdir = folder, fileext = ".xlsx")
    on.exit(unlink(temp), add = TRUE)
    out <- d
    # Keep missing counts blank. Preserve any nonnumeric meal descriptions.
    if (all(is.na(out$Meals) | grepl("^(0|[1-9][0-9]{0,8})$", out$Meals))) {
      out$Meals <- as.numeric(out$Meals)
    }
    wb <- openxlsx::createWorkbook(creator = "Patient file updater")
    openxlsx::modifyBaseFont(wb, fontSize = 10, fontName = "Helvetica Neue")
    openxlsx::addWorksheet(wb, "Deliveries", gridLines = FALSE)
    openxlsx::writeData(wb, 1, out, headerStyle = header_style, withFilter = TRUE, keepNA = FALSE)
    openxlsx::freezePane(wb, 1, firstRow = TRUE)
    body <- seq_len(nrow(d)) + 1L
    openxlsx::addStyle(wb, 1, date_style, rows = body, cols = 3, gridExpand = TRUE)
    width <- function(x, minimum) max(minimum, ceiling(1.2 * nchar(x, type = "width")) + 5, na.rm = TRUE)
    openxlsx::setColWidths(wb, 1, cols = 1:4, widths = c(
      width(d$Location, 32), width(d$Meals, 13), 18, width(d$Status, 20)
    ))
    openxlsx::setRowHeights(wb, 1, rows = 1, heights = 22)
    openxlsx::setRowHeights(wb, 1, rows = body, heights = 16)
    openxlsx::pageSetup(wb, 1, orientation = "landscape", fitToWidth = 1,
                        left = 0.25, right = 0.25, top = 0.25, bottom = 0.25, printTitleRows = 1)
    openxlsx::saveWorkbook(wb, temp, overwrite = TRUE)
    if (!identical(read_history(temp), d)) stop("The new workbook did not pass the read-back check.")
    if (!existing && file.exists(path)) stop("A new file appeared in the folder. Run again.")
    if (!suppressWarnings(file.rename(temp, path))) {
      stop("Could not save. Close the workbook in Excel and check folder permissions.")
    }
  }

  locations <- sort(unique(route$Location), method = "radix")
  cat(sprintf("Found %d rows across %d locations.\n", nrow(route), length(locations)))
  results <- c(created = 0L, updated = 0L, unchanged = 0L, failed = 0L)
  for (i in seq_along(locations)) {
    location <- locations[i]
    incoming <- route[route$Location == location, , drop = FALSE]
    result <- tryCatch({
      target <- destination(location)
      old <- target$old
      combined <- incoming
      if (!is.null(old)) {
        # The latest sheet supplies ALL rows for each date it covers for this
        # location. Other dates stay intact. Same-day deliveries stay separate.
        keep <- !(old$Date %in% incoming$Date)
        combined <- rbind(old[keep, , drop = FALSE], incoming)
      }
      combined <- combined[order(combined$Date, seq_len(nrow(combined))), , drop = FALSE]
      rownames(combined) <- NULL
      if (identical(old, combined)) {
        "unchanged"
      } else {
        save_history(combined, target$path, existing = !is.null(old))
        if (is.null(old)) {
          files <- c(files, basename(target$path))
          stems <- c(stems, tolower(tools::file_path_sans_ext(basename(target$path))))
          "created"
        } else {
          "updated"
        }
      }
    }, error = function(e) {
      cat(sprintf("Could not process %s. %s\n", file_stem(location), conditionMessage(e)))
      "failed"
    })
    results[result] <- results[result] + 1L
    if (i %% 50L == 0L) {
      cat(sprintf("Processed %d of %d locations.\n", i, length(locations)))
      flush.console()
    }
  }
  cat(sprintf("\nCreated %d, updated %d, unchanged %d, failed %d.\n",
              results[1], results[2], results[3], results[4]))
  cat("Patient files folder\n", folder, "\n", sep = "")
  if (results["failed"] > 0L) {
    warning("Some locations were skipped. Review the messages above, then run again.", call. = FALSE)
  }
  invisible(results)
}

run_patient_update()
