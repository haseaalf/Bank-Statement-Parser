#' BNI - Transaction Inquiry (BNIDirect)
#'
#' Row layout : No | Post Date (date, time below) | Branch (2-4 lines) | Journal No. |
#'              Description (1-3 lines) | Amount | Db/Cr (C = credit, D = debit) | Balance
#'              The line with No + date + amounts opens a row; the lines below continue it.
#' Summary    : every page header - Beginning Balance, Total Debit, Total Credit
#'              (no closing balance)

bni_inquiry_detect <- function(doc) {
  keyword_score(doc_all_text(doc),
                c("Account Information", "TRANSACTION INQUIRY", "Beginning Balance", "Total Debit",
                  "Total Credit", "Post Date", "Journal", "Db/Cr"),
                required = "TRANSACTION INQUIRY")
}

bni_inquiry_parse <- function(doc) {
  L <- doc$lines
  txt <- gsub("\\s+", " ", doc_all_text(doc))

  acc <- regmatches(txt, regexec("Account\\s*:\\s*(\\d+)\\s*/\\s*(.*?)\\s*\\(\\s*([A-Z]{3})\\s*\\)", txt))[[1]]
  per <- regmatches(txt, regexec("Period\\s*:\\s*(\\S+)\\s*-\\s*(\\S+)", txt))[[1]]
  meta <- list(account_no = if (length(acc) == 4) acc[2] else NA,
               account_name = if (length(acc) == 4) acc[3] else NA,
               currency = if (length(acc) == 4) acc[4] else "IDR",
               period_start = parse_text_date(per[2]), period_end = parse_text_date(per[3]))
  amt <- function(label) parse_amount(grab(txt, paste0(label, "\\s*:\\s*([0-9.,-]+)")))
  stated <- list(opening = amt("Beginning Balance"), total_debit = amt("Total Debit"),
                 total_credit = amt("Total Credit"))

  hdr_re <- "^No\\. Post Date"
  th <- line_words(doc, L$line_id[which(grepl(hdr_re, L$text))[1]])
  desc_x <- th$x[th$text == "Journal"][1] + 60
  amt_x <- th$x[th$text == "Amount"][1] - 30
  drcr_x <- th$x[th$text == "Db/Cr"][1] - 2
  bal_x <- th$x[th$text == "Balance"][1] - 20

  body <- table_lines(doc, header = hdr_re)
  rows <- list(); cur <- NULL
  for (id in body$line_id) {
    w <- line_words(doc, id)
    if (nrow(w) > 1 && grepl("^\\d+$", w$text[1]) && grepl("^\\d\\d/\\d\\d/\\d{4}$", w$text[2])) {
      if (!is.null(cur)) rows[[length(rows) + 1]] <- cur
      a <- w$text[w$x >= amt_x & w$x < drcr_x & is_amount(w$text)]
      mark <- w$text[w$x >= drcr_x & w$x < bal_x]
      b <- w$text[w$x >= bal_x & is_amount(w$text)]
      amount <- parse_amount(a[1])
      cur <- list(date = parse_num_date(w$text[2]),
                  desc = paste(w$text[w$x >= desc_x & w$x < amt_x], collapse = " "),
                  debit = if (any(mark == "D")) amount else 0,
                  credit = if (any(mark == "C")) amount else 0,
                  balance = if (length(b)) parse_amount(b[1]) else NA, page = w$page[1])
    } else if (!is.null(cur)) {
      d <- paste(w$text[w$x >= desc_x & w$x < amt_x], collapse = " ")
      if (nchar(d) && d != "-") cur$desc <- c(cur$desc, d)
    }
  }
  if (!is.null(cur)) rows[[length(rows) + 1]] <- cur

  new_statement(rows_to_txns(rows), meta, stated)
}

register_bank(id = "BNI", name = "Bank Negara Indonesia (BNI)", variant = "Transaction Inquiry (BNIDirect)",
              description = "Transaction Inquiry BNIDirect: No, Post Date, Branch, Journal No., Description, Amount, Db/Cr, Balance",
              detect = bni_inquiry_detect, parse = bni_inquiry_parse)
