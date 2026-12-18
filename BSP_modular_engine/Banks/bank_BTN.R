#' BTN - Account Statement (BTN Cash Management, cashmanagement.btn.co.id)
#'
#' Row layout : No | Posting Date (dd/mm) | Posting Time | Eff Date | Eff Time | Description |
#'              Debit | Credit | Balance | Ref No.
#'              Two renderings exist:
#'              - browser print: the description starts on the anchor line (the one with
#'                No + dates + amounts) and continues below; Ref No on the anchor line;
#'                the table header is printed on page 1 only
#'              - PDF export: the description is vertically centred, its first line (with the
#'                Ref No) sits just above the anchor line
#'              Amounts are right-aligned: a column is told by the amount's right edge.
#' Summary    : Starting Balance, Ending Balance, Total Transaction Debit / Credit (counts),
#'              "Total <debit> <credit>" under the table

btn_detect <- function(doc) {
  keyword_score(doc_all_text(doc),
                c("Account Statement", "Account Organization Unit", "Starting Balance", "Ending Balance",
                  "Total Transaction Debit", "Posting", "Eff", "btn"),
                required = "Account Organization Unit")
}

btn_parse <- function(doc) {
  L <- doc$lines
  txt <- gsub("\\s+", " ", doc_all_text(doc))

  # ---- Meta
  per <- grab(txt, "Period\\s*:\\s*(\\S+(?:\\s*-\\s*\\d{1,2}-\\w{3}-\\d{4})?)")
  if (grepl("^\\d{2}-\\d{4}$", per)) {                    # "06-2026"
    ps <- make_date(sub(".*-", "", per), sub("-.*", "", per), 1)
    pe <- seq(ps, by = "month", length.out = 2)[2] - 1
  } else {                                                # "01-Jul-2026 - 31-Jul-2026"
    pd <- strsplit(per, "\\s*-\\s*(?=\\d{1,2}-\\w{3}-\\d{4})", perl = TRUE)[[1]]
    ps <- parse_text_date(pd[1]); pe <- parse_text_date(pd[2])
  }
  meta <- list(account_no = grab(txt, "Account\\s*:\\s*(\\d{6,})"),
               account_name = grab(txt, "Company\\s*:\\s*(.*?)\\s+Account\\s*:"),
               currency = grab(txt, "Starting Balance\\s*:\\s*([A-Z]{3})"),
               period_start = ps, period_end = pe)
  amt <- function(label) parse_amount(grab(txt, paste0(label, "\\s*:\\s*[A-Z]{3}\\s*([0-9.,-]+)")))
  tot <- regmatches(txt, regexec("Total ([0-9,]+\\.\\d{2}) ([0-9,]+\\.\\d{2})", txt))[[1]]
  stated <- list(opening = amt("Starting Balance"), closing = amt("Ending Balance"),
                 n_debit = as.integer(grab(txt, "Total Transaction Debit\\s*:\\s*(\\d+)")),
                 n_credit = as.integer(grab(txt, "Total Transaction Credit\\s*:\\s*(\\d+)")),
                 total_debit = if (length(tot) == 3) parse_amount(tot[2]) else NA,
                 total_credit = if (length(tot) == 3) parse_amount(tot[3]) else NA)

  # ---- Columns (header on page 1)
  hdr_re <- "^No\\. Posting"
  th <- line_words(doc, L$line_id[which(grepl(hdr_re, L$text) & grepl("Balance", L$text))[1]])
  hx <- function(re) th$x[grepl(re, th$text)][1]
  debit_x <- hx("^Debit$"); credit_x <- hx("^Credit$"); balance_x <- hx("^Balance$")
  # amounts end before the Ref No column (the browser print puts its header right above it)
  ref_x <- min(hx("^Ref"), balance_x + 70) - 5
  is_amt <- function(x) is_amount(x) & grepl("\\.\\d{2}$", x)
  # Ref No: a long digit string right of the Balance column (the PDF export prints it
  # left of its header, so the header position is not used)
  is_ref <- function(w) w$x >= balance_x + 30 & grepl("^\\d{15,}$", w$text)

  body <- table_lines(doc, header = hdr_re, header_optional = TRUE,
                      stop = "^Total [0-9]", skip = "cashmanagement\\.btn|^\\d\\d/\\d\\d/\\d{4} \\d\\d:\\d\\d:\\d\\d$")
  # page 1 without header_optional would start at the header; drop what is above it there
  h1 <- L[which(grepl(hdr_re, L$text) & grepl("Balance", L$text))[1], ]
  body <- body[!(body$page == h1$page & body$y <= h1$y + 10), ]
  body$anchor <- grepl("^\\d+ \\d\\d/\\d\\d \\d\\d:\\d\\d:\\d\\d \\d\\d/\\d\\d ", body$text)
  if (!any(body$anchor)) return(new_statement(new_txns(), meta, stated))

  # description column starts after the Eff Time of the anchor lines
  desc_x <- stats::median(vapply(body$line_id[body$anchor], function(id) line_words(doc, id)$x2[5], 0)) + 3
  has_ref <- vapply(body$line_id, function(id) any(is_ref(line_words(doc, id))), logical(1))
  # PDF export: the Ref No sits on the line above the anchor -> rows start a few points earlier
  centred <- mean(has_ref[!body$anchor]) > 0 && sum(has_ref & !body$anchor) >= sum(has_ref & body$anchor)
  lead <- if (centred) 9 else 0.5

  desc_of <- function(id) {
    w <- line_words(doc, id)
    keep <- w$x >= desc_x & w$x < ref_x & !is_ref(w) & !(is_amt(w$text) & w$x2 >= debit_x)
    paste(w$text[keep], collapse = " ")
  }
  rows <- list()
  for (p in unique(body$page)) {
    pb <- body[body$page == p, ]
    a <- pb[pb$anchor, ]
    base <- length(rows)                      # rows of earlier pages
    for (j in seq_len(nrow(a))) rows[[base + j]] <- list(id = a$line_id[j], desc = character(), page = p)
    # row k owns the lines from (its anchor - lead) up to (next anchor - lead); lines above the
    # first row of the page continue the previous page's last row
    k <- findInterval(pb$y, a$y - lead)
    for (i in seq_len(nrow(pb))) {
      target <- if (k[i] == 0) base else base + k[i]
      if (target == 0) next
      d <- desc_of(pb$line_id[i])
      if (nchar(d)) rows[[target]]$desc <- c(rows[[target]]$desc, d)
    }
  }

  txns <- lapply(rows, function(r) {
    w <- line_words(doc, r$id)
    am <- w[is_amt(w$text) & w$x < ref_x, ]
    col <- function(lo, hi) parse_amount(am$text[am$x2 >= lo & am$x2 < hi][1])
    list(date = date_from_day_month(w$text[2], ps, pe), desc = r$desc,
         debit = col(debit_x, credit_x), credit = col(credit_x, balance_x),
         balance = col(balance_x, ref_x), page = r$page)
  })

  new_statement(rows_to_txns(txns), meta, stated)
}

register_bank(id = "BTN", name = "Bank Tabungan Negara (BTN)", variant = "Account Statement (Cash Management)",
              description = "Account Statement BTN Cash Management: No, Posting/Eff Date & Time, Description, Debit, Credit, Balance, Ref No.",
              detect = btn_detect, parse = btn_parse)
