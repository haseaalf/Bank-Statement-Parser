#' Bank Mandiri - Account Statement (Kopra by Mandiri / Mandiri Cash Management)
#'
#' Row layout : the line holding the Balance is the anchor; date ("13 Mar 2026," + time)
#'              and Remark lines sit above and below it. Large amounts are sometimes
#'              printed a few points above the Balance (own text line), so amounts are
#'              taken from lines within AMOUNT_DY of the anchor and assigned to a column
#'              by their right edge (amounts are right-aligned under the headers).
#' Summary    : Opening / Closing Balance, No. of Debit / Credit, Total Amount
#'              Debited / Credited

mandiri_detect <- function(doc) {
  keyword_score(doc_all_text(doc),
                c("Account Statement Summary", "Posting Date", "Remark", "Reference No",
                  "Total Amount Debited", "Mandiri"),
                required = "Mandiri")
}

mandiri_parse <- function(doc) {
  L <- doc$lines

  # ---- Summary (label line followed by value line, values aligned under labels)
  value_below <- function(label_re, x_from, x_to) {
    i <- which(grepl(label_re, L$text))[1]
    if (is.na(i)) return(NA_character_)
    w <- line_words(doc, L$line_id[i + 1])
    paste(w$text[w$x >= x_from & w$x < x_to], collapse = " ")
  }
  hdr <- line_words(doc, L$line_id[which(grepl("^Account No\\.", L$text))[1]])
  col2 <- hdr$x[hdr$text == "Account"][2] - 2      # "Account Name" column
  col3 <- hdr$x[hdr$text == "Alias"] - 2

  period <- value_below("^Period", 0, col2)
  pd <- strsplit(period, " - ")[[1]]
  meta <- list(account_no = value_below("^Account No\\.", 0, col2),
               account_name = value_below("^Account No\\.", col2, col3),
               currency = value_below("^Period", col2, col3),
               period_start = parse_text_date(pd[1]),
               period_end = parse_text_date(pd[2]))
  stated <- list(opening = parse_amount(value_below("^Opening Balance", 0, col2)),
                 n_debit = as.integer(value_below("^Opening Balance", col2, col3)),
                 total_debit = parse_amount(value_below("^Opening Balance", col3, Inf)),
                 closing = parse_amount(value_below("^Closing Balance", 0, col2)),
                 n_credit = as.integer(value_below("^Closing Balance", col2, col3)),
                 total_credit = parse_amount(value_below("^Closing Balance", col3, Inf)))

  # ---- Transactions
  body <- table_lines(doc, header = "^Posting Date.*Balance", stop = "For further questions|Page \\d+ of")
  th <- line_words(doc, L$line_id[which(grepl("^Posting Date.*Balance", L$text))[1]])
  remark_x <- th$x[th$text == "Remark"] - 5
  ref_x <- th$x[th$text == "Reference"] - 5

  # column cut points between the right edges of the Debit / Credit / Balance headers
  hx2 <- function(t) th$x2[th$text == t][1]
  cut_dc <- (hx2("Debit") + hx2("Credit")) / 2
  cut_cb <- (hx2("Credit") + hx2("Balance")) / 2
  AMOUNT_DY <- 7
  # amounts always carry 2 decimals; bare numbers in the Reference column (invoice or reference codes) are not amounts
  is_amt <- function(x) is_amount(x) & grepl("[.,]\\d{2}$", x)
  amounts <- function(id) { w <- line_words(doc, id); w[is_amt(w$text) & w$x > ref_x, ] }

  is_anchor <- vapply(body$line_id, function(id) any(amounts(id)$x2 >= cut_cb), logical(1))
  anchors <- body[is_anchor, ]
  owner <- nearest_anchor(body, anchors)

  rows <- lapply(seq_len(nrow(anchors)), function(a) {
    blk <- body[which(owner == a), ]
    blk <- blk[order(blk$y), ]
    date_txt <- character(); remark <- character(); ref <- character()
    for (id in blk$line_id) {
      w <- line_words(doc, id)
      date_txt <- c(date_txt, w$text[w$x < remark_x])
      r <- w$text[w$x >= remark_x & w$x < ref_x]
      if (length(r)) remark <- c(remark, paste(r, collapse = " "))
    }
    aw <- line_words(doc, anchors$line_id[a])
    near <- body$line_id[body$page == anchors$page[a] & abs(body$y - anchors$y[a]) <= AMOUNT_DY &
                           (!is_anchor | body$line_id == anchors$line_id[a])]
    am <- do.call(rbind, lapply(near, amounts))
    col <- function(lo, hi) parse_amount(am$text[am$x2 >= lo & am$x2 < hi][1])
    refs <- aw$text[aw$x >= ref_x & !is_amt(aw$text) & aw$text != "-"]
    list(date = parse_text_date(paste(date_txt, collapse = " ")),
         desc = c(remark, refs), debit = col(-Inf, cut_dc), credit = col(cut_dc, cut_cb),
         balance = col(cut_cb, Inf), page = anchors$page[a])
  })

  # Remark lines printed above the table header of the next page continue the last row of
  # the previous page (the page banner "Account Statement / Created ..." sits left of remark_x)
  row_page <- vapply(rows, function(r) as.numeric(r$page), 0)
  for (p in setdiff(seq_len(doc$n_pages), 1)) {
    pl <- L[L$page == p, ]
    h <- which(grepl("^Posting Date.*Balance", pl$text))[1]
    last <- max(c(0, which(row_page < p)))
    if (is.na(h) || h == 1 || last == 0) next
    for (id in pl$line_id[seq_len(h - 1)]) {
      w <- line_words(doc, id)
      if (nrow(w) > 0 && all(w$x >= remark_x)) {
        rows[[last]]$desc <- c(rows[[last]]$desc, paste(w$text[w$text != "-"], collapse = " "))
      }
    }
  }

  new_statement(rows_to_txns(rows), meta, stated)
}

register_bank(id = "MANDIRI", name = "Bank Mandiri", variant = "Account Statement (Kopra)",
              description = "Account Statement Kopra by Mandiri: Posting Date, Remark, Reference No., Debit, Credit, Balance",
              detect = mandiri_detect, parse = mandiri_parse)
