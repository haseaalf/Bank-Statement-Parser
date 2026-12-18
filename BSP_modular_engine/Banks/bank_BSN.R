#' BSN (Bank Syariah Nasional, formerly BTN Syariah) - Rekening Koran Giro
#'
#' The PDF is a pre-printed form: column titles and the bank name are not in the text.
#' Words are split into glyph runs ("1- 01- 2026", "1, 901, 550. 41"), so dates and
#' amounts are rebuilt by joining the pieces of a column.
#' Row layout : date (d-mm-yyyy) | code + description (more lines below) | amount | C/D | balance
#' Header     : account number, period "d-mm-yyyy - d-mm-yyyy", name, PLAFOND, PRODUCT CODE
#' Balances   : "SALDO AWAL :" on page 1, "SALDO SEBELUMNYA :" (carried) on the next pages;
#'              no totals and no closing balance are printed

bsn_detect <- function(doc) {
  t <- gsub(" ", "", doc_all_text(doc))
  keyword_score(t, c("PRODUCTCODE", "PLAFOND", "WADIAH", "SALDOAWAL", "SALDOSEBELUMNYA", "CASA"),
                required = "PRODUCTCODE.*WADIAH|WADIAH.*PRODUCTCODE")
}

# column bounds (PDF points; the form is fixed)
BSN_COLS <- list(desc = 90, amount = 340, mark = 425, balance = 495)
# glyph runs of one word are at most ~4 pt apart, words at least ~5 pt
BSN_WORD_GAP <- 4.5

bsn_parse <- function(doc) {
  L <- doc$lines
  compact <- gsub(" ", "", L$text)
  join <- function(w, lo, hi) paste(w$text[w$x >= lo & w$x < hi], collapse = "")

  # ---- Meta (page 1 header)
  p1 <- L[L$page == 1, ]
  acct <- p1[grepl("^\\d{8,}$", compact[L$page == 1]) & p1$y < 100, ][1, ]
  per_i <- which(L$page == 1 & grepl("^\\d{1,2}-\\d{2}-\\d{4}-\\d{1,2}-\\d{2}-\\d{4}$", compact))[1]
  pd <- regmatches(compact[per_i], regexec("^(\\d{1,2}-\\d{2}-\\d{4})-(\\d{1,2}-\\d{2}-\\d{4})$", compact[per_i]))[[1]]
  name_i <- which(L$page == 1 & grepl("PLAFOND", compact))[1]
  nw <- line_words(doc, L$line_id[name_i])
  meta <- list(account_no = if (nrow(acct)) gsub(" ", "", acct$text) else NA_character_,
               account_name = paste(merge_tight_words(nw[nw$x < nw$x[grepl("^PL", nw$text)][1] - 5, ], gap = 2), collapse = " "),
               currency = "IDR",
               period_start = if (length(pd) == 3) parse_num_date(pd[2]) else as.Date(NA),
               period_end = if (length(pd) == 3) parse_num_date(pd[3]) else as.Date(NA))

  open_i <- which(L$page == 1 & grepl("^SALDOAWAL:", compact))[1]
  stated <- list(opening = if (!is.na(open_i))
    parse_amount(join(line_words(doc, L$line_id[open_i]), BSN_COLS$balance, Inf)) else NA)

  # ---- Transactions: after the SALDO AWAL / SALDO SEBELUMNYA line of every page
  rows <- list(); cur <- NULL
  for (p in seq_len(doc$n_pages)) {
    pl <- L[L$page == p, ]
    s <- which(grepl("^SALDO(AWAL|SEBELUMNYA):", gsub(" ", "", pl$text)))[1]
    if (is.na(s)) next
    for (id in pl$line_id[seq_len(nrow(pl)) > s]) {
      w <- line_words(doc, id)
      if (grepl("^\\d{1,2}-$", w$text[1]) && w$x[1] < BSN_COLS$desc) {
        if (!is.null(cur)) rows[[length(rows) + 1]] <- cur
        mark <- w$text[w$x >= BSN_COLS$mark & w$x < BSN_COLS$balance]
        amount <- parse_amount(join(w, BSN_COLS$amount, BSN_COLS$mark))
        dw <- w[w$x >= BSN_COLS$desc & w$x < BSN_COLS$amount, ]
        cur <- list(date = parse_num_date(join(w, 0, BSN_COLS$desc)),
                    desc = paste(merge_tight_words(dw, gap = BSN_WORD_GAP), collapse = " "),
                    debit = if (any(mark == "D")) amount else 0,
                    credit = if (any(mark == "C")) amount else 0,
                    balance = parse_amount(join(w, BSN_COLS$balance, Inf)), page = p)
      } else if (!is.null(cur)) {
        # description lines; the footer (print date, branch) lies right of the columns
        dw <- w[w$x >= BSN_COLS$desc & w$x < BSN_COLS$amount, ]
        if (nrow(dw) > 0) cur$desc <- c(cur$desc, paste(merge_tight_words(dw, gap = BSN_WORD_GAP), collapse = " "))
      }
    }
  }
  if (!is.null(cur)) rows[[length(rows) + 1]] <- cur

  new_statement(rows_to_txns(rows), meta, stated)
}

register_bank(id = "BSN", name = "Bank Syariah Nasional (BSN, eks BTN Syariah)", variant = "Rekening Koran Giro",
              description = "Rekening koran giro BSN (form tanpa judul kolom): tanggal, keterangan, mutasi, D/C, saldo",
              detect = bsn_detect, parse = bsn_parse)
