#' BCA - e-Statement Rekening Giro / Tahapan (Laporan Mutasi Rekening)
#'
#' Row layout : dd/mm (no year) | KETERANGAN (type + details, many lines) | CBG |
#'              MUTASI (+ "DB" for debit) | SALDO (printed only on some rows)
#'              "PEND" instead of dd/mm marks a pending transaction (dated period end).
#' Year       : from "PERIODE : FEBRUARI 2026" or "PERIODE : 01/10/2026 - 22/10/2026"
#' Summary    : last page of each statement - SALDO AWAL, MUTASI CR (amount + count),
#'              MUTASI DB (amount + count), SALDO AKHIR (newer layout prints "SALDO :" twice)
#' Several statements in one PDF (e.g. downloaded April..October as one file) are split
#' on the PERIODE header, parsed one by one and joined into one statement.

bca_detect <- function(doc) {
  t <- gsub(" ", "", doc_all_text(doc))      # header fonts are letter-spaced
  keyword_score(t, c("REKENINGGIRO|REKENINGTAHAPAN|REKENINGKORAN", "KETERANGAN", "MUTASI",
                     "SALDOAWAL", "BCAberhak", "Bersambungkehalamanberikut"),
                required = "BCA")
}

#' Join words whose boxes almost touch (letter-spaced header text)
merge_tight_words <- function(w, gap = 1.2) {
  if (nrow(w) == 0) return(character())
  out <- w$text[1]
  for (i in seq_len(nrow(w))[-1]) {
    if (w$x[i] - w$x2[i - 1] <= gap) out[length(out)] <- paste0(out[length(out)], w$text[i])
    else out <- c(out, w$text[i])
  }
  out
}

#' Statement period from the compact PERIODE value ("APRIL2026" or "01/10/2026-22/10/2026")
bca_period <- function(value) {
  if (grepl("^\\d{1,2}/\\d{1,2}/\\d{4}-\\d{1,2}/\\d{1,2}/\\d{4}", value)) {
    d <- strsplit(value, "-")[[1]]
    return(list(start = parse_num_date(d[1]), end = parse_num_date(d[2])))
  }
  m <- month_number(grab(value, "^([A-Za-z]+)(\\d{4})", 1))
  if (is.na(m)) return(list(start = as.Date(NA), end = as.Date(NA)))
  ps <- make_date(grab(value, "^([A-Za-z]+)(\\d{4})", 2), m, 1)
  list(start = ps, end = seq(ps, by = "month", length.out = 2)[2] - 1)
}

#' Parse one statement (the pages of one PERIODE)
bca_parse_one <- function(doc) {
  L <- doc$lines
  compact <- gsub(" ", "", L$text)

  # ---- Meta (first page header)
  rek <- which(grepl("NO\\.REKENING:", compact))[1]
  rw <- line_words(doc, L$line_id[rek])
  pd <- bca_period(sub(".*PERIODE:", "", compact[which(grepl("PERIODE:", compact))[1]]))
  ps <- pd$start; pe <- pd$end
  meta <- list(account_no = grab(compact[rek], "NO\\.REKENING:(\\d+)"),
               account_name = paste(merge_tight_words(rw[rw$x < 300, ]), collapse = " "),
               currency = grab(compact[which(grepl("MATAUANG:", compact))[1]], "MATAUANG:([A-Z]{3})"),
               period_start = ps, period_end = pe)

  # ---- Summary (last page)
  stated <- list()
  sv <- function(i) {
    if (length(i) == 0 || is.na(i)) return(c(NA, NA))
    w <- line_words(doc, L$line_id[i])
    a <- w$text[is_amount(w$text)]
    c(parse_amount(a[1]), if (length(a) > 1) as.numeric(gsub(",", "", a[2])) else NA)
  }
  saldo <- which(grepl("^SALDO(AWAL|AKHIR)?:", compact))
  stated$opening <- sv(c(which(grepl("^SALDOAWAL:", compact)), saldo)[1])[1]
  cr <- sv(tail(which(grepl("^MUTASICR:", compact)), 1)); db <- sv(tail(which(grepl("^MUTASIDB:", compact)), 1))
  stated$total_credit <- cr[1]; stated$n_credit <- as.integer(cr[2])
  stated$total_debit <- db[1]; stated$n_debit <- as.integer(db[2])
  stated$closing <- sv(rev(c(which(grepl("^SALDOAKHIR:", compact)), if (length(saldo) > 1) tail(saldo, 1)))[1])[1]

  # ---- Transactions
  hdr_re <- "^TANGGALKETERANGAN"
  hi <- which(grepl(hdr_re, compact))[1]
  th <- line_words(doc, L$line_id[hi])
  ket_x <- min(th$x[th$x > 100]) - 80            # first KETERANGAN column (type)
  det_x <- th$x[grepl("^C$|^CBG", th$text)][1] - 120  # second KETERANGAN column (details)
  cbg_x <- th$x[grepl("^C$|^CBG", th$text)][1] - 5
  mut_x <- cbg_x + 40
  saldo_x <- th$x[grepl("^SALD", th$text)][1] - 15

  body <- table_lines(doc, header = hdr_re, compact_header = TRUE,
                      stop = "Bersambung ke halaman|^SALDO( AWAL)? :|^MUTASI (CR|DB) :")
  rows <- list(); cur <- NULL
  for (id in body$line_id) {
    w <- line_words(doc, id)
    pend <- w$text[1] == "PEND" && w$x[1] < ket_x
    if (grepl("^\\d\\d/\\d\\d$", w$text[1]) || pend) {
      if (!is.null(cur)) rows[[length(rows) + 1]] <- cur
      cur <- NULL
      typ <- paste(w$text[w$x >= ket_x & w$x < det_x], collapse = " ")
      if (grepl("^SALDO AWAL", typ)) {
        if (is.na(stated$opening)) stated$opening <- parse_amount(tail(w$text, 1))
        next
      }
      mw <- w[w$x >= mut_x & w$x < saldo_x, ]
      amt_i <- which(is_amount(mw$text))
      amount <- parse_amount(mw$text[amt_i[1]])
      is_db <- any(mw$text == "DB") || grepl("DB$", mw$text[amt_i[1]])
      sw <- w[w$x >= saldo_x & is_amount(w$text), ]
      det <- paste(w$text[w$x >= det_x & w$x < cbg_x], collapse = " ")
      first <- paste(c(if (pend) "(PEND)", typ, det)[nchar(c(if (pend) "(PEND)", typ, det)) > 0], collapse = " ")
      cur <- list(date = if (pend) pe else date_from_day_month(w$text[1], ps, pe),
                  desc = first,
                  debit = if (is_db) amount else 0, credit = if (is_db) 0 else amount,
                  balance = if (nrow(sw) > 0) parse_amount(sw$text[1]) else NA, page = w$page[1])
    } else if (!is.null(cur)) {
      txt <- paste(w$text[w$x >= ket_x & w$x < cbg_x], collapse = " ")
      if (nchar(txt)) cur$desc <- c(cur$desc, txt)
    }
  }
  if (!is.null(cur)) rows[[length(rows) + 1]] <- cur

  new_statement(rows_to_txns(rows), meta, stated)
}

bca_parse <- function(doc) {
  # one segment per run of pages with the same PERIODE value
  L <- doc$lines
  compact <- gsub(" ", "", L$text)
  per <- vapply(seq_len(doc$n_pages), function(p) {
    i <- which(L$page == p & grepl("PERIODE:", compact))[1]
    if (is.na(i)) NA_character_ else sub(".*PERIODE:", "", compact[i])
  }, "")
  for (p in seq_along(per)[-1]) if (is.na(per[p])) per[p] <- per[p - 1]
  seg <- cumsum(c(TRUE, per[-1] != per[-length(per)] | is.na(per[-1]) != is.na(per[-length(per)])))
  if (max(seg) == 1) return(bca_parse_one(doc))

  parts <- lapply(unique(seg), function(s) {
    pages <- which(seg == s)
    d <- doc
    d$lines <- L[L$page %in% pages, ]
    d$words <- doc$words[doc$words$page %in% pages, ]
    bca_parse_one(d)
  })
  first <- parts[[1]]; last <- parts[[length(parts)]]
  sum_or_na <- function(field) {
    v <- vapply(parts, function(x) as.numeric(x$stated[[field]]), 0)
    if (any(is.na(v))) NA else sum(v)
  }
  # letter-spaced headers can split the name; keep the version with the fewest words
  names <- vapply(parts, function(x) x$meta$account_name %||% NA_character_, "")
  names <- names[!is.na(names) & nzchar(names)]
  meta <- modifyList(first$meta, list(period_end = last$meta$period_end))
  if (length(names)) meta$account_name <- names[which.min(lengths(strsplit(names, " ")))]
  new_statement(do.call(rbind, lapply(parts, `[[`, "txns")), meta,
                list(opening = first$stated$opening, closing = last$stated$closing,
                     total_debit = sum_or_na("total_debit"), total_credit = sum_or_na("total_credit"),
                     n_debit = sum_or_na("n_debit"), n_credit = sum_or_na("n_credit")))
}

register_bank(id = "BCA", name = "Bank Central Asia (BCA)", variant = "e-Statement Rekening Giro",
              description = "e-Statement BCA: TANGGAL (DD/MM), KETERANGAN, CBG, MUTASI (DB), SALDO",
              detect = bca_detect, parse = bca_parse)
