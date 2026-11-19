#' BRI - "Laporan Transaksi Pinjaman" (BRISIM loan statement, e.g. KMK RC)
#'
#' Row layout : dd/mm/yy | Uraian Transaksi (1+ lines) | Debet | Kredit | Saldo
#'              Table opens with "SALDO AWAL" and closes with "SALDO AKHIR".
#' Balance    : Saldo is the outstanding PRINCIPAL. A drawdown (Pencairan) is a debit and
#'              raises it, a principal repayment is a credit and lowers it; interest billed
#'              (debit) and interest paid (credit) leave it unchanged -> balance_type "loan".
#' Summary    : SALDO POKOK AWAL | TOTAL MUTASI DEBET | TOTAL MUTASI KREDIT | SALDO POKOK AKHIR

bri_loan_detect <- function(doc) {
  keyword_score(doc_all_text(doc),
                c("LAPORAN TRANSAKSI PINJAMAN", "BRISIM", "Plafond", "SALDO POKOK AWAL",
                  "TOTAL MUTASI DEBET", "Tagihan Berikutnya", "Unit Kerja"),
                required = "TRANSAKSI PINJAMAN")
}

# Rows that do not move the principal: interest, penalties and fees
BRI_LOAN_NON_PRINCIPAL <- "bunga|denda|provisi|biaya|admin|materai|meterai|asuransi|premi"

bri_loan_parse <- function(doc) {
  L <- doc$lines
  txt <- gsub("\\s+", " ", doc_all_text(doc))

  # ---- Meta
  period <- regmatches(txt, regexec("Periode Transaksi\\s*:\\s*(\\d\\d/\\d\\d/\\d\\d)\\s*-\\s*(\\d\\d/\\d\\d/\\d\\d)", txt))[[1]]
  meta <- list(account_no = grab(txt, "No\\. Rekening\\s*:\\s*(\\d+)"),
               currency = grab(txt, "Valuta\\s*:\\s*([A-Z]{3})"),
               period_start = if (length(period) == 3) parse_num_date(period[2]) else as.Date(NA),
               period_end = if (length(period) == 3) parse_num_date(period[3]) else as.Date(NA),
               balance_type = "loan")
  to_line <- which(grepl("^Kepada", L$text))[1]
  if (!is.na(to_line)) {
    # the borrower is the first line below "Kepada Yth." in the left column
    for (k in seq(to_line + 1, length.out = 4)) {
      w <- line_words(doc, L$line_id[k])
      if (any(w$x < 300)) { meta$account_name <- paste(w$text[w$x < 300], collapse = " "); break }
    }
  }

  # ---- Summary: label line, values on the next line
  stated <- list()
  si <- which(grepl("SALDO POKOK AWAL", L$text) & grepl("SALDO POKOK AKHIR", L$text))[1]
  if (!is.na(si)) {
    v <- strsplit(L$text[si + 1], " ")[[1]]
    v <- parse_amount(v[is_amount(v)])
    if (length(v) == 4) stated <- list(opening = v[1], total_debit = v[2], total_credit = v[3], closing = v[4])
  }

  # ---- Transactions
  hdr_re <- "^Tanggal Transaksi Uraian"
  th <- line_words(doc, L$line_id[which(grepl(hdr_re, L$text))[1]])
  desc_x <- th$x[th$text == "Uraian"][1] - 70
  deb_x <- th$x[th$text == "Debet"][1] - 15
  cr_x <- th$x[th$text == "Kredit"][1] - 20
  bal_x <- th$x[th$text == "Saldo"][1] - 20
  body <- table_lines(doc, header = hdr_re, stop = "^SALDO AKHIR|^SALDO POKOK AWAL|Created By")
  body <- body[!grepl("^SALDO AWAL", body$text), ]

  rows <- list()
  cur <- NULL
  for (id in body$line_id) {
    w <- line_words(doc, id)
    if (grepl("^\\d\\d/\\d\\d/\\d\\d$", w$text[1]) && w$x[1] < desc_x) {
      if (!is.null(cur)) rows[[length(rows) + 1]] <- cur
      amt <- function(x_from, x_to) parse_amount(w$text[w$x >= x_from & w$x < x_to & is_amount(w$text)][1])
      cur <- list(date = parse_num_date(w$text[1]),
                  desc = paste(w$text[w$x >= desc_x & w$x < deb_x], collapse = " "),
                  debit = amt(deb_x, cr_x), credit = amt(cr_x, bal_x), balance = amt(bal_x, Inf),
                  page = w$page[1])
    } else if (!is.null(cur)) {
      d <- paste(w$text[w$x >= desc_x & w$x < deb_x], collapse = " ")
      if (nchar(d)) cur$desc <- c(cur$desc, d)
    }
  }
  if (!is.null(cur)) rows[[length(rows) + 1]] <- cur

  txns <- rows_to_txns(rows)
  txns$principal <- !(grepl(BRI_LOAN_NON_PRINCIPAL, txns$description, ignore.case = TRUE) &
                        !grepl("pokok", txns$description, ignore.case = TRUE))
  new_statement(txns, meta, stated)
}

register_bank(id = "BRI", name = "Bank Rakyat Indonesia (BRI)",
              variant = "Laporan Transaksi Pinjaman",
              description = "Rekening pinjaman BRISIM (mis. KMK): Debet, Kredit, Saldo pokok",
              detect = bri_loan_detect, parse = bri_loan_parse)
