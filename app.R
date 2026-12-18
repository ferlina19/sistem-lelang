library(shiny)
library(bslib)
library(DT)
library(dplyr)
library(tidyr)
library(readxl)
library(openxlsx)
library(googlesheets4)
library(pdftools)
library(stringr)
library(ggplot2)

# ==============================================================================
# 1. INISIALISASI DATABASE CLOUD (GOOGLE SHEETS) & MASTER KONVERSI KADAR
# ==============================================================================
google_json <- trimws(Sys.getenv("GOOGLE_JSON"))
SHEET_URL   <- gsub('^"|"$', '', trimws(Sys.getenv("SHEET_URL")))

if (nzchar(google_json)) {
  json_path <- tempfile(fileext = ".json")
  writeBin(charToRaw(google_json), json_path)
  gs4_auth(path = json_path)
} else if (interactive()) {
  gs4_auth()
} else {
  stop("Variabel GOOGLE_JSON belum terbaca di Posit Connect Cloud! Cek Settings > Environment lalu klik Save dan Republish.")
}

cols_akad   <- c("no_akad", "nama", "unit", "produk", "up", "pajak_persen", "limit_akad")
cols_barang <- c(
  "id_barang", "no_akad", "bj", "kadar_awal", "persen_awal", "berat_kotor", "berat_bersih_awal",
  "kadar_pembeli", "persen_pembeli", "berat_bersih_pembeli", "status_taksir_pembeli",
  "hdle_terakhir", "harga_uda", "nilai_tambahan_uda", "total_uda_final",
  "golongan_periode", "status_lelang", "jenis_laku",
  "harga_terjual", "riwayat_periode", "jumlah_ikut_lelang"
)
cols_kontak <- c("id_kontak", "no_sbg", "nama", "no_hp_1", "no_hp_2", "kategori", "status_kontak", "tgl_input")

empty_akad_df <- function() {
  data.frame(
    no_akad = character(), nama = character(), unit = character(), produk = character(),
    up = numeric(), pajak_persen = numeric(), limit_akad = numeric(),
    stringsAsFactors = FALSE
  )
}

empty_barang_df <- function() {
  data.frame(
    id_barang = character(), no_akad = character(), bj = character(),
    kadar_awal = integer(), persen_awal = numeric(), berat_kotor = numeric(), berat_bersih_awal = numeric(),
    kadar_pembeli = integer(), persen_pembeli = numeric(), berat_bersih_pembeli = numeric(),
    status_taksir_pembeli = character(), hdle_terakhir = numeric(), harga_uda = numeric(),
    nilai_tambahan_uda = numeric(), total_uda_final = numeric(),
    golongan_periode = character(), status_lelang = character(), jenis_laku = character(),
    harga_terjual = numeric(), riwayat_periode = character(), jumlah_ikut_lelang = integer(),
    stringsAsFactors = FALSE
  )
}

empty_kontak_df <- function() {
  data.frame(
    id_kontak = character(), no_sbg = character(), nama = character(),
    no_hp_1 = character(), no_hp_2 = character(), kategori = character(),
    status_kontak = character(), tgl_input = character(),
    stringsAsFactors = FALSE
  )
}

normalize_akad <- function(df) {
  if (is.null(df) || nrow(df) == 0) return(empty_akad_df())
  df %>%
    mutate(
      no_akad = trimws(as.character(no_akad)),
      nama = as.character(nama),
      unit = as.character(unit),
      produk = as.character(produk),
      across(c(up, pajak_persen, limit_akad), ~suppressWarnings(as.numeric(.)))
    ) %>%
    filter(!is.na(no_akad), nzchar(no_akad)) %>%
    distinct(no_akad, .keep_all = TRUE)
}

normalize_barang <- function(df) {
  if (is.null(df) || nrow(df) == 0) return(empty_barang_df())
  if (!"nilai_tambahan_uda" %in% names(df)) df$nilai_tambahan_uda <- 0
  if (!"total_uda_final" %in% names(df)) df$total_uda_final <- NA_real_
  df %>%
    mutate(
      across(c(id_barang, no_akad, bj, status_taksir_pembeli, golongan_periode,
               status_lelang, jenis_laku, riwayat_periode), ~trimws(as.character(.))),
      across(c(kadar_awal, kadar_pembeli, jumlah_ikut_lelang), ~suppressWarnings(as.integer(.))),
      across(c(persen_awal, berat_kotor, berat_bersih_awal, persen_pembeli,
               berat_bersih_pembeli, hdle_terakhir, harga_uda, nilai_tambahan_uda,
               total_uda_final, harga_terjual), ~suppressWarnings(as.numeric(.))),
      harga_uda = ifelse(is.na(harga_uda), 0, harga_uda),
      nilai_tambahan_uda = ifelse(is.na(nilai_tambahan_uda), 0, nilai_tambahan_uda),
      total_uda_final = ifelse(is.na(total_uda_final), harga_uda + nilai_tambahan_uda, total_uda_final),
      jumlah_ikut_lelang = ifelse(is.na(jumlah_ikut_lelang), 1L, jumlah_ikut_lelang),
      riwayat_periode = ifelse(is.na(riwayat_periode) | riwayat_periode == "", golongan_periode, riwayat_periode)
    ) %>%
    filter(!is.na(id_barang), nzchar(id_barang)) %>%
    distinct(id_barang, .keep_all = TRUE)
}

safe_sheet_write <- function(data, sheet, max_try = 2) {
  req(nzchar(SHEET_URL))
  last_err <- ""
  for (k in seq_len(max_try)) {
    res <- tryCatch({
      sheet_write(data, ss = SHEET_URL, sheet = sheet)
      list(ok = TRUE)
    }, error = function(e) list(ok = FALSE, err = conditionMessage(e)))
    if (isTRUE(res$ok)) return(TRUE)
    last_err <- res$err
    Sys.sleep(0.5 * k)
  }
  message(sprintf("[GSHEET %s FAIL]: %s", sheet, last_err))
  FALSE
}

init_gsheet <- function() {
  if (!nzchar(SHEET_URL)) return(invisible(FALSE))
  existing_sheets <- tryCatch(sheet_names(SHEET_URL), error = function(e) character(0))
  if (length(existing_sheets) == 0) return(invisible(FALSE))
  semua_tab <- c(
    "MASTER_AKAD", "MASTER_BARANG",
    "1_Pra_Lelang", "2_Lelang_Hari_H", "3_Rekap_Periode",
    "4_Rekap_Produk", "5_Bank_Barang_Sisa", "6_Kredit_Tombokan",
    "7_Kontak_Nasabah"
  )
  for (nm in semua_tab) {
    if (!nm %in% existing_sheets) {
      if (nm == "MASTER_AKAD") {
        safe_sheet_write(empty_akad_df(), nm)
      } else if (nm == "MASTER_BARANG") {
        safe_sheet_write(empty_barang_df(), nm)
      } else if (nm == "7_Kontak_Nasabah") {
        safe_sheet_write(empty_kontak_df(), nm)
      } else {
        safe_sheet_write(data.frame(Info = "Belum ada data"), nm)
      }
    }
  }
  invisible(TRUE)
}

load_from_gsheet <- function() {
  init_gsheet()
  akad <- tryCatch({
    df <- read_sheet(SHEET_URL, sheet = "MASTER_AKAD", col_types = "ccccddd")
    normalize_akad(as.data.frame(df, stringsAsFactors = FALSE))
  }, error = function(e) empty_akad_df())
  
  barang <- tryCatch({
    df <- read_sheet(SHEET_URL, sheet = "MASTER_BARANG")
    normalize_barang(as.data.frame(df, stringsAsFactors = FALSE))
  }, error = function(e) empty_barang_df())
  
  kontak <- tryCatch({
    df <- read_sheet(SHEET_URL, sheet = "7_Kontak_Nasabah", col_types = "cccccccc")
    if (nrow(df) == 0 || !"id_kontak" %in% names(df)) {
      empty_kontak_df()
    } else {
      df <- as.data.frame(df, stringsAsFactors = FALSE)
      if (!"no_hp_1" %in% names(df) && "no_hp" %in% names(df)) df$no_hp_1 <- df$no_hp
      if (!"no_hp_2" %in% names(df)) df$no_hp_2 <- ""
      df[, cols_kontak, drop = FALSE] %>% distinct(id_kontak, .keep_all = TRUE)
    }
  }, error = function(e) empty_kontak_df())
  
  list(akad = akad, barang = barang, kontak = kontak)
}

sync_akad_to_gsheet <- function(df_akad) {
  akd <- normalize_akad(df_akad)
  out <- if (nrow(akd) == 0) empty_akad_df() else akd[, cols_akad, drop = FALSE]
  safe_sheet_write(out, "MASTER_AKAD")
}

sync_barang_to_gsheet <- function(df_barang) {
  brg <- normalize_barang(df_barang)
  out <- if (nrow(brg) == 0) empty_barang_df() else brg[, cols_barang, drop = FALSE]
  safe_sheet_write(out, "MASTER_BARANG")
}

sync_kontak_to_gsheet <- function(df_kontak) {
  out <- if (nrow(df_kontak) == 0) empty_kontak_df() else df_kontak[, cols_kontak, drop = FALSE]
  safe_sheet_write(out, "7_Kontak_Nasabah")
}

filter_periode_barang <- function(df, bulan_val, tahun_val, cutoff_val) {
  if (nrow(df) == 0) return(df)
  if (identical(bulan_val, "SEMUA BULAN") || identical(cutoff_val, "SEMUA PERIODE")) {
    if (identical(bulan_val, "SEMUA BULAN") && identical(cutoff_val, "SEMUA PERIODE")) {
      return(df)
    }
    if (identical(bulan_val, "SEMUA BULAN")) {
      return(df %>% filter(grepl(paste0(" - ", cutoff_val, "$"), golongan_periode)))
    }
    if (identical(cutoff_val, "SEMUA PERIODE")) {
      return(df %>% filter(grepl(paste0("^", bulan_val, " ", tahun_val, " - "), golongan_periode)))
    }
  }
  label <- paste0(bulan_val, " ", tahun_val, " - ", cutoff_val)
  df %>% filter(golongan_periode == label)
}

sync_laporan_tabs_to_gsheet <- function(df_akad, df_barang, periode_aktif) {
  akd <- normalize_akad(df_akad)
  brg <- normalize_barang(df_barang)
  gab <- brg %>% left_join(akd, by = "no_akad") %>% distinct(id_barang, .keep_all = TRUE)
  
  t1 <- gab %>%
    filter(golongan_periode == periode_aktif, status_lelang != "LAKU") %>%
    select(no_akad, nama, unit, produk, bj, kadar_awal, persen_awal, berat_kotor, berat_bersih_awal,
           up, pajak_persen, limit_akad, harga_uda, nilai_tambahan_uda, total_uda_final, status_lelang)
  ok1 <- safe_sheet_write(if (nrow(t1) == 0) data.frame(Info = "Tidak ada barang pra-lelang aktif") else t1, "1_Pra_Lelang")
  Sys.sleep(0.25)
  
  t2 <- gab %>%
    filter(golongan_periode == periode_aktif) %>%
    select(no_akad, nama, unit, produk, bj, kadar_awal, berat_bersih_awal,
           kadar_pembeli, persen_pembeli, berat_bersih_pembeli, status_taksir_pembeli,
           up, limit_akad, harga_uda, nilai_tambahan_uda, total_uda_final, status_lelang, jenis_laku, harga_terjual)
  ok2 <- safe_sheet_write(if (nrow(t2) == 0) data.frame(Info = "Belum ada data Hari-H") else t2, "2_Lelang_Hari_H")
  Sys.sleep(0.25)
  
  if (nrow(t2) > 0) {
    terbayar_global <- brg %>%
      filter(status_lelang == "LAKU") %>%
      group_by(no_akad) %>%
      summarise(total_laku_akad = sum(harga_terjual, na.rm = TRUE), .groups = "drop")
    
    t3 <- gab %>%
      filter(golongan_periode == periode_aktif) %>%
      group_by(no_akad, nama, unit, produk, up, pajak_persen, limit_akad) %>%
      summarise(
        rincian_barang   = paste0(bj, " [", status_lelang, "]", collapse = " + "),
        laku_periode_ini = sum(harga_terjual, na.rm = TRUE),
        item_belum_laku  = sum(status_lelang != "LAKU"),
        .groups = "drop"
      ) %>%
      left_join(terbayar_global, by = "no_akad") %>%
      mutate(
        total_laku_akad = ifelse(is.na(total_laku_akad), 0, total_laku_akad),
        surplus         = ifelse(item_belum_laku == 0 & total_laku_akad > limit_akad, total_laku_akad - limit_akad, 0),
        tombokan        = ifelse(item_belum_laku == 0 & total_laku_akad < limit_akad, limit_akad - total_laku_akad, 0)
      )
  } else {
    t3 <- data.frame(Info = "Belum ada rekap periode ini")
  }
  ok3 <- safe_sheet_write(t3, "3_Rekap_Periode")
  Sys.sleep(0.25)
  
  if (nrow(gab) > 0) {
    t4 <- gab %>%
      group_by(produk) %>%
      summarise(
        jml_akad           = n_distinct(no_akad),
        total_item         = n(),
        item_laku          = sum(status_lelang == "LAKU"),
        item_pajang_belum  = sum(status_lelang %in% c("PAJANG", "BELUM LELANG")),
        item_sisa          = sum(status_lelang == "SISA"),
        total_berat_bersih = sum(berat_bersih_pembeli, na.rm = TRUE),
        total_harga_uda    = sum(harga_uda, na.rm = TRUE),
        total_tambahan_uda = sum(nilai_tambahan_uda, na.rm = TRUE),
        total_uda_final    = sum(total_uda_final, na.rm = TRUE),
        total_terjual      = sum(harga_terjual, na.rm = TRUE),
        .groups = "drop"
      )
  } else {
    t4 <- data.frame(Info = "Belum ada data produk")
  }
  ok4 <- safe_sheet_write(t4, "4_Rekap_Produk")
  Sys.sleep(0.25)
  
  if (nrow(gab) > 0 && any(gab$status_lelang == "SISA")) {
    terbayar <- brg %>%
      filter(status_lelang == "LAKU") %>%
      group_by(no_akad) %>%
      summarise(sudah_masuk = sum(harga_terjual, na.rm = TRUE), .groups = "drop")
    
    t5 <- gab %>%
      filter(status_lelang == "SISA") %>%
      left_join(terbayar, by = "no_akad") %>%
      mutate(
        sudah_masuk     = ifelse(is.na(sudah_masuk), 0, sudah_masuk),
        sisa_limit_akad = pmax(0, limit_akad - sudah_masuk)
      ) %>%
      select(no_akad, nama, golongan_periode, unit, produk, bj,
             persen_pembeli, berat_bersih_pembeli, harga_uda, nilai_tambahan_uda, total_uda_final,
             limit_akad, sisa_limit_akad, jumlah_ikut_lelang)
  } else {
    t5 <- data.frame(Info = "Tidak ada barang SISA")
  }
  ok5 <- safe_sheet_write(t5, "5_Bank_Barang_Sisa")
  Sys.sleep(0.25)
  
  if (nrow(gab) > 0) {
    t6 <- gab %>%
      group_by(no_akad, nama, unit, produk, up, pajak_persen, limit_akad) %>%
      summarise(
        periode_tercatat = paste(unique(golongan_periode), collapse = ", "),
        rincian_barang   = paste0(bj, " (", berat_bersih_pembeli, "gr) [", status_lelang, "]", collapse = " + "),
        total_harga_uda  = sum(total_uda_final, na.rm = TRUE),
        total_terjual    = sum(harga_terjual, na.rm = TRUE),
        item_belum_laku  = sum(status_lelang != "LAKU"),
        .groups = "drop"
      ) %>%
      mutate(
        status_tombokan = case_when(
          item_belum_laku == 0 & total_terjual < limit_akad   ~ "TOMBOKAN AKTUAL",
          item_belum_laku > 0  & total_harga_uda < limit_akad ~ "POTENSI TOMBOKAN",
          TRUE ~ "AMAN / SURPLUS"
        ),
        nilai_tombokan_aktual = ifelse(status_tombokan == "TOMBOKAN AKTUAL", limit_akad - total_terjual, 0),
        potensi_selisih_minus = ifelse(status_tombokan == "POTENSI TOMBOKAN", limit_akad - total_harga_uda, 0)
      ) %>%
      filter(status_tombokan != "AMAN / SURPLUS")
    if (nrow(t6) == 0) t6 <- data.frame(Info = "Tidak ada kredit tombokan")
  } else {
    t6 <- data.frame(Info = "Belum ada data tombokan")
  }
  ok6 <- safe_sheet_write(t6, "6_Kredit_Tombokan")
  
  all(ok1, ok2, ok3, ok4, ok5, ok6)
}

normalisasi_hp <- function(hp) {
  hp_clean <- gsub("[^0-9]", "", as.character(hp))
  ifelse(
    hp_clean == "" | is.na(hp_clean) | nchar(hp_clean) < 9, "",
    ifelse(grepl("^0", hp_clean), sub("^0", "62", hp_clean),
           ifelse(grepl("^8", hp_clean), paste0("62", hp_clean), hp_clean))
  )
}

ekstrak_dua_hp <- function(teks_blok, no_sbg_exclude = "") {
  teks_bersih <- gsub(no_sbg_exclude, " ", teks_blok, fixed = TRUE)
  kandidat <- str_extract_all(teks_bersih, "(?:\\+?62|0)?8[1-9][0-9\\s\\-]{7,13}")[[1]]
  hp_norm  <- unique(normalisasi_hp(kandidat))
  hp_norm  <- hp_norm[hp_norm != "" & nchar(hp_norm) >= 10 & nchar(hp_norm) <= 15]
  hp1 <- if (length(hp_norm) >= 1) hp_norm[1] else ""
  hp2 <- if (length(hp_norm) >= 2) hp_norm[2] else ""
  c(hp1, hp2)
}

master_kadar <- c(
  "8" = 33.3, "10" = 40.0, "14" = 60.0, "16" = 68.0, "17" = 72.0,
  "18" = 73.0, "20" = 83.0, "21" = 86.0, "22" = 90.0, "23" = 93.0, "24" = 100.0
)

daftar_produk <- c(
  "KCA", "FLEKSI", "KRASIDA", "TABUNGAN EMAS",
  "LM - ANTAM", "LM - G24", "LM - UBS", "LM - HARTADINATA", "LM - LAINNYA"
)

daftar_unit <- c("CABANG", "MENCOS", "MENPUL", "SAHARJO", "BRIGUN")

daftar_bulan <- c("SEMUA BULAN", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
                  "Juli", "Agustus", "September", "Oktober", "November", "Desember")

format_rp <- function(x) {
  ifelse(is.na(x), "Rp 0", paste0("Rp ", formatC(round(x, 0), format = "f", digits = 0, big.mark = ".", decimal.mark = ",")))
}

empty_plot_msg <- function(teks) {
  ggplot() +
    annotate("text", x = 0.5, y = 0.5, label = teks, size = 4.2, color = "#64748b") +
    xlim(0, 1) + ylim(0, 1) +
    theme_void()
}

opsi_dt_lebar <- list(
  pageLength   = 15,
  scrollX      = TRUE,
  autoWidth    = FALSE,
  fixedColumns = list(leftColumns = 2)
)

opsi_dt_biasa <- list(
  pageLength = 15,
  scrollX    = TRUE,
  autoWidth  = FALSE
)

template_wa_default <- list(
  "JATUH TEMPO"   = "Yth. Bapak/Ibu {NAMA}, kami dari PT Pegadaian Cabang Pasar Rumput menginformasikan bahwa kredit gadai Anda dengan No. SBG {SBG} telah memasuki masa jatuh tempo. Mohon segera melakukan pelunasan, perpanjangan, atau cicilan melalui outlet Pegadaian terdekat atau aplikasi Tring!/Pegadaian Digital agar barang jaminan Anda tetap aman. Terima kasih.\n\nAbaikan pesan ini apabila Anda sudah melakukan pembayaran.",
  "AKAN DILELANG" = "Yth. Bapak/Ibu {NAMA}, kami dari PT Pegadaian Cabang Pasar Rumput menginformasikan bahwa barang jaminan kredit gadai Anda dengan No. SBG {SBG} telah masuk dalam daftar persiapan lelang. Mohon segera melakukan pelunasan atau penyelesaian kewajiban melalui outlet Pegadaian terdekat atau aplikasi Tring!/Pegadaian Digital sebelum jadwal pelaksanaan lelang berlangsung. Terima kasih.\n\nAbaikan pesan ini apabila Anda sudah melakukan pembayaran."
)

# ==============================================================================
# 2. ANTARMUKA PENGGUNA (UI - 7 TAB + TEMA MODERN + PIN AKSES)
# ==============================================================================
ui <- page_navbar(
  title = div(
    class = "d-flex align-items-center gap-2",
    span(class = "brand-dot"),
    span("Manajemen Lelang & Bazar", class = "fw-semibold"),
    span("Pegadaian Pasar Rumput", class = "badge rounded-pill bg-warning text-dark ms-1", style = "font-size: 0.72rem;")
  ),
  theme = bs_theme(
    version = 5,
    bootswatch = "flatly",
    primary = "#006633",
    secondary = "#495057",
    success = "#198754",
    warning = "#c59b27",
    danger = "#c92a2a",
    base_font = font_google("Plus Jakarta Sans"),
    heading_font = font_google("Plus Jakarta Sans")
  ),
  fillable = FALSE,
  
  tags$head(
    tags$style(HTML("
      body { background-color: #f4f7f5; color: #1f2937; }
      .navbar {
        background: linear-gradient(90deg, #004d26 0%, #006633 65%, #0a7a42 100%) !important;
        box-shadow: 0 2px 10px rgba(0, 77, 38, 0.16);
      }
      .brand-dot {
        width: 10px; height: 10px; border-radius: 50%;
        background-color: #f5c542; display: inline-block;
        box-shadow: 0 0 0 3px rgba(245, 197, 66, 0.25);
      }
      .control-strip {
        position: sticky; top: 0; z-index: 1020;
        background: rgba(255, 255, 255, 0.96);
        backdrop-filter: blur(8px);
        border-bottom: 1px solid #dce5e0;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
      }
      .control-strip .form-label {
        font-size: 0.74rem; font-weight: 600; text-transform: uppercase;
        letter-spacing: 0.03em; color: #4b5563; margin-bottom: 0.25rem;
      }
      .card {
        border: 1px solid #e2e8e4 !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.04) !important;
        background: #ffffff;
      }
      .card-header {
        background: linear-gradient(180deg, #fafcfb 0%, #f3f7f5 100%) !important;
        border-bottom: 1px solid #e3eae6 !important;
        border-radius: 14px 14px 0 0 !important;
        padding: 0.85rem 1.15rem !important;
      }
      .bslib-sidebar-layout > .sidebar {
        background-color: #f9fbfa !important;
        border-right: 1px solid #e2e8e4 !important;
      }
      .bslib-value-box {
        border-radius: 12px !important;
        border: none !important;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06) !important;
      }
      .btn { border-radius: 8px !important; font-weight: 500; }
      .form-control, .form-select { border-radius: 8px !important; border-color: #cbd5d0; }
      .dataTables_wrapper { width: 100% !important; overflow-x: auto; margin-bottom: 12px; }
      table.dataTable { width: 100% !important; white-space: nowrap; font-size: 0.88rem; }
      table.dataTable thead th {
        background-color: #edf4f0 !important; color: #0f3d24 !important;
        font-weight: 600; border-bottom: 2px solid #006633 !important;
      }
    ")),
    tags$script(HTML("
      $(document).on('shiny:connected', function() {
        Shiny.setInputValue('cek_init_pin', true);
      });
    "))
  ),
  
  header = div(
    class = "control-strip py-2 px-4 mb-3",
    fluidRow(
      class = "g-2 align-items-end",
      column(2, numericInput("hdle_global", "HDLE Hari Ini", value = 2280000, step = 5000)),
      column(2, numericInput("pajak_global", "Pajak Lelang (%)", value = 2.0, min = 0, max = 20, step = 0.1)),
      column(2, div(style = "margin-bottom: 1rem;",
                    actionButton("btn_terapkan_pajak", "Update Pajak Akad", class = "btn-outline-dark w-100 btn-sm py-2"))),
      column(2, selectInput("bulan_aktif", "Bulan Cut-Off", choices = daftar_bulan, selected = "April")),
      column(2, numericInput("tahun_aktif", "Tahun", value = 2026, min = 2024, max = 2030)),
      column(2, selectInput("cutoff_aktif", "Golongan Cut-Off", choices = c("SEMUA PERIODE", "Periode 1", "Periode 2"), selected = "Periode 1"))
    )
  ),
  
  nav_panel(
    title = "1. Input Pra-Lelang",
    layout_sidebar(
      sidebar = sidebar(
        width = 410,
        open = TRUE,
        title = "Panel Input & Import",
        accordion(
          open = "Input Akad & Multi-Barang",
          
          accordion_panel(
            "Input Akad & Multi-Barang",
            textInput("in_akad", "No. Akad:", placeholder = "Contoh: 125 atau 128/Fleksi"),
            textInput("in_nama", "Nama Nasabah:", placeholder = "Nama sesuai SBG"),
            fluidRow(
              column(6, selectInput("in_unit", "Unit Kerja:", choices = daftar_unit)),
              column(6, selectInput("in_produk", "Jenis Produk:", choices = daftar_produk))
            ),
            fluidRow(
              column(4, numericInput("in_up", "UP (Rp):", value = 0, min = 0, step = 50000)),
              column(4, numericInput("in_pajak", "Pajak (%):", value = 2.0, min = 0, step = 0.1)),
              column(4, numericInput("in_limit", "Limit Akad:", value = 0, min = 0))
            ),
            div(class = "alert alert-success py-2 px-3 small mb-2",
                "1 Akad Multi-Barang: Simpan barang ke-1, lalu ubah Jenis Barang/Berat & klik Simpan lagi dengan No. Akad yang sama."),
            hr(),
            h6(class = "fw-semibold text-success", "Taksiran Awal Barang:"),
            fluidRow(
              column(6, textInput("in_bj", "Jenis Barang (BJ):", placeholder = "CINCIN / KL / LM")),
              column(6, selectInput("in_kadar", "Kadar Awal (Karat):", choices = names(master_kadar), selected = "16"))
            ),
            fluidRow(
              column(4, numericInput("in_persen", "Kadar (%):", value = 68, step = 0.1)),
              column(4, numericInput("in_kotor", "Kotor (gr):", value = 0, step = 0.01)),
              column(4, numericInput("in_bersih", "Bersih (gr):", value = 0, step = 0.01))
            ),
            numericInput("in_tambahan_uda", "Total Harga UDA Tambahan (Berlian, dll. - Rp):", value = 0, min = 0, step = 10000),
            selectInput("in_status_awal", "Status Awal:", choices = c("BELUM LELANG", "PAJANG"), selected = "PAJANG"),
            actionButton("btn_simpan_barang", "Simpan Barang ke Periode Aktif", class = "btn-primary w-100 mt-2")
          ),
          
          accordion_panel(
            "Import Nomor Kredit & UP (PDF)",
            fileInput("file_pdf", "Pilih File .pdf", accept = ".pdf"),
            selectInput("pdf_unit_default", "Unit Default Data PDF:", choices = daftar_unit),
            checkboxInput("ambil_4_digit", "Gunakan 4 digit terakhir sebagai No. Akad", value = TRUE),
            selectInput("urutan_nominal_pdf", "Posisi Kolom UP di PDF:",
                        choices = c("Nominal ke-1 setelah No. Kredit" = 1,
                                    "Nominal ke-2 setelah No. Kredit" = 2)),
            actionButton("btn_preview_pdf", "Baca & Cek Data PDF", class = "btn-outline-primary w-100 mb-2"),
            actionButton("btn_simpan_pdf", "Simpan UP PDF ke Database", class = "btn-primary w-100")
          ),
          
          accordion_panel(
            "Import Rekap Lama (Excel)",
            fileInput("file_excel", "Pilih File .xlsx", accept = c(".xlsx", ".xls")),
            uiOutput("ui_pilih_sheet"),
            fluidRow(
              column(6, selectInput("import_unit_default", "Unit Default Sheet:", choices = daftar_unit)),
              column(6, selectInput("import_produk_default", "Produk Default Sheet:", choices = daftar_produk))
            ),
            actionButton("btn_import_excel", "Import Sheet ke Periode Aktif", class = "btn-outline-secondary w-100")
          )
        )
      ),
      
      card(
        full_screen = TRUE,
        card_header(
          div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
              strong(textOutput("judul_tab1")),
              div(class = "d-flex flex-wrap gap-1",
                  actionButton("btn_pilih_semua_tab1", "Pilih Semua", class = "btn-outline-dark btn-sm"),
                  actionButton("btn_batal_pilih_tab1", "Batal Pilih", class = "btn-outline-secondary btn-sm"),
                  actionButton("btn_siap_pajang_tab1", "Set -> PAJANG", class = "btn-success btn-sm"),
                  actionButton("btn_hapus_baris_tab1", "Hapus Baris", class = "btn-danger btn-sm"),
                  actionButton("btn_sync_laporan", "Sync Laporan ke Sheets", class = "btn-outline-primary btn-sm"),
                  downloadButton("dl_tab1", "Download (.xlsx)", class = "btn-outline-success btn-sm")
              )
          )
        ),
        navset_card_tab(
          nav_panel("Daftar Barang Pra-Lelang", DTOutput("tbl_pra_lelang_barang")),
          nav_panel("Ringkasan per Akad (Multi-Barang & Risiko)", DTOutput("tbl_pra_lelang_akad"))
        )
      )
    )
  ),
  
  nav_panel(
    title = "2. Lelang Hari-H / Bazar",
    card(
      full_screen = TRUE,
      card_header(
        div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
            strong(textOutput("judul_tab2")),
            div(class = "d-flex flex-wrap gap-1",
                actionButton("btn_pilih_semua_hh", "Pilih Semua", class = "btn-outline-dark btn-sm"),
                actionButton("btn_batal_pilih_hh", "Batal Pilih", class = "btn-outline-secondary btn-sm"),
                actionButton("btn_modal_taksir_pembeli", "Edit Taksiran & UDA", class = "btn-warning btn-sm"),
                actionButton("btn_modal_tarik_sisa", "+ Tarik Sisa", class = "btn-info btn-sm"),
                actionButton("btn_modal_tambah_hari_h", "+ Susulan", class = "btn-outline-primary btn-sm"),
                actionButton("btn_modal_laku", "Tandai LAKU", class = "btn-success btn-sm"),
                actionButton("btn_tandai_sisa", "Tandai SISA", class = "btn-outline-danger btn-sm"),
                actionButton("btn_reset_status", "Reset Status", class = "btn-secondary btn-sm"),
                actionButton("btn_hapus_baris_hh", "Hapus Baris", class = "btn-danger btn-sm"),
                downloadButton("dl_tab2", "Download (.xlsx)", class = "btn-outline-success btn-sm")
            )
        )
      ),
      fluidRow(
        class = "g-2 mb-2",
        column(3, selectInput("filter_unit_hari_h", "Filter Unit:", choices = c("SEMUA", daftar_unit))),
        column(3, selectInput("filter_produk_hari_h", "Filter Produk:", choices = c("SEMUA", daftar_produk))),
        column(3, selectInput("filter_status_hari_h", "Filter Status:", choices = c("SEMUA", "PAJANG", "BELUM LELANG", "LAKU", "SISA"), selected = "SEMUA")),
        column(3, div(class = "alert alert-light border py-2 px-3 mb-0 mt-4 small fw-semibold", textOutput("info_seleksi_hari_h")))
      ),
      p(class = "text-muted small mb-2",
        "Tips: Gunakan 'Pilih Semua' atau Shift/Ctrl untuk aksi massal. ID Sistem menjaga edit, reset, dan hapus tetap presisi."),
      DTOutput("tbl_hari_h")
    )
  ),
  
  nav_panel(
    title = "3. Rekap Per Periode",
    card(
      full_screen = TRUE,
      card_header(
        div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
            div(style = "width: 340px;", selectInput("pilih_periode_rekap", "Pilih Periode Cut-Off:", choices = NULL)),
            downloadButton("dl_tab3", "Download Rekap Periode (.xlsx)", class = "btn-success btn-sm")
        )
      ),
      uiOutput("kpi_rekap_periode"),
      br(),
      navset_card_tab(
        nav_panel("Rekap Keuangan per Akad", DTOutput("tbl_rekap_akad_periode")),
        nav_panel("Rincian Seluruh Barang", DTOutput("tbl_rekap_barang_periode"))
      )
    )
  ),
  
  nav_panel(
    title = "4. Rekap Per Produk",
    card(
      full_screen = TRUE,
      card_header(
        div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
            fluidRow(
              class = "g-2",
              column(6, selectInput("pilih_produk_rekap", "Kategori Produk:",
                                    choices = c("SEMUA PRODUK", "SEMUA LM (GABUNGAN)", daftar_produk))),
              column(6, selectInput("pilih_periode_produk", "Filter Periode:", choices = c("SEMUA PERIODE")))
            ),
            downloadButton("dl_tab4", "Download Rekap Produk (.xlsx)", class = "btn-success btn-sm")
        )
      ),
      uiOutput("kpi_rekap_produk"),
      br(),
      fluidRow(
        class = "g-3",
        column(6, card(card_header(strong("1. Komposisi Status Barang per Produk")), plotOutput("plot_status_produk", height = "340px"))),
        column(6, card(card_header(strong("2. Realisasi Terjual vs Total UDA Final (%)")), plotOutput("plot_rasio_uda_produk", height = "340px")))
      ),
      br(),
      navset_card_tab(
        nav_panel("Ringkasan Semua Produk", DTOutput("tbl_summary_all_produk")),
        nav_panel("Detail Barang Terpilih", DTOutput("tbl_detail_produk"))
      )
    )
  ),
  
  nav_panel(
    title = "5. Bank Barang Sisa",
    card(
      full_screen = TRUE,
      card_header(
        div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
            strong("Stok Barang Berstatus SISA (Lintas Periode)"),
            div(class = "d-flex flex-wrap gap-1",
                actionButton("btn_pilih_semua_sisa", "Pilih Semua", class = "btn-outline-dark btn-sm"),
                actionButton("btn_pindah_sisa_ke_aktif", "Pindahkan ke Periode Aktif", class = "btn-primary btn-sm"),
                downloadButton("dl_tab5", "Download (.xlsx)", class = "btn-success btn-sm")
            )
        )
      ),
      DTOutput("tbl_bank_sisa")
    )
  ),
  
  nav_panel(
    title = "6. Kredit Tombokan",
    card(
      full_screen = TRUE,
      card_header(
        div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
            strong("Monitoring Kredit Tombokan Aktual & Potensi"),
            downloadButton("dl_tab6", "Download Laporan (.xlsx)", class = "btn-danger btn-sm")
        )
      ),
      fluidRow(
        class = "g-2 mb-2",
        column(4, selectInput("filter_periode_tombokan", "Filter Periode:", choices = c("SEMUA PERIODE"))),
        column(4, selectInput("filter_unit_tombokan", "Filter Unit:", choices = c("SEMUA", daftar_unit))),
        column(4, selectInput("filter_jenis_tombokan", "Kategori Tombokan:",
                              choices = c("SEMUA (AKTUAL + POTENSI)", "TOMBOKAN AKTUAL (SUDAH LAKU < LIMIT)", "POTENSI TOMBOKAN (HARGA UDA < LIMIT)")))
      ),
      uiOutput("kpi_tombokan"),
      br(),
      DTOutput("tbl_kredit_tombokan")
    )
  ),
  
  nav_panel(
    title = "7. Kontak Nasabah",
    layout_sidebar(
      sidebar = sidebar(
        width = 410,
        open = TRUE,
        title = "Import & Template WA",
        accordion(
          open = "Import PDF Laporan (Jatuh Tempo / Lelang)",
          
          accordion_panel(
            "Import PDF Laporan (Jatuh Tempo / Lelang)",
            selectInput("kt_kategori_pdf", "Kategori Nasabah di PDF:",
                        choices = c("JATUH TEMPO", "AKAN DILELANG")),
            fileInput("file_pdf_kontak", "Pilih File PDF Laporan:", accept = ".pdf"),
            actionButton("btn_import_pdf_kontak", "Ekstrak & Simpan dari PDF", class = "btn-primary w-100 mb-2"),
            hr(),
            actionButton("btn_tarik_pralelang_kontak", "Tarik Daftar Akad dari Tab 1", class = "btn-outline-success w-100")
          ),
          
          accordion_panel(
            "Input / Update Manual Nomor HP Nasabah",
            textInput("kt_sbg", "No. SBG / No. Akad:", placeholder = "Contoh: 1291026010051665 atau 125"),
            textInput("kt_nama", "Nama Nasabah:", placeholder = "Nama lengkap nasabah"),
            fluidRow(
              column(6, textInput("kt_hp_1", "No. HP 1 (Utama):", placeholder = "0812... / 812...")),
              column(6, textInput("kt_hp_2", "No. HP 2 (Cadangan):", placeholder = "Opsional"))
            ),
            selectInput("kt_kategori_manual", "Kategori Pesan:", choices = c("JATUH TEMPO", "AKAN DILELANG")),
            actionButton("btn_simpan_kontak_manual", "Simpan / Update Kontak", class = "btn-success w-100")
          ),
          
          accordion_panel(
            "Edit Template Pesan WhatsApp",
            selectInput("kt_pilih_template", "Lihat/Edit Template Kategori:", choices = c("JATUH TEMPO", "AKAN DILELANG")),
            textAreaInput("kt_teks_template", "Isi Pesan (Gunakan {NAMA} dan {SBG}):",
                          value = template_wa_default[["JATUH TEMPO"]], rows = 7),
            helpText("Variabel {NAMA} dan {SBG} otomatis diganti saat tombol WA 1 atau WA 2 diklik.")
          )
        )
      ),
      
      card(
        full_screen = TRUE,
        card_header(
          div(class = "d-flex justify-content-between align-items-center flex-wrap gap-2",
              strong("Daftar Kontak Nasabah"),
              div(class = "d-flex flex-wrap gap-1",
                  actionButton("btn_pilih_semua_kt", "Pilih Semua", class = "btn-outline-dark btn-sm"),
                  actionButton("btn_tandai_sudah_wa", "Sudah Dihubungi", class = "btn-success btn-sm"),
                  actionButton("btn_hapus_kontak", "Hapus Terpilih", class = "btn-danger btn-sm"),
                  downloadButton("dl_tab7", "Download (.xlsx)", class = "btn-outline-success btn-sm")
              )
          )
        ),
        fluidRow(
          class = "g-2 mb-2",
          column(4, selectInput("filter_kt_kategori", "Filter Kategori:", choices = c("SEMUA", "JATUH TEMPO", "AKAN DILELANG"))),
          column(4, selectInput("filter_kt_status", "Filter Status Kontak:", choices = c("SEMUA", "BELUM DIHUBUNGI", "SUDAH DIHUBUNGI"))),
          column(4, div(class = "alert alert-light border py-2 px-3 mb-0 mt-4 small fw-semibold", textOutput("info_total_kontak")))
        ),
        DTOutput("tbl_kontak_nasabah")
      )
    )
  )
)

# ==============================================================================
# 3. LOGIKA SERVER
# ==============================================================================
server <- function(input, output, session) {
  
  PIN_RAHASIA <- "12974"
  sudah_login <- reactiveVal(FALSE)
  
  observeEvent(input$cek_init_pin, {
    if (!sudah_login()) {
      showModal(modalDialog(
        title = "Akses Terbatas - Sistem Lelang Cabang Pasar Rumput",
        passwordInput("input_pin_masuk", "Masukkan PIN Akses (Khusus Petugas Terdaftar):"),
        footer = actionButton("btn_masuk_pin", "Buka Dashboard", class = "btn-success w-100"),
        easyClose = FALSE
      ))
    }
  })
  
  observeEvent(input$btn_masuk_pin, {
    if (!is.null(input$input_pin_masuk) && input$input_pin_masuk == PIN_RAHASIA) {
      sudah_login(TRUE)
      removeModal()
      showNotification("PIN valid. Data master dimuat dari Google Sheets.", type = "message")
    } else {
      showNotification("PIN salah! Akses ditolak.", type = "error")
    }
  })
  
  init_data <- load_from_gsheet()
  db_akad   <- reactiveVal(init_data$akad)
  db_barang <- reactiveVal(init_data$barang)
  db_kontak <- reactiveVal(init_data$kontak)
  
  get_data <- reactive({
    list(
      akad   = normalize_akad(db_akad()),
      barang = normalize_barang(db_barang())
    )
  })
  
  periode_label <- reactive({
    if (identical(input$bulan_aktif, "SEMUA BULAN") && identical(input$cutoff_aktif, "SEMUA PERIODE")) {
      return("SEMUA PERIODE")
    }
    if (identical(input$bulan_aktif, "SEMUA BULAN")) {
      return(paste0("SEMUA BULAN (", input$tahun_aktif, ") - ", input$cutoff_aktif))
    }
    if (identical(input$cutoff_aktif, "SEMUA PERIODE")) {
      return(paste0(input$bulan_aktif, " ", input$tahun_aktif, " - SEMUA PERIODE"))
    }
    paste0(input$bulan_aktif, " ", input$tahun_aktif, " - ", input$cutoff_aktif)
  })
  
  output$judul_tab1 <- renderText({ paste("Data Pra-Lelang:", periode_label()) })
  output$judul_tab2 <- renderText({ paste("Lelang Hari-H / Bazar:", periode_label()) })
  
  simpan_master_ke_gsheet <- function(akd_baru = db_akad(), brg_baru = db_barang(), notify = TRUE) {
    ok1 <- sync_akad_to_gsheet(akd_baru)
    Sys.sleep(0.25)
    ok2 <- sync_barang_to_gsheet(brg_baru)
    if (notify && !(ok1 && ok2)) {
      showNotification("Tersimpan di sesi ini, tapi sync ke Google Sheets gagal sementara.", type = "warning", duration = 8)
    }
    invisible(ok1 && ok2)
  }
  
  observeEvent(input$btn_sync_laporan, {
    ok <- sync_laporan_tabs_to_gsheet(db_akad(), db_barang(), periode_label())
    if (ok) {
      showNotification("6 tab laporan berhasil disinkronkan ke Google Sheets.", type = "message")
    } else {
      showNotification("Sebagian tab laporan gagal disinkronkan. Coba beberapa saat lagi.", type = "warning")
    }
  })
  
  observe({
    d <- get_data()
    daftar_p <- unique(c("SEMUA PERIODE", periode_label(), d$barang$golongan_periode))
    daftar_p <- daftar_p[!is.na(daftar_p) & daftar_p != ""]
    sel_rekap <- if (periode_label() %in% daftar_p) periode_label() else "SEMUA PERIODE"
    updateSelectInput(session, "pilih_periode_rekap", choices = daftar_p, selected = sel_rekap)
    updateSelectInput(session, "pilih_periode_produk", choices = daftar_p, selected = "SEMUA PERIODE")
    updateSelectInput(session, "filter_periode_tombokan", choices = daftar_p, selected = "SEMUA PERIODE")
  })
  
  observeEvent(debounce(reactive(input$hdle_global), 1500), {
    hdle_val <- input$hdle_global
    req(!is.na(hdle_val), hdle_val > 0)
    brg <- normalize_barang(db_barang())
    if (nrow(brg) > 0 && any(brg$status_lelang != "LAKU")) {
      idx_upd <- brg$status_lelang != "LAKU"
      brg$hdle_terakhir[idx_upd]   <- hdle_val
      brg$harga_uda[idx_upd]       <- hdle_val * (brg$persen_pembeli[idx_upd] / 100.0) * brg$berat_bersih_pembeli[idx_upd]
      brg$total_uda_final[idx_upd] <- brg$harga_uda[idx_upd] + brg$nilai_tambahan_uda[idx_upd]
      db_barang(brg)
      sync_barang_to_gsheet(brg)
    }
  }, ignoreInit = TRUE)
  
  observeEvent(input$pajak_global, {
    req(!is.na(input$pajak_global))
    updateNumericInput(session, "in_pajak", value = input$pajak_global)
  })
  
  observeEvent(input$btn_terapkan_pajak, {
    req(!is.na(input$pajak_global))
    akd <- normalize_akad(db_akad())
    if (nrow(akd) > 0) {
      akd$pajak_persen <- input$pajak_global
      akd$limit_akad   <- round(akd$up * (1 + (input$pajak_global / 100.0)), 0)
      db_akad(akd)
      sync_akad_to_gsheet(akd)
    }
    showNotification(paste0("Pajak seluruh akad diperbarui menjadi ", input$pajak_global, "%."), type = "message")
  })
  
  observe({
    up_v  <- ifelse(is.na(input$in_up), 0, input$in_up)
    pjk_v <- ifelse(is.na(input$in_pajak), 2, input$in_pajak)
    updateNumericInput(session, "in_limit", value = round(up_v * (1 + pjk_v / 100), 0))
  })
  
  observeEvent(input$in_kadar, {
    persen_std <- master_kadar[input$in_kadar]
    if (!is.na(persen_std)) updateNumericInput(session, "in_persen", value = as.numeric(persen_std))
  })
  
  simpan_item_ke_db <- function(akad_raw, nama_raw, unit_raw, produk_raw, up_raw, pajak_raw, limit_raw,
                                bj_raw, kadar_raw, persen_raw, kotor_raw, bersih_raw, status_raw,
                                tambahan_uda_raw = 0, periode_target = NULL, auto_sync = TRUE) {
    akad_clean <- trimws(as.character(akad_raw))
    nama_clean <- trimws(as.character(nama_raw))
    bj_clean   <- trimws(as.character(bj_raw))
    
    periode_simpan <- if (is.null(periode_target)) {
      b_use <- if (identical(input$bulan_aktif, "SEMUA BULAN")) "April" else input$bulan_aktif
      c_use <- if (identical(input$cutoff_aktif, "SEMUA PERIODE")) "Periode 1" else input$cutoff_aktif
      paste0(b_use, " ", input$tahun_aktif, " - ", c_use)
    } else {
      as.character(periode_target)
    }
    
    akd <- normalize_akad(db_akad())
    brg <- normalize_barang(db_barang())
    
    idx_akd <- which(akd$no_akad == akad_clean)
    if (length(idx_akd) == 0) {
      baris_akd <- data.frame(
        no_akad = akad_clean, nama = toupper(nama_clean), unit = as.character(unit_raw), produk = as.character(produk_raw),
        up = as.numeric(up_raw), pajak_persen = as.numeric(pajak_raw), limit_akad = as.numeric(limit_raw),
        stringsAsFactors = FALSE
      )
      akd <- bind_rows(akd, baris_akd)
    } else {
      akd$unit[idx_akd[1]] <- as.character(unit_raw)
      if (!is.na(produk_raw) && nzchar(produk_raw) && akd$produk[idx_akd[1]] == "KCA" && produk_raw != "KCA") {
        akd$produk[idx_akd[1]] <- as.character(produk_raw)
      }
      if (!is.na(up_raw) && up_raw > 0) {
        akd$up[idx_akd[1]]           <- as.numeric(up_raw)
        akd$pajak_persen[idx_akd[1]] <- as.numeric(pajak_raw)
        akd$limit_akad[idx_akd[1]]   <- as.numeric(limit_raw)
      }
      if (!is.na(nama_clean) && nzchar(nama_clean) && nama_clean != "-" && akd$nama[idx_akd[1]] == "-") {
        akd$nama[idx_akd[1]] <- toupper(nama_clean)
      }
    }
    
    jml_eksisting  <- sum(brg$no_akad == akad_clean)
    id_brg_baru    <- paste0(akad_clean, "-B", jml_eksisting + 1, "-", format(Sys.time(), "%H%M%S"), sample(100:999, 1))
    harga_uda_calc <- as.numeric(input$hdle_global) * (as.numeric(persen_raw) / 100) * as.numeric(bersih_raw)
    tmb_uda        <- ifelse(is.na(tambahan_uda_raw), 0, as.numeric(tambahan_uda_raw))
    
    baris_brg <- data.frame(
      id_barang = id_brg_baru, no_akad = akad_clean, bj = toupper(bj_clean),
      kadar_awal = as.integer(kadar_raw), persen_awal = as.numeric(persen_raw),
      berat_kotor = as.numeric(kotor_raw), berat_bersih_awal = as.numeric(bersih_raw),
      kadar_pembeli = as.integer(kadar_raw), persen_pembeli = as.numeric(persen_raw),
      berat_bersih_pembeli = as.numeric(bersih_raw), status_taksir_pembeli = "SESUAI AWAL",
      hdle_terakhir = as.numeric(input$hdle_global), harga_uda = harga_uda_calc,
      nilai_tambahan_uda = tmb_uda, total_uda_final = harga_uda_calc + tmb_uda,
      golongan_periode = periode_simpan, status_lelang = as.character(status_raw),
      jenis_laku = "-", harga_terjual = 0,
      riwayat_periode = periode_simpan, jumlah_ikut_lelang = 1L,
      stringsAsFactors = FALSE
    )
    
    brg <- normalize_barang(bind_rows(brg, baris_brg))
    akd <- normalize_akad(akd)
    
    db_akad(akd)
    db_barang(brg)
    if (auto_sync) {
      simpan_master_ke_gsheet(akd, brg, notify = TRUE)
    }
  }
  
  # ----------------------------------------------------------------------------
  # TAB 1: PRA-LELANG (SEMBUNYIKAN ITEM LAKU)
  # ----------------------------------------------------------------------------
  observeEvent(input$btn_simpan_barang, {
    req(nzchar(trimws(input$in_akad)), nzchar(trimws(input$in_bj)), !is.na(input$in_bersih), input$in_bersih > 0)
    ok <- tryCatch({
      simpan_item_ke_db(
        input$in_akad, input$in_nama, input$in_unit, input$in_produk,
        input$in_up, input$in_pajak, input$in_limit,
        input$in_bj, input$in_kadar, input$in_persen, input$in_kotor, input$in_bersih, input$in_status_awal,
        tambahan_uda_raw = input$in_tambahan_uda
      )
      TRUE
    }, error = function(e) {
      showNotification(paste("Gagal menyimpan:", conditionMessage(e)), type = "error", duration = 10)
      FALSE
    })
    if (isTRUE(ok)) {
      showNotification(paste("Barang", input$in_bj, "disimpan ke Akad", input$in_akad), type = "message")
      updateTextInput(session, "in_bj", value = "")
      updateNumericInput(session, "in_kotor", value = 0)
      updateNumericInput(session, "in_bersih", value = 0)
      updateNumericInput(session, "in_tambahan_uda", value = 0)
    }
  })
  
  data_tab1_barang <- reactive({
    d <- get_data()
    d$barang %>%
      filter_periode_barang(input$bulan_aktif, input$tahun_aktif, input$cutoff_aktif) %>%
      filter(status_lelang != "LAKU") %>%
      left_join(d$akad, by = "no_akad") %>%
      distinct(id_barang, .keep_all = TRUE)
  })
  
  output$tbl_pra_lelang_barang <- renderDT({
    df <- data_tab1_barang() %>%
      select(no_akad, nama, unit, produk, bj, kadar_awal, persen_awal, berat_kotor, berat_bersih_awal,
             up, pajak_persen, limit_akad, harga_uda, nilai_tambahan_uda, total_uda_final, status_lelang, id_barang)
    
    datatable(
      df, selection = "multiple", rownames = FALSE,
      extensions = "FixedColumns",
      colnames = c("No Akad", "Nama", "Unit", "Produk", "BJ", "Karat Awal", "% Awal", "Kotor", "Bersih Awal",
                   "UP", "Pajak %", "Limit", "Harga UDA", "Tambahan UDA", "Total UDA Final", "Status", "ID Sistem"),
      options = opsi_dt_lebar
    ) %>%
      formatCurrency(c("up", "limit_akad", "harga_uda", "nilai_tambahan_uda", "total_uda_final"), currency = "Rp ", digits = 0, mark = ".")
  })
  
  proxy_tab1 <- dataTableProxy("tbl_pra_lelang_barang")
  observeEvent(input$btn_pilih_semua_tab1, { selectRows(proxy_tab1, seq_len(nrow(data_tab1_barang()))) })
  observeEvent(input$btn_batal_pilih_tab1, { selectRows(proxy_tab1, NULL) })
  
  output$tbl_pra_lelang_akad <- renderDT({
    df_brg <- data_tab1_barang()
    if (nrow(df_brg) == 0) {
      return(datatable(data.frame(Info = "Tidak ada barang pra-lelang aktif pada periode ini."), rownames = FALSE))
    }
    
    ringkas <- df_brg %>%
      group_by(no_akad, nama, unit, produk, up, pajak_persen, limit_akad) %>%
      summarise(
        jml_barang      = n(),
        rincian_barang  = paste0(bj, " (", kadar_awal, "K / ", berat_bersih_awal, "gr)", collapse = " + "),
        total_harga_uda = sum(total_uda_final, na.rm = TRUE),
        .groups = "drop"
      ) %>%
      mutate(
        selisih_estimasi = total_harga_uda - limit_akad,
        risiko           = ifelse(selisih_estimasi < 0, "POTENSI TOMBOKAN", "AMAN")
      )
    
    datatable(
      ringkas,
      rownames = FALSE,
      colnames = c("No Akad", "Nama", "Unit", "Produk", "UP", "Pajak %", "Limit Akad",
                   "Jml Barang", "Rincian Barang", "Total UDA Final", "Selisih Estimasi", "Risiko"),
      options = opsi_dt_biasa
    ) %>%
      formatCurrency(c("up", "limit_akad", "total_harga_uda", "selisih_estimasi"), currency = "Rp ", digits = 0, mark = ".") %>%
      formatStyle("risiko", backgroundColor = styleEqual(c("POTENSI TOMBOKAN", "AMAN"), c("#f8d7da", "#d1e7dd")))
  })
  
  observeEvent(input$btn_siap_pajang_tab1, {
    idx <- input$tbl_pra_lelang_barang_rows_selected
    req(length(idx) > 0)
    terpilih <- data_tab1_barang()[idx, ]
    brg <- normalize_barang(db_barang())
    brg$status_lelang[brg$id_barang %in% terpilih$id_barang] <- "PAJANG"
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    showNotification(paste(length(idx), "barang diubah menjadi PAJANG."), type = "message")
  })
  
  observeEvent(input$btn_hapus_baris_tab1, {
    idx <- input$tbl_pra_lelang_barang_rows_selected
    req(length(idx) > 0)
    terpilih <- data_tab1_barang()[idx, ]
    brg <- normalize_barang(db_barang()) %>% filter(!id_barang %in% terpilih$id_barang)
    akd <- normalize_akad(db_akad()) %>% filter(no_akad %in% unique(brg$no_akad))
    db_barang(brg)
    db_akad(akd)
    simpan_master_ke_gsheet(akd, brg, notify = TRUE)
    showNotification(paste(nrow(terpilih), "baris dihapus & disinkronkan ke Sheets."), type = "message")
  })
  
  hasil_ekstrak_pdf <- reactiveVal(NULL)
  observeEvent(input$btn_preview_pdf, {
    req(input$file_pdf)
    teks_halaman <- pdf_text(input$file_pdf$datapath)
    semua_baris  <- unlist(strsplit(teks_halaman, "\n"))
    idx_nom      <- as.integer(input$urutan_nominal_pdf)
    
    ekstrak_list <- lapply(semua_baris, function(baris) {
      baris_clean <- trimws(baris)
      no_kredit   <- str_extract(baris_clean, "\\b\\d{8,18}\\b")
      angka_uang  <- str_extract_all(baris_clean, "\\b\\d{1,3}(?:[.,]\\d{3})+\\b")[[1]]
      if (!is.na(no_kredit) && length(angka_uang) > 0) {
        nominal_num <- as.numeric(gsub("[.,]", "", angka_uang))
        nominal_up  <- nominal_num[nominal_num >= 50000 & nominal_num != as.numeric(no_kredit)]
        if (length(nominal_up) >= idx_nom) {
          up_terpilih <- nominal_up[idx_nom]
          no_akad_fix <- if (input$ambil_4_digit) str_sub(no_kredit, -4, -1) else no_kredit
          no_akad_fix <- sub("^0+", "", no_akad_fix)
          if (no_akad_fix == "") no_akad_fix <- "0"
          return(data.frame(no_kredit_asli = no_kredit, no_akad = no_akad_fix, up = up_terpilih,
                            limit_akad = round(up_terpilih * (1 + input$pajak_global / 100), 0), stringsAsFactors = FALSE))
        }
      }
      return(NULL)
    })
    df_pdf <- bind_rows(ekstrak_list) %>% distinct(no_kredit_asli, .keep_all = TRUE)
    req(nrow(df_pdf) > 0)
    hasil_ekstrak_pdf(df_pdf)
    showModal(modalDialog(
      title = paste("Pratinjau PDF (", nrow(df_pdf), "Akad)"),
      renderDT({ datatable(df_pdf, options = list(pageLength = 8), rownames = FALSE) %>%
          formatCurrency(c("up", "limit_akad"), currency = "Rp ", digits = 0, mark = ".") }),
      size = "l",
      footer = tagList(modalButton("Tutup"), actionButton("btn_simpan_pdf_modal", "Simpan UP ke Database", class = "btn-success"))
    ))
  })
  
  simpan_data_pdf <- function() {
    df_pdf <- hasil_ekstrak_pdf()
    req(!is.null(df_pdf), nrow(df_pdf) > 0)
    akd <- normalize_akad(db_akad())
    for (i in seq_len(nrow(df_pdf))) {
      r <- df_pdf[i, ]
      idx <- which(akd$no_akad == r$no_akad)
      if (length(idx) > 0) {
        akd$up[idx[1]]           <- r$up
        akd$pajak_persen[idx[1]] <- input$pajak_global
        akd$limit_akad[idx[1]]   <- r$limit_akad
      } else {
        akd <- bind_rows(akd, data.frame(
          no_akad = r$no_akad, nama = "-", unit = input$pdf_unit_default, produk = "KCA",
          up = r$up, pajak_persen = input$pajak_global, limit_akad = r$limit_akad,
          stringsAsFactors = FALSE
        ))
      }
    }
    akd <- normalize_akad(akd)
    db_akad(akd)
    sync_akad_to_gsheet(akd)
    removeModal()
    showNotification("UP dari PDF berhasil diperbarui ke Google Sheets.", type = "message")
  }
  observeEvent(input$btn_simpan_pdf, { simpan_data_pdf() })
  observeEvent(input$btn_simpan_pdf_modal, { simpan_data_pdf() })
  
  output$ui_pilih_sheet <- renderUI({
    req(input$file_excel)
    sheets <- tryCatch(excel_sheets(input$file_excel$datapath), error = function(e) character(0))
    selectInput("sheet_terpilih", "Pilih Sheet Excel:", choices = sheets)
  })
  
  observeEvent(input$btn_import_excel, {
    req(input$file_excel, input$sheet_terpilih)
    tryCatch({
      raw <- read_excel(input$file_excel$datapath, sheet = input$sheet_terpilih, col_types = "text")
      header_row <- which(apply(raw, 1, function(r) any(grepl("AKAD", as.character(r), ignore.case = TRUE))))[1]
      if (is.na(header_row)) {
        showNotification("Kolom 'AKAD' tidak ditemukan di sheet tersebut.", type = "error")
        return()
      }
      
      df <- read_excel(input$file_excel$datapath, sheet = input$sheet_terpilih, skip = header_row, col_types = "text")
      names(df) <- toupper(trimws(names(df)))
      
      col_akad   <- names(df)[grepl("AKAD", names(df))][1]
      col_nama   <- names(df)[grepl("NAMA", names(df))][1]
      col_bj     <- names(df)[grepl("^BJ", names(df))][1]
      col_kadar  <- names(df)[grepl("KADAR", names(df))][1]
      col_persen <- names(df)[grepl("%", names(df))][1]
      col_kotor  <- names(df)[grepl("KOTOR", names(df))][1]
      col_bersih <- names(df)[grepl("BERSIH", names(df))][1]
      col_up     <- names(df)[grepl("^UP$", names(df))][1]
      col_limit  <- names(df)[grepl("LIMIT", names(df))][1]
      col_ket    <- names(df)[grepl("KET", names(df))][1]
      
      if (is.na(col_akad) || is.na(col_bj)) {
        showNotification("Kolom wajib (AKAD atau BJ) tidak terbaca pada sheet ini.", type = "error")
        return()
      }
      
      df_clean <- df %>%
        mutate(
          no_akad_raw = trimws(as.character(.data[[col_akad]])),
          nama_raw    = if (!is.na(col_nama)) trimws(as.character(.data[[col_nama]])) else "-",
          bj_raw      = trimws(as.character(.data[[col_bj]]))
        ) %>%
        filter(
          !is.na(bj_raw), bj_raw != "",
          !toupper(bj_raw) %in% c("BJ", "JENIS BARANG", "BARANG", "PRODUK", "UNIT"),
          !grepl("TOTAL|JUMLAH|SUBTOTAL|HARGA UDA|LIMIT AKAD", bj_raw, ignore.case = TRUE),
          !toupper(coalesce(no_akad_raw, "")) %in% c("AKAD", "NO AKAD", "NO. AKAD", "UNIT", "PRODUK"),
          !toupper(coalesce(nama_raw, "")) %in% c("NAMA", "NAMA NASABAH", "UNIT", "PRODUK", "UP")
        ) %>%
        mutate(
          no_akad_raw = ifelse(no_akad_raw == "" | no_akad_raw == "NA", NA_character_, no_akad_raw),
          nama_raw    = ifelse(nama_raw == "" | nama_raw == "NA", NA_character_, nama_raw)
        ) %>%
        fill(no_akad_raw, nama_raw, .direction = "down") %>%
        filter(!is.na(no_akad_raw), no_akad_raw != "")
      
      if (nrow(df_clean) == 0) {
        showNotification("Tidak ada baris barang valid yang ditemukan pada sheet ini.", type = "warning")
        return()
      }
      
      parse_angka <- function(val) {
        v <- gsub("[^0-9.,-]", "", as.character(val))
        v <- gsub(",", ".", v)
        suppressWarnings(as.numeric(v))
      }
      
      for (i in seq_len(nrow(df_clean))) {
        row <- df_clean[i, ]
        up_v  <- if (!is.na(col_up)) parse_angka(row[[col_up]]) else 0
        lim_v <- if (!is.na(col_limit)) parse_angka(row[[col_limit]]) else 0
        if (is.na(up_v)) up_v <- 0
        if (is.na(lim_v) || lim_v == 0) lim_v <- round(up_v * (1 + input$pajak_global / 100), 0)
        
        kdr_v <- if (!is.na(col_kadar)) suppressWarnings(as.integer(parse_angka(row[[col_kadar]]))) else 16L
        prs_v <- if (!is.na(col_persen)) parse_angka(row[[col_persen]]) else NA_real_
        if (!is.na(prs_v) && prs_v > 100) prs_v <- prs_v / 10
        if (is.na(prs_v) && !is.na(kdr_v)) prs_v <- as.numeric(master_kadar[as.character(kdr_v)])
        if (is.na(prs_v)) prs_v <- 68
        
        ktr_v <- if (!is.na(col_kotor)) parse_angka(row[[col_kotor]]) else NA_real_
        brs_v <- if (!is.na(col_bersih)) parse_angka(row[[col_bersih]]) else 0
        if (is.na(brs_v)) brs_v <- 0
        
        ket_v <- if (!is.na(col_ket)) toupper(as.character(row[[col_ket]])) else ""
        st_v  <- ifelse(!is.na(ket_v) & grepl("PAJANG", ket_v), "PAJANG", "BELUM LELANG")
        
        simpan_item_ke_db(
          row$no_akad_raw, coalesce(row$nama_raw, "-"),
          input$import_unit_default, input$import_produk_default,
          up_v, input$pajak_global, lim_v,
          row$bj_raw, ifelse(is.na(kdr_v), 16L, kdr_v), prs_v,
          ifelse(is.na(ktr_v), brs_v, ktr_v), brs_v, st_v,
          tambahan_uda_raw = 0, auto_sync = FALSE
        )
      }
      simpan_master_ke_gsheet(db_akad(), db_barang(), notify = TRUE)
      showNotification(paste("Berhasil import", nrow(df_clean), "barang ke master Sheets."), type = "message")
    }, error = function(e) {
      showNotification(paste("Gagal import sheet:", conditionMessage(e)), type = "error", duration = 10)
    })
  })
  
  # ----------------------------------------------------------------------------
  # TAB 2: EKSEKUSI HARI-H
  # ----------------------------------------------------------------------------
  data_hari_h_filtered <- reactive({
    d <- get_data()
    df <- d$barang %>%
      filter_periode_barang(input$bulan_aktif, input$tahun_aktif, input$cutoff_aktif) %>%
      left_join(d$akad, by = "no_akad") %>%
      distinct(id_barang, .keep_all = TRUE)
    
    if (input$filter_unit_hari_h != "SEMUA") df <- df %>% filter(unit == input$filter_unit_hari_h)
    if (input$filter_produk_hari_h != "SEMUA") df <- df %>% filter(produk == input$filter_produk_hari_h)
    if (input$filter_status_hari_h != "SEMUA") df <- df %>% filter(status_lelang == input$filter_status_hari_h)
    df
  })
  
  output$tbl_hari_h <- renderDT({
    df <- data_hari_h_filtered() %>%
      select(no_akad, nama, unit, produk, bj,
             kadar_awal, persen_awal, berat_bersih_awal,
             kadar_pembeli, persen_pembeli, berat_bersih_pembeli, status_taksir_pembeli,
             up, limit_akad, harga_uda, nilai_tambahan_uda, total_uda_final,
             status_lelang, jenis_laku, harga_terjual, id_barang)
    
    datatable(
      df, selection = "multiple", rownames = FALSE,
      extensions = "FixedColumns",
      colnames = c("No Akad", "Nama", "Unit", "Produk", "BJ",
                   "Karat Awal", "% Awal", "Bersih Awal",
                   "Karat Pembeli", "% Pembeli", "Bersih Pembeli", "Ket. Taksir",
                   "UP", "Limit Akad", "Harga UDA", "Tambahan UDA", "Total UDA Final",
                   "Status", "Metode Laku", "Harga Terjual", "ID Sistem"),
      options = opsi_dt_lebar
    ) %>%
      formatCurrency(c("up", "limit_akad", "harga_uda", "nilai_tambahan_uda", "total_uda_final", "harga_terjual"),
                     currency = "Rp ", digits = 0, mark = ".") %>%
      formatStyle("status_taksir_pembeli", backgroundColor = styleEqual(c("DIEDIT PEMBELI", "SESUAI AWAL"), c("#ffe5d0", "#f8f9fa"))) %>%
      formatStyle("status_lelang", backgroundColor = styleEqual(
        c("PAJANG", "BELUM LELANG", "LAKU", "SISA"),
        c("#fff3cd", "#e2e3e5", "#d1e7dd", "#f8d7da")
      ))
  })
  
  proxy_hari_h <- dataTableProxy("tbl_hari_h")
  observeEvent(input$btn_pilih_semua_hh, { selectRows(proxy_hari_h, seq_len(nrow(data_hari_h_filtered()))) })
  observeEvent(input$btn_batal_pilih_hh, { selectRows(proxy_hari_h, NULL) })
  
  output$info_seleksi_hari_h <- renderText({
    idx <- input$tbl_hari_h_rows_selected
    if (length(idx) == 0) return("Belum ada baris dipilih.")
    terpilih <- data_hari_h_filtered()[idx, ]
    paste0(length(idx), " barang dipilih | Total UDA Final: ", format_rp(sum(terpilih$total_uda_final, na.rm = TRUE)))
  })
  
  observeEvent(input$btn_modal_taksir_pembeli, {
    idx <- input$tbl_hari_h_rows_selected
    if (length(idx) == 0) {
      showNotification("Pilih minimal 1 baris barang untuk mengedit taksiran pembeli.", type = "warning")
      return()
    }
    brg <- data_hari_h_filtered()[idx[1], ]
    showModal(modalDialog(
      title = paste("Edit Taksiran & Tambahan UDA (", length(idx), "Barang Terpilih)"),
      if (length(idx) == 1) {
        div(class = "alert alert-secondary py-2",
            strong("Taksiran Awal (Terkunci): "),
            paste0(brg$kadar_awal, "K (", brg$persen_awal, "%) | Bersih Awal: ", brg$berat_bersih_awal, " gr"))
      },
      fluidRow(
        column(6, selectInput("pembeli_kadar", "Kadar Menurut Pembeli (Karat):",
                              choices = names(master_kadar), selected = as.character(brg$kadar_pembeli))),
        column(6, numericInput("pembeli_persen", "Persentase Kadar Pembeli (%):", value = brg$persen_pembeli, step = 0.1))
      ),
      if (length(idx) == 1) {
        numericInput("pembeli_bersih", "Berat Bersih Menurut Pembeli (gr):", value = brg$berat_bersih_pembeli, step = 0.01)
      } else {
        helpText("Berat bersih masing-masing barang dipertahankan; persentase kadar pembeli diterapkan ke semua barang terpilih.")
      },
      numericInput("pembeli_tambahan_uda", "Total Harga UDA Tambahan (Berlian, dll. - Rp):",
                   value = if (length(idx) == 1) brg$nilai_tambahan_uda else 0, min = 0, step = 10000),
      footer = tagList(
        modalButton("Batal"),
        actionButton("btn_simpan_taksir_pembeli", "Simpan Perubahan", class = "btn-warning")
      )
    ))
  })
  
  observeEvent(input$pembeli_kadar, {
    prs <- master_kadar[input$pembeli_kadar]
    if (!is.na(prs)) updateNumericInput(session, "pembeli_persen", value = as.numeric(prs))
  })
  
  observeEvent(input$btn_simpan_taksir_pembeli, {
    idx <- input$tbl_hari_h_rows_selected
    req(length(idx) > 0)
    terpilih <- data_hari_h_filtered()[idx, ]
    brg <- normalize_barang(db_barang())
    tmb_in <- ifelse(is.na(input$pembeli_tambahan_uda), 0, input$pembeli_tambahan_uda)
    for (i in seq_len(nrow(terpilih))) {
      row_idx   <- which(brg$id_barang == terpilih$id_barang[i])
      brs_pakai <- if (length(idx) == 1) input$pembeli_bersih else terpilih$berat_bersih_pembeli[i]
      uda_baru  <- input$hdle_global * (input$pembeli_persen / 100) * brs_pakai
      tmb_pakai <- if (length(idx) == 1) tmb_in else (terpilih$nilai_tambahan_uda[i] + tmb_in)
      brg$kadar_pembeli[row_idx]         <- as.integer(input$pembeli_kadar)
      brg$persen_pembeli[row_idx]        <- input$pembeli_persen
      brg$berat_bersih_pembeli[row_idx]  <- brs_pakai
      brg$status_taksir_pembeli[row_idx] <- "DIEDIT PEMBELI"
      brg$hdle_terakhir[row_idx]         <- input$hdle_global
      brg$harga_uda[row_idx]             <- uda_baru
      brg$nilai_tambahan_uda[row_idx]    <- tmb_pakai
      brg$total_uda_final[row_idx]       <- uda_baru + tmb_pakai
    }
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    removeModal()
    showNotification(paste("Taksiran & UDA tambahan diperbarui untuk", length(idx), "barang."), type = "message")
  })
  
  observeEvent(input$btn_modal_tarik_sisa, {
    d <- get_data()
    aktif_lbl <- periode_label()
    sisa_df <- d$barang %>% filter(status_lelang == "SISA", golongan_periode != aktif_lbl)
    if (nrow(sisa_df) == 0) {
      showNotification("Tidak ada barang SISA dari periode sebelumnya.", type = "warning")
      return()
    }
    showModal(modalDialog(
      title = paste("Tarik Barang Sisa ke", aktif_lbl),
      selectInput("filter_asal_sisa", "Pilih Periode Asal:", choices = c("SEMUA PERIODE", unique(sisa_df$golongan_periode))),
      DTOutput("tbl_modal_pilih_sisa"),
      size = "l",
      footer = tagList(modalButton("Batal"), actionButton("btn_konfirmasi_tarik_sisa", "Tarik ke Hari-H", class = "btn-primary"))
    ))
  })
  
  sisa_untuk_ditarik <- reactive({
    d <- get_data()
    aktif_lbl <- periode_label()
    df <- d$barang %>%
      filter(status_lelang == "SISA", golongan_periode != aktif_lbl) %>%
      left_join(d$akad, by = "no_akad") %>%
      distinct(id_barang, .keep_all = TRUE)
    if (!is.null(input$filter_asal_sisa) && input$filter_asal_sisa != "SEMUA PERIODE") {
      df <- df %>% filter(golongan_periode == input$filter_asal_sisa)
    }
    df
  })
  
  output$tbl_modal_pilih_sisa <- renderDT({
    df <- sisa_untuk_ditarik() %>%
      select(golongan_periode, no_akad, nama, unit, produk, bj, persen_pembeli, berat_bersih_pembeli, total_uda_final, jumlah_ikut_lelang)
    datatable(df, selection = "multiple", options = list(pageLength = 8, scrollX = TRUE), rownames = FALSE) %>%
      formatCurrency("total_uda_final", currency = "Rp ", digits = 0, mark = ".")
  })
  
  observeEvent(input$btn_konfirmasi_tarik_sisa, {
    idx <- input$tbl_modal_pilih_sisa_rows_selected
    req(length(idx) > 0)
    terpilih <- sisa_untuk_ditarik()[idx, ]
    brg <- normalize_barang(db_barang())
    b_use <- if (identical(input$bulan_aktif, "SEMUA BULAN")) "April" else input$bulan_aktif
    c_use <- if (identical(input$cutoff_aktif, "SEMUA PERIODE")) "Periode 1" else input$cutoff_aktif
    target_lbl <- paste0(b_use, " ", input$tahun_aktif, " - ", c_use)
    for (i in seq_len(nrow(terpilih))) {
      r <- terpilih[i, ]
      row_idx  <- which(brg$id_barang == r$id_barang)
      uda_baru <- input$hdle_global * (r$persen_pembeli / 100) * r$berat_bersih_pembeli
      brg$golongan_periode[row_idx]   <- target_lbl
      brg$status_lelang[row_idx]      <- "PAJANG"
      brg$hdle_terakhir[row_idx]      <- input$hdle_global
      brg$harga_uda[row_idx]          <- uda_baru
      brg$total_uda_final[row_idx]    <- uda_baru + brg$nilai_tambahan_uda[row_idx]
      brg$riwayat_periode[row_idx]    <- paste0(r$riwayat_periode, " -> ", target_lbl)
      brg$jumlah_ikut_lelang[row_idx] <- brg$jumlah_ikut_lelang[row_idx] + 1L
    }
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    removeModal()
    showNotification(paste(nrow(terpilih), "barang sisa ditarik ke", target_lbl), type = "message")
  })
  
  observeEvent(input$btn_modal_tambah_hari_h, {
    showModal(modalDialog(
      title = paste("Input Tambahan Hari-H (", periode_label(), ")"),
      textInput("hh_akad", "No. Akad:"),
      textInput("hh_nama", "Nama Nasabah:"),
      fluidRow(
        column(6, selectInput("hh_unit", "Unit:", choices = daftar_unit)),
        column(6, selectInput("hh_produk", "Produk:", choices = daftar_produk))
      ),
      fluidRow(
        column(6, numericInput("hh_up", "UP (Rp):", value = 0, step = 50000)),
        column(6, numericInput("hh_pajak", "Pajak (%):", value = input$pajak_global, step = 0.1))
      ),
      fluidRow(
        column(4, textInput("hh_bj", "Jenis Barang:")),
        column(4, selectInput("hh_kadar", "Karat:", choices = names(master_kadar), selected = "16")),
        column(4, numericInput("hh_bersih", "Berat Bersih (gr):", value = 0, step = 0.01))
      ),
      numericInput("hh_tambahan_uda", "Total Harga UDA Tambahan (Berlian, dll. - Rp):", value = 0, min = 0, step = 10000),
      footer = tagList(modalButton("Batal"), actionButton("btn_simpan_tambah_hh", "Simpan & Pajang", class = "btn-success"))
    ))
  })
  
  observeEvent(input$btn_simpan_tambah_hh, {
    req(nzchar(trimws(input$hh_akad)), nzchar(trimws(input$hh_bj)), !is.na(input$hh_bersih), input$hh_bersih > 0)
    prs <- as.numeric(master_kadar[input$hh_kadar])
    lim <- round(input$hh_up * (1 + input$hh_pajak / 100), 0)
    simpan_item_ke_db(
      input$hh_akad, input$hh_nama, input$hh_unit, input$hh_produk,
      input$hh_up, input$hh_pajak, lim,
      input$hh_bj, as.integer(input$hh_kadar), prs, input$hh_bersih, input$hh_bersih, "PAJANG",
      tambahan_uda_raw = input$hh_tambahan_uda
    )
    removeModal()
    showNotification("Barang susulan hari-H berhasil ditambahkan.", type = "message")
  })
  
  observeEvent(input$btn_modal_laku, {
    idx <- input$tbl_hari_h_rows_selected
    if (length(idx) == 0) {
      showNotification("Pilih 1 atau beberapa baris barang di tabel terlebih dahulu.", type = "warning")
      return()
    }
    terpilih <- data_hari_h_filtered()[idx, ]
    total_uda_sel <- sum(terpilih$total_uda_final, na.rm = TRUE)
    showModal(modalDialog(
      title = paste("Tandai LAKU Sekaligus (", nrow(terpilih), "Barang Terpilih)"),
      selectInput("modal_jenis_laku", "Metode Laku:", choices = c("LAKU LELANG", "LAKU BAZAR", "TEBUS NASABAH")),
      radioButtons("mode_harga_massal", "Metode Penentuan Harga Terjual:",
                   choices = c("Harga UDA Final per Item (100% Sesuai Taksiran + Tambahan)" = "uda",
                               "Harga Laku Paket / Lot (Alokasi Proporsional UDA)" = "lot")),
      conditionalPanel(
        condition = "input.mode_harga_massal == 'lot'",
        numericInput("modal_harga_jual", "Total Nilai Realisasi Paket / Lot (Rp):", value = round(total_uda_sel, 0), step = 10000),
        helpText("Dialokasikan sesuai proporsi Total UDA Final tiap item.")
      ),
      footer = tagList(modalButton("Batal"), actionButton("btn_konfirmasi_laku", "Simpan Laku Semua Terpilih", class = "btn-success"))
    ))
  })
  
  observeEvent(input$btn_konfirmasi_laku, {
    idx <- input$tbl_hari_h_rows_selected
    req(length(idx) > 0)
    terpilih <- data_hari_h_filtered()[idx, ]
    total_uda <- sum(terpilih$total_uda_final, na.rm = TRUE)
    brg <- normalize_barang(db_barang())
    for (i in seq_len(nrow(terpilih))) {
      row_idx <- which(brg$id_barang == terpilih$id_barang[i])
      harga_final <- if (input$mode_harga_massal == "uda") {
        round(terpilih$total_uda_final[i], 0)
      } else {
        prop <- if (total_uda > 0) terpilih$total_uda_final[i] / total_uda else 1 / nrow(terpilih)
        round(input$modal_harga_jual * prop, 0)
      }
      brg$status_lelang[row_idx] <- "LAKU"
      brg$jenis_laku[row_idx]    <- input$modal_jenis_laku
      brg$harga_terjual[row_idx] <- harga_final
    }
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    removeModal()
    showNotification(paste(nrow(terpilih), "barang berhasil ditandai LAKU sekaligus."), type = "message")
  })
  
  observeEvent(input$btn_tandai_sisa, {
    idx <- input$tbl_hari_h_rows_selected
    req(length(idx) > 0)
    terpilih <- data_hari_h_filtered()[idx, ]
    brg <- normalize_barang(db_barang())
    row_idx <- which(brg$id_barang %in% terpilih$id_barang)
    brg$status_lelang[row_idx] <- "SISA"
    brg$jenis_laku[row_idx]    <- "-"
    brg$harga_terjual[row_idx] <- 0
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    showNotification(paste(nrow(terpilih), "barang ditandai SISA sekaligus."), type = "message")
  })
  
  observeEvent(input$btn_reset_status, {
    idx <- input$tbl_hari_h_rows_selected
    if (length(idx) == 0) {
      showNotification("Pilih minimal 1 baris barang untuk di-reset statusnya.", type = "warning")
      return()
    }
    showModal(modalDialog(
      title = paste("Reset Status (", length(idx), "Barang Terpilih)"),
      selectInput("target_reset_status", "Kembalikan ke Status:", choices = c("PAJANG", "BELUM LELANG")),
      helpText("Metode laku akan dikosongkan ('-') dan harga terjual di-reset ke 0."),
      footer = tagList(modalButton("Batal"), actionButton("btn_konfirmasi_reset_status", "Terapkan Reset", class = "btn-secondary"))
    ))
  })
  
  observeEvent(input$btn_konfirmasi_reset_status, {
    idx <- input$tbl_hari_h_rows_selected
    req(length(idx) > 0)
    terpilih <- data_hari_h_filtered()[idx, ]
    brg <- normalize_barang(db_barang())
    row_idx <- which(brg$id_barang %in% terpilih$id_barang)
    brg$status_lelang[row_idx] <- input$target_reset_status
    brg$jenis_laku[row_idx]    <- "-"
    brg$harga_terjual[row_idx] <- 0
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    removeModal()
    showNotification(paste(nrow(terpilih), "barang di-reset ke", input$target_reset_status), type = "message")
  })
  
  observeEvent(input$btn_hapus_baris_hh, {
    idx <- input$tbl_hari_h_rows_selected
    if (length(idx) == 0) {
      showNotification("Pilih minimal 1 baris barang yang ingin dihapus.", type = "warning")
      return()
    }
    terpilih <- data_hari_h_filtered()[idx, ]
    showModal(modalDialog(
      title = paste("Konfirmasi Hapus Baris (", nrow(terpilih), "Barang)"),
      div(class = "alert alert-danger py-2",
          "Baris terpilih akan dihapus dari sesi ini dan disinkronkan ke MASTER_BARANG di Google Sheets."),
      tags$ul(lapply(seq_len(nrow(terpilih)), function(i) {
        tags$li(paste0(terpilih$no_akad[i], " - ", terpilih$bj[i], " (", terpilih$id_barang[i], ")"))
      })),
      footer = tagList(
        modalButton("Batal"),
        actionButton("btn_konfirmasi_hapus_hh", "Ya, Hapus Permanen", class = "btn-danger")
      )
    ))
  })
  
  observeEvent(input$btn_konfirmasi_hapus_hh, {
    idx <- input$tbl_hari_h_rows_selected
    req(length(idx) > 0)
    terpilih <- data_hari_h_filtered()[idx, ]
    brg <- normalize_barang(db_barang()) %>% filter(!id_barang %in% terpilih$id_barang)
    akd <- normalize_akad(db_akad()) %>% filter(no_akad %in% unique(brg$no_akad))
    db_barang(brg)
    db_akad(akd)
    simpan_master_ke_gsheet(akd, brg, notify = TRUE)
    removeModal()
    showNotification(paste(nrow(terpilih), "baris dihapus dari Hari-H & disinkronkan ke Sheets."), type = "message")
  })
  
  # ----------------------------------------------------------------------------
  # TAB 3: REKAP PER PERIODE
  # ----------------------------------------------------------------------------
  data_periode_rekap <- reactive({
    req(input$pilih_periode_rekap)
    d <- get_data()
    df <- d$barang %>% left_join(d$akad, by = "no_akad") %>% distinct(id_barang, .keep_all = TRUE)
    if (!identical(input$pilih_periode_rekap, "SEMUA PERIODE")) {
      df <- df %>% filter(golongan_periode == input$pilih_periode_rekap)
    }
    df
  })
  
  rekap_akad_periode_df <- reactive({
    df <- data_periode_rekap()
    if (nrow(df) == 0) return(data.frame())
    d <- get_data()
    terbayar_global <- d$barang %>%
      filter(status_lelang == "LAKU") %>%
      group_by(no_akad) %>%
      summarise(total_laku_akad = sum(harga_terjual, na.rm = TRUE), .groups = "drop")
    
    df %>%
      group_by(no_akad, nama, unit, produk, up, pajak_persen, limit_akad) %>%
      summarise(
        rincian_barang   = paste0(bj, " [", status_lelang, "]", collapse = " + "),
        laku_periode_ini = sum(harga_terjual, na.rm = TRUE),
        item_belum_laku  = sum(status_lelang != "LAKU"),
        .groups = "drop"
      ) %>%
      left_join(terbayar_global, by = "no_akad") %>%
      mutate(
        total_laku_akad = ifelse(is.na(total_laku_akad), 0, total_laku_akad),
        surplus         = ifelse(item_belum_laku == 0 & total_laku_akad > limit_akad, total_laku_akad - limit_akad, 0),
        tombokan        = ifelse(item_belum_laku == 0 & total_laku_akad < limit_akad, limit_akad - total_laku_akad, 0)
      )
  })
  
  output$kpi_rekap_periode <- renderUI({
    df <- data_periode_rekap()
    fluidRow(
      class = "g-3",
      column(3, value_box("Total Uang Laku Periode", format_rp(sum(df$harga_terjual, na.rm = TRUE)), theme = "success")),
      column(3, value_box("Item LAKU", paste(sum(df$status_lelang == "LAKU"), "Barang"), theme = "primary")),
      column(3, value_box("Pajang / Belum Lelang", paste0(sum(df$status_lelang == "PAJANG"), " Pajang / ", sum(df$status_lelang == "BELUM LELANG"), " Belum"), theme = "warning")),
      column(3, value_box("Item SISA", paste(sum(df$status_lelang == "SISA"), "Barang"), theme = "danger"))
    )
  })
  
  output$tbl_rekap_akad_periode <- renderDT({
    rk <- rekap_akad_periode_df()
    req(nrow(rk) > 0)
    datatable(rk, extensions = "FixedColumns", options = opsi_dt_lebar, rownames = FALSE) %>%
      formatCurrency(c("up", "limit_akad", "laku_periode_ini", "total_laku_akad", "surplus", "tombokan"), currency = "Rp ", digits = 0, mark = ".")
  })
  
  output$tbl_rekap_barang_periode <- renderDT({
    df <- data_periode_rekap() %>%
      select(no_akad, nama, unit, produk, bj, kadar_awal, berat_bersih_awal,
             kadar_pembeli, berat_bersih_pembeli, harga_uda, nilai_tambahan_uda, total_uda_final,
             status_lelang, jenis_laku, harga_terjual)
    datatable(df, extensions = "FixedColumns", options = opsi_dt_lebar, rownames = FALSE) %>%
      formatCurrency(c("harga_uda", "nilai_tambahan_uda", "total_uda_final", "harga_terjual"), currency = "Rp ", digits = 0, mark = ".")
  })
  
  # ----------------------------------------------------------------------------
  # TAB 4: REKAP PER PRODUK (GRAFIK 1 & 2)
  # ----------------------------------------------------------------------------
  data_produk_filtered <- reactive({
    d <- get_data()
    df <- d$barang %>% left_join(d$akad, by = "no_akad") %>% distinct(id_barang, .keep_all = TRUE)
    if (!is.null(input$pilih_periode_produk) && input$pilih_periode_produk != "SEMUA PERIODE") {
      df <- df %>% filter(golongan_periode == input$pilih_periode_produk)
    }
    if (!is.null(input$pilih_produk_rekap)) {
      if (input$pilih_produk_rekap == "SEMUA LM (GABUNGAN)") {
        df <- df %>% filter(grepl("^LM", produk))
      } else if (input$pilih_produk_rekap != "SEMUA PRODUK") {
        df <- df %>% filter(produk == input$pilih_produk_rekap)
      }
    }
    df
  })
  
  summary_all_produk_df <- reactive({
    d <- get_data()
    df <- d$barang %>% left_join(d$akad, by = "no_akad") %>% distinct(id_barang, .keep_all = TRUE)
    if (!is.null(input$pilih_periode_produk) && input$pilih_periode_produk != "SEMUA PERIODE") {
      df <- df %>% filter(golongan_periode == input$pilih_periode_produk)
    }
    if (nrow(df) == 0) return(data.frame())
    df %>%
      group_by(produk) %>%
      summarise(
        jml_akad = n_distinct(no_akad), total_item = n(),
        item_laku = sum(status_lelang == "LAKU"),
        item_pajang_belum = sum(status_lelang %in% c("PAJANG", "BELUM LELANG")),
        item_sisa = sum(status_lelang == "SISA"),
        total_berat_bersih = sum(berat_bersih_pembeli, na.rm = TRUE),
        total_harga_uda = sum(harga_uda, na.rm = TRUE),
        total_tambahan_uda = sum(nilai_tambahan_uda, na.rm = TRUE),
        total_uda_final = sum(total_uda_final, na.rm = TRUE),
        total_terjual = sum(harga_terjual, na.rm = TRUE), .groups = "drop"
      )
  })
  
  output$kpi_rekap_produk <- renderUI({
    df <- data_produk_filtered()
    akad_unik <- df %>% distinct(no_akad, .keep_all = TRUE)
    fluidRow(
      class = "g-3",
      column(3, value_box("Total Akad Produk Ini", nrow(akad_unik), theme = "primary")),
      column(3, value_box("Total UP Produk Ini", format_rp(sum(akad_unik$up, na.rm = TRUE)), theme = "info")),
      column(3, value_box("Total UDA Final", format_rp(sum(df$total_uda_final, na.rm = TRUE)), theme = "warning")),
      column(3, value_box("Total Uang Terjual", format_rp(sum(df$harga_terjual, na.rm = TRUE)), theme = "success"))
    )
  })
  
  # Grafik 1: Stacked Bar Komposisi Status Item per Produk
  output$plot_status_produk <- renderPlot({
    sm <- summary_all_produk_df()
    if (is.null(sm) || nrow(sm) == 0) {
      return(empty_plot_msg("Belum ada data status barang"))
    }
    
    df_st <- sm %>%
      select(produk, LAKU = item_laku, `PAJANG / BELUM` = item_pajang_belum, SISA = item_sisa) %>%
      pivot_longer(-produk, names_to = "status", values_to = "jml") %>%
      group_by(produk) %>%
      mutate(tot = sum(jml), pct = ifelse(tot > 0, jml / tot * 100, 0)) %>%
      ungroup() %>%
      filter(jml > 0)
    
    ggplot(df_st, aes(x = reorder(produk, tot), y = pct, fill = status)) +
      geom_col(width = 0.58, color = "white") +
      geom_text(
        aes(label = ifelse(pct >= 10, paste0(status, "\n", jml, " (", round(pct), "%)"), "")),
        position = position_stack(vjust = 0.5),
        size = 3.2, fontface = "bold", color = "#111827"
      ) +
      coord_flip() +
      scale_fill_manual(values = c("LAKU" = "#198754", "PAJANG / BELUM" = "#f5c542", "SISA" = "#dc3545")) +
      labs(x = NULL, y = "Porsi Item (%)", fill = NULL) +
      theme_minimal(base_size = 12) +
      theme(legend.position = "top", panel.grid.minor = element_blank())
  })
  
  # Grafik 2: Realisasi Terjual vs Total UDA Final (%) + Garis Target 100%
  output$plot_rasio_uda_produk <- renderPlot({
    sm <- summary_all_produk_df()
    if (is.null(sm) || nrow(sm) == 0) {
      return(empty_plot_msg("Belum ada data realisasi"))
    }
    
    df_r <- sm %>%
      mutate(
        rasio = ifelse(total_uda_final > 0, (total_terjual / total_uda_final) * 100, 0),
        delta_pct = rasio - 100,
        lbl = paste0(round(rasio, 1), "% (", ifelse(delta_pct >= 0, "+", ""), round(delta_pct, 1), "% vs UDA)")
      )
    
    ggplot(df_r, aes(x = reorder(produk, rasio), y = rasio, fill = rasio >= 100)) +
      geom_col(width = 0.55) +
      geom_hline(yintercept = 100, linetype = "dashed", color = "#0f172a", linewidth = 0.8) +
      geom_text(aes(label = lbl), hjust = -0.08, size = 3.5, fontface = "bold", color = "#0f172a") +
      coord_flip(clip = "off") +
      expand_limits(y = max(c(115, df_r$rasio * 1.35), na.rm = TRUE)) +
      scale_fill_manual(values = c("TRUE" = "#006633", "FALSE" = "#d97706"), guide = "none") +
      labs(x = NULL, y = "Realisasi Terjual terhadap Total UDA Final (%)") +
      theme_minimal(base_size = 12) +
      theme(panel.grid.minor = element_blank(), plot.margin = margin(10, 120, 10, 10))
  })
  
  output$tbl_summary_all_produk <- renderDT({
    sm <- summary_all_produk_df()
    req(nrow(sm) > 0)
    datatable(sm, options = opsi_dt_biasa, rownames = FALSE) %>%
      formatCurrency(c("total_harga_uda", "total_tambahan_uda", "total_uda_final", "total_terjual"),
                     currency = "Rp ", digits = 0, mark = ".")
  })
  
  output$tbl_detail_produk <- renderDT({
    df <- data_produk_filtered() %>%
      select(no_akad, nama, golongan_periode, unit, produk, bj, kadar_awal, berat_bersih_awal,
             kadar_pembeli, berat_bersih_pembeli, up, limit_akad, harga_uda, nilai_tambahan_uda, total_uda_final,
             status_lelang, harga_terjual)
    datatable(df, extensions = "FixedColumns", options = opsi_dt_lebar, rownames = FALSE) %>%
      formatCurrency(c("up", "limit_akad", "harga_uda", "nilai_tambahan_uda", "total_uda_final", "harga_terjual"),
                     currency = "Rp ", digits = 0, mark = ".")
  })
  
  # ----------------------------------------------------------------------------
  # TAB 5, 6, 7 & DOWNLOAD
  # ----------------------------------------------------------------------------
  data_bank_sisa <- reactive({
    d <- get_data()
    terbayar <- d$barang %>% filter(status_lelang == "LAKU") %>% group_by(no_akad) %>%
      summarise(sudah_masuk = sum(harga_terjual, na.rm = TRUE), .groups = "drop")
    d$barang %>%
      filter(status_lelang == "SISA") %>% left_join(d$akad, by = "no_akad") %>%
      distinct(id_barang, .keep_all = TRUE) %>% left_join(terbayar, by = "no_akad") %>%
      mutate(sudah_masuk = ifelse(is.na(sudah_masuk), 0, sudah_masuk),
             sisa_limit_akad = pmax(0, limit_akad - sudah_masuk))
  })
  
  output$tbl_bank_sisa <- renderDT({
    df <- data_bank_sisa() %>%
      select(no_akad, nama, golongan_periode, unit, produk, bj,
             persen_pembeli, berat_bersih_pembeli, total_uda_final, limit_akad, sisa_limit_akad, jumlah_ikut_lelang, id_barang)
    datatable(df, selection = "multiple", extensions = "FixedColumns", options = opsi_dt_lebar, rownames = FALSE) %>%
      formatCurrency(c("total_uda_final", "limit_akad", "sisa_limit_akad"), currency = "Rp ", digits = 0, mark = ".")
  })
  
  proxy_sisa <- dataTableProxy("tbl_bank_sisa")
  observeEvent(input$btn_pilih_semua_sisa, { selectRows(proxy_sisa, seq_len(nrow(data_bank_sisa()))) })
  
  observeEvent(input$btn_pindah_sisa_ke_aktif, {
    idx <- input$tbl_bank_sisa_rows_selected
    req(length(idx) > 0)
    terpilih <- data_bank_sisa()[idx, ]
    brg <- normalize_barang(db_barang())
    b_use <- if (identical(input$bulan_aktif, "SEMUA BULAN")) "April" else input$bulan_aktif
    c_use <- if (identical(input$cutoff_aktif, "SEMUA PERIODE")) "Periode 1" else input$cutoff_aktif
    target_lbl <- paste0(b_use, " ", input$tahun_aktif, " - ", c_use)
    for (i in seq_len(nrow(terpilih))) {
      r <- terpilih[i, ]
      row_idx <- which(brg$id_barang == r$id_barang)
      uda_baru <- input$hdle_global * (r$persen_pembeli / 100) * r$berat_bersih_pembeli
      brg$golongan_periode[row_idx]   <- target_lbl
      brg$status_lelang[row_idx]      <- "PAJANG"
      brg$hdle_terakhir[row_idx]      <- input$hdle_global
      brg$harga_uda[row_idx]          <- uda_baru
      brg$total_uda_final[row_idx]    <- uda_baru + brg$nilai_tambahan_uda[row_idx]
      brg$riwayat_periode[row_idx]    <- paste0(r$riwayat_periode, " -> ", target_lbl)
      brg$jumlah_ikut_lelang[row_idx] <- brg$jumlah_ikut_lelang[row_idx] + 1L
    }
    db_barang(brg)
    sync_barang_to_gsheet(brg)
    showNotification(paste(nrow(terpilih), "barang sisa dipindahkan ke", target_lbl), type = "message")
  })
  
  data_tombokan <- reactive({
    d <- get_data()
    df_brg <- d$barang %>% left_join(d$akad, by = "no_akad") %>% distinct(id_barang, .keep_all = TRUE)
    if (!is.null(input$filter_periode_tombokan) && input$filter_periode_tombokan != "SEMUA PERIODE") {
      df_brg <- df_brg %>% filter(golongan_periode == input$filter_periode_tombokan)
    }
    if (!is.null(input$filter_unit_tombokan) && input$filter_unit_tombokan != "SEMUA") {
      df_brg <- df_brg %>% filter(unit == input$filter_unit_tombokan)
    }
    if (nrow(df_brg) == 0) return(data.frame())
    akad_tbk <- df_brg %>%
      group_by(no_akad, nama, unit, produk, up, pajak_persen, limit_akad) %>%
      summarise(
        periode_tercatat = paste(unique(golongan_periode), collapse = ", "),
        rincian_barang = paste0(bj, " (", berat_bersih_pembeli, "gr) [", status_lelang, "]", collapse = " + "),
        total_harga_uda = sum(total_uda_final, na.rm = TRUE),
        total_terjual = sum(harga_terjual, na.rm = TRUE),
        item_belum_laku = sum(status_lelang != "LAKU"), .groups = "drop"
      ) %>%
      mutate(
        status_tombokan = case_when(
          item_belum_laku == 0 & total_terjual < limit_akad   ~ "TOMBOKAN AKTUAL",
          item_belum_laku > 0  & total_harga_uda < limit_akad ~ "POTENSI TOMBOKAN",
          TRUE ~ "AMAN / SURPLUS"
        ),
        nilai_tombokan_aktual = ifelse(status_tombokan == "TOMBOKAN AKTUAL", limit_akad - total_terjual, 0),
        potensi_selisih_minus = ifelse(status_tombokan == "POTENSI TOMBOKAN", limit_akad - total_harga_uda, 0)
      ) %>%
      filter(status_tombokan != "AMAN / SURPLUS")
    if (!is.null(input$filter_jenis_tombokan)) {
      if (input$filter_jenis_tombokan == "TOMBOKAN AKTUAL (SUDAH LAKU < LIMIT)") {
        akad_tbk <- akad_tbk %>% filter(status_tombokan == "TOMBOKAN AKTUAL")
      } else if (input$filter_jenis_tombokan == "POTENSI TOMBOKAN (HARGA UDA < LIMIT)") {
        akad_tbk <- akad_tbk %>% filter(status_tombokan == "POTENSI TOMBOKAN")
      }
    }
    akad_tbk
  })
  
  output$kpi_tombokan <- renderUI({
    tbk <- data_tombokan()
    fluidRow(
      class = "g-3",
      column(3, value_box("Akad Tombokan Aktual", paste(sum(tbk$status_tombokan == "TOMBOKAN AKTUAL"), "Akad"), theme = "danger")),
      column(3, value_box("Total Rupiah Tombokan Aktual", format_rp(sum(tbk$nilai_tombokan_aktual, na.rm = TRUE)), theme = "danger")),
      column(3, value_box("Akad Potensi Tombokan", paste(sum(tbk$status_tombokan == "POTENSI TOMBOKAN"), "Akad"), theme = "warning")),
      column(3, value_box("Estimasi Minus (Potensi)", format_rp(sum(tbk$potensi_selisih_minus, na.rm = TRUE)), theme = "warning"))
    )
  })
  
  output$tbl_kredit_tombokan <- renderDT({
    tbk <- data_tombokan()
    req(nrow(tbk) > 0)
    datatable(
      tbk, extensions = "FixedColumns", rownames = FALSE,
      colnames = c("No Akad", "Nama", "Unit", "Produk", "UP", "Pajak %", "Limit Akad",
                   "Periode", "Rincian Barang", "Total UDA Final", "Total Terjual", "Sisa Item",
                   "Status Tombokan", "Tombokan Aktual (Rp)", "Potensi Minus (Rp)"),
      options = opsi_dt_lebar
    ) %>%
      formatCurrency(c("up", "limit_akad", "total_harga_uda", "total_terjual", "nilai_tombokan_aktual", "potensi_selisih_minus"),
                     currency = "Rp ", digits = 0, mark = ".") %>%
      formatStyle("status_tombokan", backgroundColor = styleEqual(c("TOMBOKAN AKTUAL", "POTENSI TOMBOKAN"), c("#f8d7da", "#fff3cd")))
  })
  
  teks_template_tersimpan <- reactiveValues(
    "JATUH TEMPO"   = template_wa_default[["JATUH TEMPO"]],
    "AKAN DILELANG" = template_wa_default[["AKAN DILELANG"]]
  )
  
  observeEvent(input$kt_pilih_template, {
    updateTextAreaInput(session, "kt_teks_template", value = teks_template_tersimpan[[input$kt_pilih_template]])
  })
  
  observeEvent(input$kt_teks_template, {
    req(input$kt_pilih_template)
    teks_template_tersimpan[[input$kt_pilih_template]] <- input$kt_teks_template
  }, ignoreInit = TRUE)
  
  observeEvent(input$btn_import_pdf_kontak, {
    req(input$file_pdf_kontak)
    teks_halaman <- pdf_text(input$file_pdf_kontak$datapath)
    semua_baris  <- trimws(unlist(strsplit(teks_halaman, "\n")))
    semua_baris  <- semua_baris[semua_baris != ""]
    idx_sbg <- which(str_detect(semua_baris, "\\b\\d{14,18}\\b"))
    hasil_list <- list()
    for (k in seq_along(idx_sbg)) {
      start_i <- idx_sbg[k]
      end_i   <- if (k < length(idx_sbg)) idx_sbg[k + 1] - 1 else min(length(semua_baris), start_i + 5)
      blok_baris <- semua_baris[start_i:end_i]
      stop_footer <- which(str_detect(blok_baris, "^TOTAL\\b|Diperiksa Tanggal|Page \\d+ of"))
      if (length(stop_footer) > 0) blok_baris <- blok_baris[seq_len(stop_footer[1] - 1)]
      no_sbg <- str_extract(blok_baris[1], "\\b\\d{14,18}\\b")
      hps <- ekstrak_dua_hp(paste(blok_baris, collapse = " "), no_sbg)
      b1_sisa <- sub("^[A-Z0-9]{1,3}\\s*-\\s*[A-Z]{1,4}\\s+", "", sub(paste0(".*", no_sbg, "\\s*"), "", blok_baris[1]))
      nama_full <- trimws(gsub("[^A-Za-z.,'\\s]", "", str_split(b1_sisa, "\\s+(?:\\+?62|0)?8\\d{7,}|\\s+\\d{2}-\\d{2}-\\d{4}")[[1]][1]))
      if (is.na(nama_full) || nama_full == "") nama_full <- "-"
      hasil_list[[length(hasil_list) + 1]] <- data.frame(
        id_kontak = paste0(no_sbg, "-", gsub(" ", "", input$kt_kategori_pdf)),
        no_sbg = as.character(no_sbg), nama = toupper(nama_full),
        no_hp_1 = hps[1], no_hp_2 = hps[2], kategori = input$kt_kategori_pdf,
        status_kontak = "BELUM DIHUBUNGI", tgl_input = format(Sys.Date(), "%Y-%m-%d"),
        stringsAsFactors = FALSE
      )
    }
    df_baru <- bind_rows(hasil_list) %>% distinct(id_kontak, .keep_all = TRUE)
    if (nrow(df_baru) == 0) {
      showNotification("Tidak ditemukan nomor SBG di file PDF tersebut.", type = "warning")
      return()
    }
    kt <- bind_rows(df_baru, db_kontak()) %>% distinct(id_kontak, .keep_all = TRUE)
    db_kontak(kt)
    sync_kontak_to_gsheet(kt)
    showNotification(paste(nrow(df_baru), "nasabah diekstrak."), type = "message")
  })
  
  observeEvent(input$btn_tarik_pralelang_kontak, {
    df_pra <- data_tab1_barang() %>% distinct(no_akad, .keep_all = TRUE)
    if (nrow(df_pra) == 0) {
      showNotification("Belum ada data di Tab 1.", type = "warning")
      return()
    }
    df_baru <- data.frame(
      id_kontak = paste0(df_pra$no_akad, "-AKANDILELANG"),
      no_sbg = as.character(df_pra$no_akad), nama = toupper(df_pra$nama),
      no_hp_1 = "", no_hp_2 = "", kategori = "AKAN DILELANG",
      status_kontak = "BELUM DIHUBUNGI", tgl_input = format(Sys.Date(), "%Y-%m-%d"),
      stringsAsFactors = FALSE
    )
    kt <- bind_rows(df_baru, db_kontak()) %>% distinct(id_kontak, .keep_all = TRUE)
    db_kontak(kt)
    sync_kontak_to_gsheet(kt)
    showNotification(paste(nrow(df_baru), "akad ditambahkan ke AKAN DILELANG."), type = "message")
  })
  
  observeEvent(input$btn_simpan_kontak_manual, {
    req(nzchar(trimws(input$kt_sbg)))
    sbg_clean <- trimws(input$kt_sbg)
    baris <- data.frame(
      id_kontak = paste0(sbg_clean, "-", gsub(" ", "", input$kt_kategori_manual)),
      no_sbg = sbg_clean,
      nama = ifelse(trimws(input$kt_nama) == "", "-", toupper(trimws(input$kt_nama))),
      no_hp_1 = normalisasi_hp(input$kt_hp_1), no_hp_2 = normalisasi_hp(input$kt_hp_2),
      kategori = input$kt_kategori_manual, status_kontak = "BELUM DIHUBUNGI",
      tgl_input = format(Sys.Date(), "%Y-%m-%d"), stringsAsFactors = FALSE
    )
    kt <- bind_rows(baris, db_kontak()) %>% distinct(id_kontak, .keep_all = TRUE)
    db_kontak(kt)
    sync_kontak_to_gsheet(kt)
    updateTextInput(session, "kt_sbg", value = "")
    updateTextInput(session, "kt_nama", value = "")
    updateTextInput(session, "kt_hp_1", value = "")
    updateTextInput(session, "kt_hp_2", value = "")
    showNotification("Kontak nasabah disimpan.", type = "message")
  })
  
  data_kontak_filtered <- reactive({
    df <- db_kontak() %>% distinct(id_kontak, .keep_all = TRUE)
    if (!is.null(input$filter_kt_kategori) && input$filter_kt_kategori != "SEMUA") df <- df %>% filter(kategori == input$filter_kt_kategori)
    if (!is.null(input$filter_kt_status) && input$filter_kt_status != "SEMUA") df <- df %>% filter(status_kontak == input$filter_kt_status)
    df
  })
  
  output$info_total_kontak <- renderText({
    df <- data_kontak_filtered()
    paste0("Menampilkan ", nrow(df), " nasabah (", sum(df$status_kontak == "BELUM DIHUBUNGI"), " belum dihubungi)")
  })
  
  output$tbl_kontak_nasabah <- renderDT({
    df <- data_kontak_filtered()
    if (nrow(df) == 0) return(datatable(data.frame(Info = "Belum ada data kontak nasabah."), rownames = FALSE))
    tombol_wa <- vapply(seq_len(nrow(df)), function(i) {
      hp1 <- df$no_hp_1[i]; hp2 <- df$no_hp_2[i]
      if ((is.na(hp1) || hp1 == "") && (is.na(hp2) || hp2 == "")) return("<span class='badge bg-secondary'>No HP Kosong</span>")
      tpl <- teks_template_tersimpan[[df$kategori[i]]]
      if (is.null(tpl)) tpl <- template_wa_default[["JATUH TEMPO"]]
      pesan_enc <- utils::URLencode(gsub("\\{SBG\\}", df$no_sbg[i], gsub("\\{NAMA\\}", df$nama[i], tpl)), reserved = TRUE)
      btns <- character(0)
      if (!is.na(hp1) && hp1 != "") btns <- c(btns, paste0("<a href='https://wa.me/", hp1, "?text=", pesan_enc, "' target='_blank' class='btn btn-success btn-sm me-1'>WA 1</a>"))
      if (!is.na(hp2) && hp2 != "") btns <- c(btns, paste0("<a href='https://wa.me/", hp2, "?text=", pesan_enc, "' target='_blank' class='btn btn-outline-success btn-sm'>WA 2</a>"))
      paste(btns, collapse = " ")
    }, character(1))
    datatable(
      df %>% mutate(aksi_wa = tombol_wa) %>% select(no_sbg, nama, no_hp_1, no_hp_2, kategori, status_kontak, tgl_input, aksi_wa),
      selection = "multiple", rownames = FALSE, escape = FALSE,
      colnames = c("No. SBG / Akad", "Nama Nasabah", "No. HP 1", "No. HP 2", "Kategori", "Status Kontak", "Tgl Input", "Aksi WhatsApp"),
      options = opsi_dt_biasa
    ) %>%
      formatStyle("kategori", backgroundColor = styleEqual(c("JATUH TEMPO", "AKAN DILELANG"), c("#fff3cd", "#f8d7da"))) %>%
      formatStyle("status_kontak", backgroundColor = styleEqual(c("BELUM DIHUBUNGI", "SUDAH DIHUBUNGI"), c("#e2e3e5", "#d1e7dd")))
  })
  
  proxy_kt <- dataTableProxy("tbl_kontak_nasabah")
  observeEvent(input$btn_pilih_semua_kt, { selectRows(proxy_kt, seq_len(nrow(data_kontak_filtered()))) })
  
  observeEvent(input$btn_tandai_sudah_wa, {
    idx <- input$tbl_kontak_nasabah_rows_selected; req(length(idx) > 0)
    terpilih <- data_kontak_filtered()[idx, ]
    kt <- db_kontak(); kt$status_kontak[kt$id_kontak %in% terpilih$id_kontak] <- "SUDAH DIHUBUNGI"
    db_kontak(kt); sync_kontak_to_gsheet(kt)
    showNotification(paste(length(idx), "nasabah ditandai SUDAH DIHUBUNGI."), type = "message")
  })
  
  observeEvent(input$btn_hapus_kontak, {
    idx <- input$tbl_kontak_nasabah_rows_selected; req(length(idx) > 0)
    terpilih <- data_kontak_filtered()[idx, ]
    kt <- db_kontak() %>% filter(!id_kontak %in% terpilih$id_kontak)
    db_kontak(kt); sync_kontak_to_gsheet(kt)
    showNotification(paste(nrow(terpilih), "data kontak dihapus."), type = "message")
  })
  
  output$dl_tab1 <- downloadHandler(filename = function() paste0("1_PraLelang_", gsub(" ", "_", periode_label()), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "PraLelang"); writeData(wb, "PraLelang", data_tab1_barang()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab2 <- downloadHandler(filename = function() paste0("2_HariH_", gsub(" ", "_", periode_label()), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "HariH"); writeData(wb, "HariH", data_hari_h_filtered()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab3 <- downloadHandler(filename = function() paste0("3_Rekap_", gsub(" ", "_", input$pilih_periode_rekap), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "Akad"); writeData(wb, "Akad", rekap_akad_periode_df()); addWorksheet(wb, "Barang"); writeData(wb, "Barang", data_periode_rekap()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab4 <- downloadHandler(filename = function() paste0("4_Produk_", gsub("[^A-Za-z0-9]", "_", input$pilih_produk_rekap), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "Ringkasan"); writeData(wb, "Ringkasan", summary_all_produk_df()); addWorksheet(wb, "Detail"); writeData(wb, "Detail", data_produk_filtered()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab5 <- downloadHandler(filename = function() paste0("5_Sisa_", format(Sys.Date(), "%Y%m%d"), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "Sisa"); writeData(wb, "Sisa", data_bank_sisa()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab6 <- downloadHandler(filename = function() paste0("6_Tombokan_", format(Sys.Date(), "%Y%m%d"), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "Tombokan"); writeData(wb, "Tombokan", data_tombokan()); saveWorkbook(wb, file, overwrite = TRUE) })
  output$dl_tab7 <- downloadHandler(filename = function() paste0("7_Kontak_", format(Sys.Date(), "%Y%m%d"), ".xlsx"),
                                    content = function(file) { wb <- createWorkbook(); addWorksheet(wb, "Kontak"); writeData(wb, "Kontak", data_kontak_filtered()); saveWorkbook(wb, file, overwrite = TRUE) })
}

shinyApp(ui = ui, server = server)