/*
 * Daftar akun default Accurate 5 — dihasilkan dari
 * data/default-accounts/Default Akun Ind.xls (sheet Lembar1).
 * Saldo default selalu 0 agar tersedia bersih setiap sesi.
 */
(function (root) {
  'use strict';
  root.ACCURATE_DEFAULT_ACCOUNTS = {
    "source": "Default Akun Ind.xls",
    "sheetName": "Lembar1",
    "accounts": [
      {
        "no": "1000",
        "name": "Kas & Bank",
        "type": "Kas/Bank",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1000.01",
        "name": "Kas kecil",
        "type": "Kas/Bank",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1000.02",
        "name": "Kas Besar",
        "type": "Kas/Bank",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1000.03",
        "name": "Bank",
        "type": "Kas/Bank",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1000.04",
        "name": "Kas Transfer(Post Silang)",
        "type": "Kas/Bank",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1001",
        "name": "Deposito",
        "type": "Kas/Bank",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1100",
        "name": "Piutang",
        "type": "Akun Piutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1100.02",
        "name": "Uang muka pembelian",
        "type": "Akun Piutang",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "110302",
        "name": "Account Receivable IDR",
        "type": "Akun Piutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "110402",
        "name": "Advance Purchase IDR",
        "type": "Akun Piutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1200",
        "name": "Persediaan Barang Dagang",
        "type": "Persediaan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1201",
        "name": "Barang Terkirim",
        "type": "Persediaan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1300",
        "name": "Perlengkapan",
        "type": "Aktiva Lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1400",
        "name": "Sewa Gedung Dibayar Dimuka",
        "type": "Aktiva Lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1500",
        "name": "Asuransi Dibayar Dimuka",
        "type": "Aktiva Lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1600",
        "name": "PPn Masukan",
        "type": "Aktiva Lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700",
        "name": "Aktiva Tetap",
        "type": "Aktiva Tetap",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700.01",
        "name": "Tanah",
        "type": "Aktiva Tetap",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700.02",
        "name": "Gedung",
        "type": "Aktiva Tetap",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700.03",
        "name": "Kendaraan",
        "type": "Aktiva Tetap",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700.04",
        "name": "Peralatan",
        "type": "Aktiva Tetap",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1700.05",
        "name": "Inventaris Kantor",
        "type": "Aktiva Tetap",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1710",
        "name": "Akumulasi Depresiasi Fixed Asset",
        "type": "Akumulasi Penyusutan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1710.01",
        "name": "Akumulasi Penyusutan Gedung",
        "type": "Akumulasi Penyusutan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1710.02",
        "name": "Akumulasi Penyusutan Kendaraan",
        "type": "Akumulasi Penyusutan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1710.03",
        "name": "Akumulasi Penyusutan Peralatan",
        "type": "Akumulasi Penyusutan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "1710.04",
        "name": "Akumulasi Penyusutan Inventaris Kantor",
        "type": "Akumulasi Penyusutan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "2000",
        "name": "Hutang",
        "type": "Akun Hutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "2000.02",
        "name": "Uang Muka Penjualan",
        "type": "Akun Hutang",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "2100",
        "name": "PPn Keluaran",
        "type": "Hutang lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "210102",
        "name": "Account Payable IDR",
        "type": "Akun Hutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "210202",
        "name": "Advance Sales IDR",
        "type": "Akun Hutang",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "2200",
        "name": "Hutang Pembelian Belum Ditagih",
        "type": "Hutang lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "2300",
        "name": "Hutang Jangka Panjang",
        "type": "Hutang lancar lainnya",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "3000",
        "name": "Modal",
        "type": "Ekuitas",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "310001",
        "name": "OPENING BALANCE EQUITY",
        "type": "Ekuitas",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "3200.02",
        "name": "Deviden",
        "type": "Ekuitas",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "320001",
        "name": "RETAINED EARNING",
        "type": "Ekuitas",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "4000",
        "name": "Pendapatan",
        "type": "Pendapatan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "4000.01",
        "name": "Penjualan",
        "type": "Pendapatan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "4000.02",
        "name": "Pendapatan Jasa",
        "type": "Pendapatan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "4000.03",
        "name": "Retur Penjualan",
        "type": "Pendapatan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "4000.04",
        "name": "Potongan Penjualan",
        "type": "Pendapatan",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "410104",
        "name": "Sales Term Discount IDR",
        "type": "Pendapatan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "5000",
        "name": "COGS",
        "type": "Harga Pokok Penjualan",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6000",
        "name": "BIAYA PEMASARAN UMUM & ADM",
        "type": "Beban",
        "level": 1,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6100",
        "name": "Biaya Pemasaran",
        "type": "Beban",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6101",
        "name": "Biaya Iklan",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6102",
        "name": "Biaya Komisi",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6104",
        "name": "Biaya Entertainment",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6199",
        "name": "Biaya Pemasaran Lainnya",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6300",
        "name": "Biaya Penyusutan & Amortisasi",
        "type": "Beban",
        "level": 2,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6300.01",
        "name": "Biaya Penyusutan Gedung",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6300.02",
        "name": "Biaya Penyusutan Kendaraan",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      },
      {
        "no": "6300.03",
        "name": "Biaya Penyusutan Peralatan",
        "type": "Beban",
        "level": 3,
        "openingBalanceCents": 0,
        "endingBalanceCents": 0
      }
    ]
  };
})(typeof window !== 'undefined' ? window : this);
