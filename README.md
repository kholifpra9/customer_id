# Customer ID Hasher

Tool CLI buat nge-hash data customer dari semua file Excel di folder `files/` jadi satu file output dengan kolom `CustomerID` (MD5).

## Struktur Folder

```
customer-hasher/
├── index.js
├── package.json
├── README.md
├── files/        ← taruh semua file .xlsx di sini
└── output/       ← hasil otomatis masuk sini (customers_hashed.xlsx)
```

## Cara Install & Pakai

```bash
# 1. Install dependencies (sekali aja)
npm install

# 2. Taruh file .xlsx ke folder files/

# 3. Jalanin
node index.js
```

Langsung jalan otomatis — baca semua file di `files/`, gabung jadi satu, simpan ke `output/customers_hashed.xlsx`.

## Yang Dilakukan

- Baca semua `.xlsx` dari folder `files/`
- Ambil kolom `CustomerPhoneNumber`, `CustomerDisplayName`, `BillingAddress`
- Bersihin karakter aneh/spasi berlebih
- Hash ketiganya jadi `CustomerID` (MD5), taruh di kolom paling kiri
- Tambah kolom `SourceFile` biar tau asalnya dari file mana
- Gabung semua jadi satu file: `output/customers_hashed.xlsx`
