# web-demo
web utk kyx

## Struktur
Tiap halaman punya folder sendiri: `index.html` untuk tampilan, `Code.gs` untuk backend Apps Script.
`index.html` di luar folder adalah kerangka menu.

| Folder | Code.gs di repo |
|---|---|
| `advertiser/` | belum |
| `dashboard/` | ada |
| `hostlive/` | belum |
| `kalender/` | ada |
| `kalkulator/` | tidak memakai server |
| `merge-laporan/` | tidak memakai server |
| `operasional/` | belum |
| `pengajuan/` | tidak memakai server |
| `produksi/` | belum |

## Memperbarui backend
Mengubah `Code.gs` di repo **tidak** otomatis mengubah Apps Script.
Salin isinya ke project Apps Script halaman tersebut, lalu **Deploy > Manage deployments > Edit > New version**.

Repo ini publik: jangan menulis password, token, atau API key di `Code.gs`. Simpan di **Script Properties**.
