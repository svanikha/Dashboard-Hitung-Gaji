# Dashboard Hitung Gaji Trainer

Dashboard gaji trainer sesuai Memo KPI Trainer Sampit Big (Desember 2026).

- `index.html`: dashboard statis. File Excel diproses di browser pengguna dan tidak dikirim ke server.
- `Template_Gaji_Trainer_Des2026.xlsx`: template Excel untuk tim Finance (aturan KPI, target per area, input data, rincian gaji).
- `tools/build_template.py`: skrip pembuat template (`python3 tools/build_template.py out.xlsx template`).

## Deploy di Vercel

Import repo ini di Vercel. Framework Preset: **Other**, tanpa build command dan output directory. Setiap push ke `main` akan ter-deploy otomatis.
