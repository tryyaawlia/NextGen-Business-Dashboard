# NextGen Business Dashboard — A26-CS009

Dashboard interaktif untuk memantau indikator bisnis dan menganalisis data operasional NextGen. 

## Teknologi

| Komponen | Teknologi |
|---|---|
| Framework aplikasi | Streamlit |
| Visualisasi interaktif | Plotly |
| Visualisasi statistik/heatmap | Matplotlib dan Seaborn |
| Pengolahan data | Pandas dan NumPy |
| Pembacaan Dataset NextGen | OpenPyXL |

## Struktur folder

```text
NextGen-Project/
├── dashboard.py
├── data/
│   └── NextGen_Dataset.xlsx
├── .streamlit/
│   └── config.toml
├── Capstone_Project_NextGen_Dataset_A26_CS009.ipynb
├── .gitignore
├── README.md
├── requirements.txt
└── url.txt
```

## Instalasi dan menjalankan dashboard bisnis

Jalankan dari terminal pada folder project:

```bash
python -m pip install -r requirements.txt
python -m streamlit run dashboard.py
```

Dashboard lokal biasanya dapat diakses di `http://localhost:8501`.