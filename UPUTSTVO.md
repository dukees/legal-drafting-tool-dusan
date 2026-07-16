# Uputstvo — lokalno pokretanje pa Streamlit Cloud

## 1. Struktura koju treba da imaš u repou

```
legal-drafting-tool-dusan/
├── app.py
├── requirements.txt
├── .gitignore
├── modeli/
│   ├── index.json
│   └── (569 .txt fajlova)
└── .streamlit/
    └── secrets.toml.example   ← samo primer, PRAVI secrets.toml se NE commituje
```

## 2. Priprema lokalno (na tvom računaru)

1. Kloniraj repo (ili preuzmi ova 4 fajla i dodaj ih u lokalnu kopiju repoa):
   ```
   git clone https://github.com/dukees/legal-drafting-tool-dusan.git
   cd legal-drafting-tool-dusan
   ```
2. Kopiraj folder `TUŽBE PARAGRAF` sa Drive-a (svih 569 `.txt` + `index.json`) u novi folder `modeli/` unutar repoa.
3. Napravi pravi `secrets.toml` (lokalno, van gita):
   ```
   mkdir .streamlit
   ```
   Zatim napravi fajl `.streamlit/secrets.toml` sa sadržajem:
   ```
   ANTHROPIC_API_KEY = "tvoj-pravi-api-kljuc"
   ```
   (`.gitignore` već sadrži ovaj fajl, tako da neće slučajno otići na GitHub.)
4. Instaliraj zavisnosti:
   ```
   pip install -r requirements.txt
   ```
5. Pokreni lokalno:
   ```
   streamlit run app.py
   ```
   Otvoriće se na `http://localhost:8501`. Testiraj ceo tok: unos → pretraga → izbor → draft → download Word-a.

## 3. Push na GitHub (kad lokalno radi kako treba)

```
git add app.py requirements.txt .gitignore modeli/ .streamlit/secrets.toml.example
git commit -m "Streamlit UI za retrieval + draft"
git push origin main
```

**Provera pre push-a:** `git status` ne sme da pokazuje `secrets.toml` (samo `secrets.toml.example`). Ako ga vidiš u listi — stani, nemoj push-ovati, javi mi.

## 4. Deploy na Streamlit Community Cloud

1. Idi na https://share.streamlit.io i uloguj se GitHub nalogom.
2. "Create app" → izaberi repo `dukees/legal-drafting-tool-dusan`, branch `main`, main file `app.py`.
3. Pre deploy-a (ili u "Advanced settings" → "Secrets"), unesi:
   ```
   ANTHROPIC_API_KEY = "tvoj-pravi-api-kljuc"
   ```
   Ovo je Cloud-ova verzija `secrets.toml` — unosi se kroz dashboard, ne kroz fajl u repou.
4. Deploy. Dobićeš javni URL tipa `legal-drafting-tool-dusan.streamlit.app`.

## Šta raditi ako nešto pukne

- **"index.json nije pronađen"** → folder `modeli/` nije stigao u repo (proveri da `.gitignore` slučajno ne ignoriše `.txt` fajlove).
- **Greška oko API ključa** → secrets nije podešen (lokalno u `.streamlit/secrets.toml`, na Cloud-u u dashboard-u).
- **Greška o nepostojećem modelu (`claude-sonnet-5` / `claude-haiku-4-5-20251001`)** → proveri tačan naziv modela na docs.claude.com, moguće je da se stringovi menjaju.
- **Rangiranje se "odseče" (JSON error)** → opis je predugačak ili kompleksan; probaj kraći opis ili povećaj `max_tokens` u `faza2()` u app.py.
