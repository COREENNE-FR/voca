# Vocabulaire TOPIK — COREENNE.FR

Application web légère (sans compte) pour apprendre le vocabulaire coréen TOPIK 1급–6급 avec traductions françaises.

- `index.html` — l'application (flashcards, quiz, expressions, répétition espacée, classement)
- `data/1.json … 6.json` — copie locale du vocabulaire (secours si Google Sheets est inaccessible)
- `apps-script.gs` — API de classement (Google Apps Script, lié à la feuille Google Sheets)

Les données vivent dans la feuille Google Sheets publiée en CSV ; l'application la relit à chaque ouverture.

Source du vocabulaire : 국립국어원, *2017년 국제 통용 한국어 표준 교육과정 적용 연구(4단계)*.
