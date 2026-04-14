# NOTES — Prezentacja AI_Product Heroes

## 2026-04-14

### Co zrobiono

- Opracowano strukturę narracji: Problem → Możliwość → Pułapka → Rozwiązanie
- Pobrano design tokens z Figma (MCP): bg=#141313, font=DM Sans, green=#3DFFD0
- Zbudowano kompletną prezentację HTML z Reveal.js (11 slajdów, single file)
- Skonfigurowano .claude/launch.json z python3 http.server na porcie 8765
- Uruchomiono serwer dev przez preview_start

### Kluczowe decyzje

- **Reveal.js z CDN** zamiast buildu — zero zależności, otwierasz plik i działa
- **JS inject headera** — nie ma 11× duplikatu HTML, header wstrzykiwany do `.content-slide`
- **`data-fragment-index`** na slajdzie 7 (czat) i 10 (top 5) — pełna kontrola timingu na żywo
- **`onerror` na img** — graceful fallback do placeholderów, prezentacja działa bez assetów
- **Pixel heart SVG** jako `<symbol>` — jeden raz zdefiniowany, reused przez `<use href="#ph">`

### Teza centralna

> "Możesz dziś zbudować aplikację w weekend. Ale jeśli nie wiesz co budujesz — AI nie wyręczy cię z myślenia."

### Timing (8 min)

Slajdy 1-11 po ~40-45s każdy. Slajd 7 (czat) = ~60s z pauzami na śmiech.

### Do zrobienia przed eventem

- [ ] Wkleić wszystkie assety do `/assets/`
- [ ] Przetestować fullscreen (F) na ekranie konferencyjnym
- [ ] Opcjonalnie: eksport PDF backup (`?print-pdf` + Chrome drukuj)
