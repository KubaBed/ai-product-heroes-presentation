# Prezentacja AI_Product Heroes Meetup #2 Poznań

**Slug:** prezentacja-ai-meetup  
**Typ:** personal / speaking  
**Status:** active  
**Last worked:** 2026-04-14

---

## Co to jest

8-minutowa prelekcja na AI_Product Heroes Meetup #2 w Poznaniu (Brave AI Community).

**Tytuł:** "Jak stracić przyjaciół i zaoszczędzić 35 000 PLN, budując aplikacje z Claude i Lovable"

**Prelegent:** Jakub Bednarz, Co-Founder @ MMLC.pl & Vytal Poland

---

## Stack

- **Reveal.js 5.1** (CDN) — HTML presentation framework, 1920×1080, fragmenty na klik
- **DM Sans** (Google Fonts) — font zgodny z Figma templatem Brave AI Community
- **Python 3 http.server** — lokalny serwer statyczny (port 8765)
- Brak node_modules, brak buildu — czysty single-file HTML

---

## Struktura narracji (arc)

```
Hook → Akt 1 (35k PLN, co to było) → Akt 2 (dziś w weekend)
→ Akt 3 (pułapka: aplikacja do głosowania, obelgi od znajomych)
→ Lesson: mechanika > frontend
→ Bonus: top 5 zasobów
→ CTA / zamknięcie
```

---

## Slajdy

| # | Tytuł | Fragmenty |
|---|-------|-----------|
| 1 | TYTUŁ | — |
| 2 | 35 000 PLN | 4 (bullet reveal) |
| 3 | Wtedy vs Dziś | — |
| 4 | Stack weekendowy | — |
| 5 | Setup anegdoty (12 lat) | — |
| 6 | Aplikacja do głosowania | — |
| 7 | Reveal czatu | 4 (3 screenshoty + punchline) |
| 8 | Mechanika > Frontend | — |
| 9 | AI Slop | — |
| 10 | Top 5 zasobów | 5 (każdy osobno) |
| 11 | Zamknięcie + CTA | — |

---

## Pliki

```
Prezentacja na Ai meeting/
├── index.html              ← główna prezentacja (Reveal.js, single file)
├── .claude/
│   ├── launch.json         ← dev server config (python3 http.server :8765)
│   └── plans/              ← plan sesji
└── assets/
    ├── jakub-photo.jpg     ⏳ DO DODANIA
    ├── bdo-form.png        ⏳ DO DODANIA
    ├── voting-main.png     ⏳ DO DODANIA
    ├── voting-results.png  ⏳ DO DODANIA
    ├── chat-01.png         ⏳ DO DODANIA (reveal 1)
    ├── chat-02.png         ⏳ DO DODANIA (reveal 2)
    ├── chat-03.png         ⏳ DO DODANIA (reveal 3, punchline)
    └── qr-linkedin.png     ⏳ DO DODANIA
```

---

## Next Action

Wkleić screenshoty do `assets/`:
1. Zdjęcie Jakuba → `jakub-photo.jpg`
2. BDO formularz → `bdo-form.png`
3. Aplikacja głosowania (2 screenshoty) → `voting-main.png`, `voting-results.png`
4. Chat grupowy (3 etapy) → `chat-01.png`, `chat-02.png`, `chat-03.png`
5. QR LinkedIn → `qr-linkedin.png`

Opcjonalnie: eksport PDF przez `?print-pdf` w URL + drukowanie z Chrome.
