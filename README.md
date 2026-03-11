# AI Quote Tool (Vue + Vite)

## Run

```bash
npm install
npm run dev
```

Open the URL shown in terminal (default `http://localhost:5173`).

## Implemented

- ChatGPT-style minimal UI (dark theme, mobile responsive)
- Parse materials from chat input (name, quantity, unit)
- Built-in sample unit-price matching (editable)
- Coze `stream_run` agent integration (streaming response)
- In-chat editable requirement form
- Live quote draft panel
- Quote calculation: subtotal, tax, total
- Export Excel quote
- Export PDF quote

## Agent Config

Fill in the right panel:

- `Token` (raw token, no `Bearer ` prefix)
- `Session ID`
- `Project ID`

Click `Save Config`. Values are stored in browser `localStorage`.

## Notes

- Price lookup is currently local mock data; can be replaced by backend API later.
- Build commands:

```bash
npm run build
npm run preview
```