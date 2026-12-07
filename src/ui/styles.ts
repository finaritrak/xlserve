/**
 * Stylesheet of the calculator, injected once per document. Every rule is
 * scoped under `.sr` so the calculator can live inside another page.
 * @packageDocumentation
 */
export const CSS = `
.sr{--ink:#1c1b19;--muted:#6b6862;--line:#e4e1da;--paper:#fbfaf7;--card:#fff;--accent:#17694a;--accent-soft:#e7f2ec;--bad:#b3261e;--bad-soft:#fbeceb;
  font:15px/1.5 ui-sans-serif,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--ink);background:var(--paper);
  font-variant-numeric:tabular-nums;-webkit-font-smoothing:antialiased}
.sr *{box-sizing:border-box}
.sr-wrap{max-width:1080px;margin:0 auto;padding:32px 20px 48px}
.sr-head{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;margin-bottom:24px}
.sr-head h1{font-size:26px;line-height:1.2;margin:0;letter-spacing:-.01em;font-weight:650}
.sr-sub{color:var(--muted);font-size:13px;margin-top:4px}
.sr-time{font:12px ui-monospace,SFMono-Regular,Menlo,monospace;color:var(--muted)}
.sr-grid{display:grid;grid-template-columns:minmax(280px,380px) 1fr;gap:20px;align-items:start}
@media (max-width:760px){.sr-grid{grid-template-columns:1fr}}
.sr-card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 18px 8px}
.sr-card h2{font-size:12px;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin:0 0 12px;font-weight:600}
.sr-field{margin-bottom:14px}
.sr-label{display:flex;justify-content:space-between;align-items:baseline;gap:8px;font-size:13.5px;font-weight:550;margin-bottom:5px}
.sr-addr{font:11px ui-monospace,SFMono-Regular,Menlo,monospace;color:#a29e95;font-weight:400;white-space:nowrap}
.sr-control{display:flex;align-items:stretch;border:1px solid var(--line);border-radius:7px;background:#fff;overflow:hidden;transition:border-color .12s,box-shadow .12s}
.sr-control:focus-within{border-color:var(--accent);box-shadow:0 0 0 3px var(--accent-soft)}
.sr-control input,.sr-control select{flex:1;min-width:0;border:0;outline:0;background:transparent;font:inherit;padding:8px 10px;color:inherit}
.sr-control select{appearance:auto}
.sr-unit{display:flex;align-items:center;padding:0 10px;color:var(--muted);font-size:13px;background:#f6f5f1;border-left:1px solid var(--line)}
.sr-field.bad .sr-control{border-color:var(--bad)}
.sr-err{color:var(--bad);font-size:12.5px;margin-top:4px}
.sr-toggle{display:flex;align-items:center;gap:10px;cursor:pointer;font-size:14px}
.sr-toggle input{width:18px;height:18px;accent-color:var(--accent)}
.sr-out{display:flex;justify-content:space-between;align-items:baseline;gap:16px;padding:11px 0;border-top:1px solid var(--line)}
.sr-out:first-of-type{border-top:0}
.sr-out .k{font-size:14px}
.sr-out .k .sr-addr{display:block;margin-top:1px}
.sr-out .v{font-size:19px;font-weight:620;text-align:right;letter-spacing:-.01em;word-break:break-word}
.sr-out.err .v{color:var(--bad);font-size:15px}
.sr-out.text .v{font-size:15px;font-weight:500}
.sr-tables{margin-top:20px;display:grid;gap:20px}
.sr-table{overflow:auto;max-height:420px;border:1px solid var(--line);border-radius:8px;background:#fff}
.sr-table table{border-collapse:collapse;width:100%;font-size:13px}
.sr-table th,.sr-table td{padding:6px 10px;border-bottom:1px solid #f0eee9;text-align:right;white-space:nowrap}
.sr-table th{position:sticky;top:0;background:#f6f5f1;font-weight:600;color:var(--muted);text-align:right}
.sr-table td:first-child,.sr-table th:first-child{text-align:left}
.sr-api{margin-top:20px}
.sr-api pre{margin:0;background:#1d1f1e;color:#e9eee9;border-radius:8px;padding:14px 16px;font:12.5px/1.55 ui-monospace,SFMono-Regular,Menlo,monospace;overflow:auto;white-space:pre-wrap;word-break:break-all}
.sr-api .row{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;gap:10px}
.sr-btn{font:inherit;font-size:13px;border:1px solid var(--line);background:#fff;border-radius:6px;padding:5px 10px;cursor:pointer;color:var(--ink)}
.sr-btn:hover{border-color:var(--accent);color:var(--accent)}
.sr-foot{margin-top:28px;color:var(--muted);font-size:12px}
.sr-foot a{color:inherit}
.sr-empty{color:var(--muted);font-size:14px;padding:6px 0 14px}
`;
