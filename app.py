from flask import Flask, render_template_string, request, send_file
import yfinance as yf
from yfinance.exceptions import YFRateLimitError
import pandas as pd
import time
from datetime import datetime
import traceback
import io




app = Flask(__name__)

# ── HTML Template (embedded so no templates/ folder is needed) ──────────────
HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>NQ Futures – Close Price Viewer</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <style>
    .table-scroll::-webkit-scrollbar { height: 6px; }
    .table-scroll::-webkit-scrollbar-track { background: #1e293b; }
    .table-scroll::-webkit-scrollbar-thumb { background: #4f6ef7; border-radius: 3px; }
    @keyframes fadeSlideIn {
      from { opacity: 0; transform: translateY(6px); }
      to   { opacity: 1; transform: translateY(0); }
    }
    .row-animate { animation: fadeSlideIn 0.25s ease forwards; }
  </style>
</head>

<body class="min-h-screen bg-gradient-to-br from-slate-900 via-slate-800 to-slate-900 text-slate-100 font-sans">

  <!-- Header -->
  <header class="border-b border-slate-700 bg-slate-900/70 backdrop-blur-sm sticky top-0 z-10">
    <div class="max-w-4xl mx-auto px-6 py-4 flex items-center gap-3">
      <div class="flex items-center justify-center w-9 h-9 rounded-lg bg-indigo-500 shadow-lg">
        <svg xmlns="http://www.w3.org/2000/svg" class="w-5 h-5 text-white" viewBox="0 0 24 24"
             fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/>
          <polyline points="16 7 22 7 22 13"/>
        </svg>
      </div>
      <div>
        <h1 class="text-lg font-bold leading-none tracking-tight">NQ Futures</h1>
        <p class="text-xs text-slate-400 mt-0.5">Nasdaq-100 E-mini – Close Price Viewer</p>
      </div>
    </div>
  </header>

  <!-- Main -->
  <main class="max-w-4xl mx-auto px-6 py-10 space-y-8">

    <!-- Form Card -->
    <section class="bg-slate-800 border border-slate-700 rounded-2xl p-6 shadow-xl">
      <h2 class="text-sm font-semibold uppercase tracking-widest text-indigo-400 mb-5">Query Parameters</h2>
      <form method="POST" action="/" class="flex flex-wrap gap-5 items-end">

        <!-- Timeframe -->
        <div class="flex flex-col gap-1.5 flex-1 min-w-[140px]">
          <label for="timeframe" class="text-xs font-medium text-slate-400 uppercase tracking-wider">Timeframe</label>
          <div class="relative">
            <select id="timeframe" name="timeframe"
                    class="w-full appearance-none bg-slate-900 border border-slate-600 rounded-lg px-4 py-2.5
                           text-sm text-slate-100 focus:outline-none focus:ring-2 focus:ring-indigo-500 cursor-pointer pr-8">
              <option value="15m" {% if timeframe == '15m' %}selected{% endif %}>15 Minutes</option>
              <option value="1h"  {% if timeframe == '1h'  %}selected{% endif %}>1 Hour</option>
              <option value="1d"  {% if timeframe == '1d'  %}selected{% endif %}>1 Day</option>
            </select>
            <svg class="absolute right-2.5 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400 pointer-events-none"
                 viewBox="0 0 20 20" fill="currentColor">
              <path fill-rule="evenodd"
                    d="M5.22 8.22a.75.75 0 0 1 1.06 0L10 11.94l3.72-3.72a.75.75 0 1 1 1.06 1.06l-4.25 4.25a.75.75
                       0 0 1-1.06 0L5.22 9.28a.75.75 0 0 1 0-1.06z" clip-rule="evenodd"/>
            </svg>
          </div>
        </div>

        <!-- Target Datetime -->
        <div class="flex flex-col gap-1.5 flex-1 min-w-[220px]">
          <label for="target_datetime" class="text-xs font-medium text-slate-400 uppercase tracking-wider">
            Target Date &amp; Time
            <span class="normal-case font-normal text-slate-500">(optional – defaults to now)</span>
          </label>
          <input type="datetime-local" id="target_datetime" name="target_datetime"
                 value="{{ target_input }}"
                 class="bg-slate-900 border border-slate-600 rounded-lg px-4 py-2.5 text-sm text-slate-100
                        focus:outline-none focus:ring-2 focus:ring-indigo-500 w-full [color-scheme:dark]" />
        </div>

        <!-- Checkbox: Include Date in Excel export -->
        <div class="flex items-center gap-2 self-end pb-2.5">
          <input type="checkbox" id="include_date" name="include_date" checked
                 class="w-4 h-4 rounded border-slate-600 bg-slate-900 text-indigo-500
                        focus:ring-indigo-500 focus:ring-offset-slate-800 cursor-pointer" />
          <label for="include_date" class="text-sm text-slate-300 cursor-pointer select-none whitespace-nowrap">
            Include Date &amp; Time column in
            <span class="text-emerald-400 font-semibold">Excel download</span>
          </label>
        </div>

        <!-- Submit -->
        <button type="submit"
                class="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-500 active:bg-indigo-700
                       text-white font-semibold text-sm px-6 py-2.5 rounded-lg shadow transition-colors
                       focus:outline-none focus:ring-2 focus:ring-indigo-400 focus:ring-offset-2
                       focus:ring-offset-slate-800 whitespace-nowrap">
          <svg xmlns="http://www.w3.org/2000/svg" class="w-4 h-4" viewBox="0 0 24 24"
               fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
            <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
          </svg>
          Get Data
        </button>

        <!-- Download Excel -->
        <button type="submit" formaction="/download"
                class="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 active:bg-emerald-700
                       text-white font-semibold text-sm px-6 py-2.5 rounded-lg shadow transition-colors
                       focus:outline-none focus:ring-2 focus:ring-emerald-400 focus:ring-offset-2
                       focus:ring-offset-slate-800 whitespace-nowrap">
          <svg xmlns="http://www.w3.org/2000/svg" class="w-4 h-4" viewBox="0 0 24 24"
               fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
            <polyline points="7 10 12 15 17 10"/>
            <line x1="12" y1="15" x2="12" y2="3"/>
          </svg>
          Download Excel
        </button>
      </form>
    </section>

    <!-- Error Banner -->
    {% if error %}
    <div class="flex gap-3 items-start bg-red-900/40 border border-red-600/50 rounded-xl px-5 py-4 text-sm text-red-300" role="alert">
      <svg class="w-5 h-5 shrink-0 mt-0.5 text-red-400" viewBox="0 0 24 24" fill="none"
           stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/>
        <line x1="12" y1="16" x2="12.01" y2="16"/>
      </svg>
      <div>
        <p class="font-semibold text-red-300 mb-1">Could not fetch data</p>
        <p class="text-red-400">{{ error }}</p>
      </div>
    </div>
    {% endif %}

    <!-- Results Table -->
    {% if table_data %}
    <section class="bg-slate-800 border border-slate-700 rounded-2xl shadow-xl overflow-hidden">
      <div class="flex items-center justify-between px-6 py-4 border-b border-slate-700">
        <div>
          <h2 class="font-semibold text-slate-100">Last {{ table_data|length }} Candles</h2>
          <p class="text-xs text-slate-400 mt-0.5">
            Ticker: <span class="text-indigo-400 font-mono">NQ=F</span>
            &nbsp;·&nbsp;
            Interval: <span class="text-indigo-400 font-mono">{{ timeframe }}</span>
          </p>
        </div>
        <span class="text-xs font-semibold bg-indigo-500/20 text-indigo-300 border border-indigo-500/30 px-3 py-1 rounded-full">
          {{ table_data|length }} rows
        </span>
      </div>

      <div class="table-scroll overflow-x-auto">
        <table class="w-full text-sm">
          <thead>
            <tr class="text-xs uppercase tracking-widest text-slate-400 bg-slate-900/60 border-b border-slate-700">
              <th class="text-left px-6 py-3 font-medium w-8"><span class="text-slate-600">#</span></th>
              <th class="text-left px-6 py-3 font-medium">Date &amp; Time</th>
              <th class="text-right px-6 py-3 font-medium">Close Price</th>
            </tr>
          </thead>
          <tbody>
            {% for row in table_data %}
            <tr class="row-animate border-b border-slate-700/50 hover:bg-slate-700/40 transition-colors duration-100"
                style="animation-delay: {{ loop.index0 * 8 }}ms">
              <td class="px-6 py-3 text-slate-600 text-xs">{{ loop.index }}</td>
              <td class="px-6 py-3 font-mono text-slate-300 text-xs tracking-wide">{{ row.datetime }}</td>
              <td class="px-6 py-3 text-right">
                <span class="font-mono font-semibold text-emerald-400">{{ row.close }}</span>
              </td>
            </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>

      <div class="px-6 py-3 bg-slate-900/40 border-t border-slate-700 text-xs text-slate-500 text-right">
        Data sourced from Yahoo Finance via yfinance · Prices in USD
      </div>
    </section>
    {% endif %}

    <!-- Empty State -->
    {% if not table_data and not error %}
    <div class="flex flex-col items-center justify-center py-20 text-center text-slate-500 space-y-3">
      <svg xmlns="http://www.w3.org/2000/svg" class="w-12 h-12 text-slate-700" viewBox="0 0 24 24"
           fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
        <rect x="3" y="3" width="18" height="18" rx="2" ry="2"/>
        <line x1="3" y1="9" x2="21" y2="9"/>
        <line x1="3" y1="15" x2="21" y2="15"/>
        <line x1="9" y1="3" x2="9" y2="21"/>
      </svg>
      <p class="font-medium">Select a timeframe and press <span class="text-indigo-400">Get Data</span></p>
      <p class="text-sm">The last 64 NQ=F candles will appear here.</p>
    </div>
    {% endif %}

  </main>

  <footer class="text-center text-xs text-slate-600 py-6 border-t border-slate-800 mt-4">
    Built with Flask &amp; yfinance · For educational purposes only. Not financial advice.
  </footer>
</body>
</html>"""



# ── Flask Routes ─────────────────────────────────────────────────────────────
# Map frontend timeframe values to yfinance period/interval pairs
TIMEFRAME_CONFIG = {
    "15m": {"interval": "15m", "period": "59d"},   # max 60 days for intraday
    "1h":  {"interval": "1h",  "period": "700d"},
    "1d":  {"interval": "1d",  "period": "2y"},
}

@app.route("/", methods=["GET", "POST"])
def index():
    table_data   = None
    error        = None
    timeframe    = "1h"
    target_input = ""

    if request.method == "POST":
        timeframe    = request.form.get("timeframe", "1h")
        target_input = request.form.get("target_datetime", "").strip()

        try:
            df = _fetch_df(timeframe, target_input)

            # Build list of dicts for the template
            table_data = [
                {
                    "datetime": idx.strftime("%Y-%m-%d %H:%M"),
                    "close":    f"{row['Close']:,.2f}",
                }
                for idx, row in df.iterrows()
            ]

        except Exception as exc:
            tb = traceback.format_exc()
            app.logger.error(tb)
            error = str(exc)

    return render_template_string(HTML,
        table_data=table_data,
        error=error,
        timeframe=timeframe,
        target_input=target_input,
    )


# ── Server-side cache: avoids hammering Yahoo on every click ─────────────────
# Structure: { "15m": (unix_timestamp, dataframe), ... }
_CACHE: dict = {}
CACHE_TTL = 90   # seconds – reuse data if fetched less than 90 s ago


# ── Shared helper: fetch & slice the dataframe ───────────────────────────────
def _fetch_df(timeframe: str, target_input: str) -> pd.DataFrame:
    cfg = TIMEFRAME_CONFIG.get(timeframe)
    if cfg is None:
        raise ValueError(f"Unknown timeframe: {timeframe}")

    now = time.time()
    cached = _CACHE.get(timeframe)

    # Use cached raw dataframe if still fresh
    if cached and (now - cached[0]) < CACHE_TTL:
        raw_df = cached[1].copy()
    else:
        # Fetch with retries — yf.download never raises; it returns empty on
        # rate-limit, so we must check emptiness inside the loop.
        raw_df = None
        for attempt in range(4):
            try:
                df_attempt = yf.download(
                    "NQ=F",
                    interval=cfg["interval"],
                    period=cfg["period"],
                    progress=False,
                    auto_adjust=True,
                )
            except YFRateLimitError:
                df_attempt = None
            except Exception:
                raise

            if df_attempt is not None and not df_attempt.empty:
                raw_df = df_attempt
                break

            # Empty = rate-limited or unavailable; wait and retry
            wait = 8 * (attempt + 1)   # 8 s, 16 s, 24 s, 32 s
            app.logger.warning(f"Yahoo rate-limited (attempt {attempt+1}), waiting {wait}s …")
            time.sleep(wait)

        if raw_df is None or raw_df.empty:
            raise ValueError(
                "Yahoo Finance is rate-limiting this server's IP address. "
                "Please wait 1–2 minutes and try again. "
                "Avoid clicking the button rapidly — each click costs a network request."
            )

        # Flatten MultiIndex columns (yf.download wraps in MultiIndex for 1 ticker)
        if isinstance(raw_df.columns, pd.MultiIndex):
            raw_df.columns = raw_df.columns.get_level_values(0)

        _CACHE[timeframe] = (now, raw_df.copy())

    # ── Process ──────────────────────────────────────────────────────────────
    df = raw_df[["Close"]].copy()
    df.index = pd.to_datetime(df.index)

    if df.index.tzinfo is not None:
        df.index = df.index.tz_convert("UTC").tz_localize(None)

    target_dt = (
        datetime.strptime(target_input, "%Y-%m-%dT%H:%M")
        if target_input else datetime.utcnow()
    )
    df = df[df.index <= target_dt]

    if df.empty:
        raise ValueError(
            f"No data found on or before {target_dt.strftime('%Y-%m-%d %H:%M')}. "
            "Try an earlier date or a different timeframe."
        )

    return df.tail(64)


@app.route("/download", methods=["POST"])
def download():
    timeframe    = request.form.get("timeframe", "1h")
    target_input = request.form.get("target_datetime", "").strip()
    include_date = request.form.get("include_date") == "on"   # checkbox

    try:
        df = _fetch_df(timeframe, target_input)

        # Build the export dataframe based on checkbox
        if include_date:
            export_df = df.reset_index()
            export_df.columns = ["Date & Time (UTC)", "Close Price"]
            export_df["Date & Time (UTC)"] = export_df["Date & Time (UTC)"].dt.strftime("%Y-%m-%d %H:%M")
        else:
            export_df = df.reset_index(drop=True)
            export_df.columns = ["Close Price"]

        # Write to an in-memory Excel file
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            export_df.to_excel(writer, index=False, sheet_name="NQ Futures")

            # Auto-size columns
            ws = writer.sheets["NQ Futures"]
            for col in ws.columns:
                max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
                ws.column_dimensions[col[0].column_letter].width = max_len + 4

        buf.seek(0)
        filename = f"NQ_futures_{timeframe}_{datetime.utcnow().strftime('%Y%m%d_%H%M')}.xlsx"
        return send_file(
            buf,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as exc:
        app.logger.error(traceback.format_exc())
        # On error redirect back to the main page with an error banner
        return render_template_string(HTML,
            table_data=None,
            error=str(exc),
            timeframe=timeframe,
            target_input=target_input,
        ), 400


if __name__ == "__main__":
    app.run(debug=True)
