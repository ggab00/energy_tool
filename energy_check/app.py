"""
Confronto Forniture Energia - Efficientamento energetico (luce e gas)
Shiny for Python Application

Carichi l'Excel dei clienti e quello dei fornitori: il tool confronta i prezzi, segnala con un alert i clienti
per cui esiste un'offerta più conveniente, ordina le opportunità per priorità e mostra il backtesting
(quanto pagavano prima e quanto pagano ora).
"""

import asyncio
import os
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from faicons import icon_svg
from plotly.subplots import make_subplots
from shiny import App, reactive, render, ui
from shinywidgets import output_widget, render_widget

from core import (BT_LABELS, DEFAULT_CONSUMPTION, ESITO_LABELS, PRIORITA_LABELS, PRIORITA_RANK, alternatives_table,
                  backtest, backtest_table, compare, decimals_for, fmt_it, load_customers, load_suppliers,
                  prepare_customers, prepare_suppliers, results_workbook, sample_customers_raw, sample_suppliers_raw)
from core import offers_table as build_offers_table
from core import opportunities_table as build_opportunities_table
from core import results_table as build_results_table
from core.loader import COLUMN_LABELS, UNITS

APP_DIR = Path(__file__).parent

FONT = "-apple-system, BlinkMacSystemFont, Segoe UI, Inter, Roboto, Helvetica Neue, Arial, sans-serif"
COLOR_TIPO = {"LUCE": "#00B8F5", "GAS": "#483698"}
COLOR_PRICE_TYPE = {"FISSO": "#00338D", "VARIABILE": "#00B8F5"}
COLOR_ESITO = {"ALERT": "#F59E0B", "OK": "#16A34A", "ND": "#9AA4B2"}
COLOR_BT = {"PEGGIORATO": "#DC2626", "MIGLIORATO": "#16A34A", "INVARIATO": "#9AA4B2", "ND": "#D1D7E0"}
BADGE_CLASS = {"ALERT": "ATTENZIONE", "OK": "OK", "ND": "ND"}
PRIO_BADGE = {"ALTA": "KO", "MEDIA": "ATTENZIONE", "BASSA": "ND"}

KPI_COLORS = {
    "OK": ("#C6EFCE", "#006100"),
    "ATTENZIONE": ("#FFEB9C", "#9C5700"),
    "KO": ("#FFC7CE", "#9C0006"),
    "INFO": ("#E8EEF8", "#00338D"),
}

DISCLAIMER = ("Il confronto riguarda il prezzo unitario della materia prima (€/kWh luce, €/Smc gas); con l'opzione CCV "
              "si confronta il costo annuo stimato. Non include oneri, imposte né le condizioni contrattuali. "
              "Per i prezzi variabili il risultato dipende da indice e spread. Le cifre in euro sono stime: dove il file "
              "non riporta il consumo si usa quello ipotizzato nei parametri.")


# ==============================================================================
# COMPONENTI UI (stessi stili del Calibratore: classi di custom_styles.css)
# ==============================================================================

def kpi_box(value, label, status, icon_name):
    bg, fg = KPI_COLORS[status]
    return ui.div(
        {"class": "rcc-kpi-box", "style": f"background:{bg}; color:{fg};"},
        ui.div(icon_svg(icon_name), class_="rcc-kpi-icon"),
        ui.div(str(value), class_="rcc-kpi-count"),
        ui.div(label, class_="rcc-kpi-label"),
    )


def status_badge(label, cls):
    return ui.span(label, class_=f"rcc-badge rcc-badge-{cls}")


def empty_state(icon_name, title, text):
    return ui.div(
        {"class": "empty-state"},
        ui.div(icon_svg(icon_name), class_="empty-state-icon"),
        ui.div(title, class_="empty-state-title"),
        ui.div(text, class_="empty-state-text"),
    )


def alert_box(kind, icon_name, title, text):
    return ui.div(
        {"class": f"alert-banner alert-banner-{kind}"},
        ui.div(icon_svg(icon_name), class_="alert-banner-icon"),
        ui.div(ui.div(title, class_="alert-banner-title"), ui.div(text, class_="alert-banner-text")),
    )


WELCOME_MD = """
### Benvenuto in Confronto Forniture Energia

Lo strumento confronta i prezzi che pagano i tuoi clienti con le offerte dei fornitori, **ti avvisa quando
qualche fornitore ha un prezzo più basso** e ti mostra quanto pagavano prima e quanto pagano ora.

**Come si usa**

1. Carica il file **Clienti** (Excel): una riga per fornitura (luce e gas sono due righe) con
   *Luce/Gas, Nome, Cognome, Fisso/Variabile, Prezzo*. Le altre colonne sono facoltative ma sbloccano altre analisi:
   *CCV*, *Durata contratto in mesi* e *Mese prima fornitura* (scadenza del contratto),
   *Info*, e le colonne *Precedente* per il backtesting.
2. Carica il file **Fornitori** (Excel): una riga per offerta con *Luce/Gas, Fornitore, Fisso/Variabile, Prezzo*
   (facoltative: *Offerta, CCV, Durata, Erogazione, Info*).
3. Premi **Esegui confronto**: compare l'elenco dei clienti che possono migliorare l'offerta. Nelle schede trovi
   *Confronto e Alert*, *Opportunità* (con priorità), *Backtesting* e *Fornitori*.

Non hai i file sotto mano? Premi **Carica dati di esempio**.

Il confronto avviene a parità di commodity (luce con luce, gas con gas) e, se lo lasci attivo, di tipologia di prezzo
(fisso con fisso, variabile con variabile). I prezzi sono unitari: €/kWh per la luce, €/Smc per il gas.
"""


# ==============================================================================
# UI
# ==============================================================================

PRIO_CHOICES = {"ALTA": "Alta", "MEDIA": "Media", "BASSA": "Bassa"}

app_ui = ui.page_navbar(
    # -------------------------------------------------------------------------
    # Scheda 1: dati di input
    # -------------------------------------------------------------------------
    ui.nav_panel(
        ui.span(icon_svg("folder-open"), " Dati di Input"),
        ui.layout_sidebar(
            ui.sidebar(
                ui.h3(icon_svg("file-arrow-up"), " Caricamento file"),
                ui.input_file("customers_file", "1. Clienti (Excel o CSV)", accept=[".xlsx", ".xlsm", ".csv"],
                              multiple=False, button_label="Sfoglia...", placeholder="Nessun file selezionato"),
                ui.output_ui("customers_status"),
                ui.input_file("suppliers_file", "2. Fornitori (Excel o CSV)", accept=[".xlsx", ".xlsm", ".csv"],
                              multiple=False, button_label="Sfoglia...", placeholder="Nessun file selezionato"),
                ui.output_ui("suppliers_status"),
                ui.input_action_button("load_sample", ui.span(icon_svg("flask"), " Carica dati di esempio"),
                                       class_="btn-info w-100"),
                ui.input_action_button("clear_all", ui.span(icon_svg("trash-can"), " Svuota tutto"),
                                       class_="btn-danger w-100"),
                ui.hr(),
                ui.h3(icon_svg("sliders"), " Parametri di confronto"),
                ui.input_switch("same_type", "Confronta solo la stessa tipologia (fisso con fisso, variabile con variabile)",
                                value=True),
                ui.input_numeric("min_saving", "Soglia minima di risparmio (%)", value=0, min=0, max=100, step=0.5),
                ui.input_switch("include_ccv", "Includi la CCV (confronta il costo annuo stimato)", value=False),
                ui.input_select("ccv_unit", "La CCV è espressa in",
                                choices={"mese": "euro al mese", "anno": "euro all'anno"}),
                ui.p("Consumo annuo ipotizzato, usato dove il file clienti non lo riporta:", class_="energy-note"),
                ui.input_numeric("cons_luce", "Luce (kWh/anno)", value=DEFAULT_CONSUMPTION["LUCE"], min=0, step=100),
                ui.input_numeric("cons_gas", "Gas (Smc/anno)", value=DEFAULT_CONSUMPTION["GAS"], min=0, step=50),
                ui.hr(),
                ui.input_action_button("run_compare", ui.span(icon_svg("play"), " Esegui confronto"),
                                       class_="btn-primary btn-lg w-100"),
                width=350,
            ),
            ui.card(
                ui.card_header(ui.span(icon_svg("eye"), " Anteprima Dati")),
                ui.output_ui("preview_ui"),
            ),
        ),
        value="input",
    ),

    # -------------------------------------------------------------------------
    # Scheda 2: confronto e alert
    # -------------------------------------------------------------------------
    ui.nav_panel(
        ui.span(icon_svg("bell"), " Confronto e Alert"),
        ui.layout_sidebar(
            ui.sidebar(
                ui.h3(icon_svg("filter"), " Filtri"),
                ui.input_checkbox_group("f_tipo", "Tipo di fornitura", choices={"LUCE": "Luce", "GAS": "Gas"},
                                        selected=["LUCE", "GAS"]),
                ui.input_switch("f_only_alert", "Mostra solo i clienti con alert", value=False),
                ui.hr(),
                ui.h3(icon_svg("download"), " Esportazione"),
                ui.download_button("dl_results", ui.span(icon_svg("file-excel"), " Scarica risultati (Excel)"),
                                   class_="btn-success w-100"),
                width=300,
            ),
            ui.output_ui("alert_banner"),
            ui.output_ui("kpi_row"),
            ui.output_ui("charts_row"),
            ui.card(
                ui.card_header(ui.span(icon_svg("users"), " Dettaglio per cliente"),
                               ui.span("Seleziona una riga per vedere tutte le offerte più convenienti",
                                       class_="energy-note", style="margin:0;")),
                ui.output_data_frame("results_table"),
            ),
            ui.output_ui("alternatives_card"),
        ),
        value="confronto",
    ),

    # -------------------------------------------------------------------------
    # Scheda 3: opportunità (clienti che possono migliorare l'offerta)
    # -------------------------------------------------------------------------
    ui.nav_panel(
        ui.span(icon_svg("bullseye"), " Opportunità"),
        ui.layout_sidebar(
            ui.sidebar(
                ui.h3(icon_svg("sliders"), " Priorità"),
                ui.input_numeric("prio_high", "Priorità alta se il risparmio è almeno (%)", value=10, min=0, max=100,
                                 step=1),
                ui.input_numeric("prio_expiry", "... oppure se il contratto scade entro (mesi)", value=3, min=0,
                                 max=60, step=1),
                ui.p("I contratti già scaduti contano come in scadenza. Priorità media: risparmio dal 3%.",
                     class_="energy-note"),
                ui.hr(),
                ui.input_checkbox_group("f_prio", "Mostra priorità", choices=PRIO_CHOICES, selected=list(PRIO_CHOICES)),
                ui.hr(),
                ui.download_button("dl_results2", ui.span(icon_svg("file-excel"), " Scarica risultati (Excel)"),
                                   class_="btn-success w-100"),
                width=300,
            ),
            ui.output_ui("opp_body"),
        ),
        value="opportunita",
    ),

    # -------------------------------------------------------------------------
    # Scheda 4: backtesting
    # -------------------------------------------------------------------------
    ui.nav_panel(
        ui.span(icon_svg("clock-rotate-left"), " Backtesting"),
        ui.layout_sidebar(
            ui.sidebar(
                ui.h3(icon_svg("sliders"), " Grafico prezzi"),
                ui.input_select("bt_tipo", "Tipo di fornitura", choices={"LUCE": "Luce", "GAS": "Gas"}),
                ui.p("Costo annuo = prezzo x consumo + CCV x 12. Se la CCV manca vale 0.", class_="energy-note"),
                width=300,
            ),
            ui.output_ui("bt_body"),
        ),
        value="backtesting",
    ),

    # -------------------------------------------------------------------------
    # Scheda 5: fornitori
    # -------------------------------------------------------------------------
    ui.nav_panel(
        ui.span(icon_svg("building"), " Fornitori"),
        ui.layout_sidebar(
            ui.sidebar(
                ui.h3(icon_svg("sliders"), " Grafico"),
                ui.input_select("sup_tipo", "Tipo di fornitura", choices={"LUCE": "Luce", "GAS": "Gas"}),
                width=300,
            ),
            ui.card(
                ui.card_header(ui.span(icon_svg("chart-column"), " Prezzi offerti e prezzi dei clienti")),
                output_widget("supplier_chart"),
            ),
            ui.card(
                ui.card_header(ui.span(icon_svg("list"), " Offerte dei fornitori")),
                ui.output_data_frame("offers_table"),
            ),
        ),
        value="fornitori",
    ),

    ui.nav_spacer(),
    ui.nav_control(ui.output_ui("opp_pill")),
    ui.nav_control(
        ui.input_action_button("shutdown", ui.span(icon_svg("power-off"), " Chiudi"), class_="btn-shutdown")
    ),
    header=ui.TagList(
        ui.include_css(APP_DIR / "www" / "custom_styles.css"),
        ui.include_css(APP_DIR / "www" / "app_overrides.css"),
        ui.include_css(APP_DIR / "www" / "energy.css"),
        ui.tags.script("""
Shiny.addCustomMessageHandler('energy_shutdown', function(message) {
  var page = document.createElement('div');
  page.className = 'app-closed-page';
  page.innerHTML =
    '<h1>Confronto Forniture Energia chiuso</h1>' +
    '<p>Puoi chiudere questa scheda del browser.<br>Per riaprirlo usa Avvia_Confronto_Energia.bat.</p>';
  document.body.appendChild(page);
  document.documentElement.classList.add('app-closed');
});
Shiny.addCustomMessageHandler('energy_clear_files', function(message) {
  document.querySelectorAll('.shiny-input-container input[type=file]').forEach(function(el) {
    el.value = '';
    var box = el.closest('.shiny-input-container');
    var name = box.querySelector('input[type=text]');
    if (name) { name.value = ''; }
    var bar = box.querySelector('.shiny-file-input-progress');
    if (bar) { bar.style.visibility = 'hidden'; }
  });
});
"""),
        ui.tags.script("""
(function() {
  var overlay = null, label = null, timer = null, lastAction = '';
  function build() {
    overlay = document.createElement('div');
    overlay.className = 'app-busy';
    overlay.innerHTML =
      '<div class="app-busy-box">' +
      '<div class="app-busy-spinner"></div>' +
      '<div class="app-busy-title">Elaborazione in corso</div>' +
      '<div class="app-busy-label"></div>' +
      '</div>';
    document.body.appendChild(overlay);
    label = overlay.querySelector('.app-busy-label');
  }
  document.addEventListener('click', function(e) {
    var btn = e.target.closest('.action-button');
    if (btn) { lastAction = btn.textContent.trim(); }
  }, true);
  $(document).on('shiny:busy', function() {
    if (!overlay) { build(); }
    clearTimeout(timer);
    timer = setTimeout(function() {
      label.textContent = lastAction;
      overlay.classList.add('show');
    }, 400);
  });
  $(document).on('shiny:idle', function() {
    clearTimeout(timer);
    if (overlay) { overlay.classList.remove('show'); }
    lastAction = '';
  });
  // I grafici disegnati mentre la scheda è nascosta (o ancora in transizione) hanno larghezza sbagliata:
  // dopo ogni cambio scheda e a fine elaborazione li faccio ridimensionare, ripetendo per qualche secondo
  // perché alcuni widget finiscono di disegnarsi in ritardo.
  var resizeBurst = null;
  function burstResize() {
    clearTimeout(resizeBurst);
    [150, 600, 1200, 2000, 3200, 5000].forEach(function(ms) {
      setTimeout(function() {
        window.dispatchEvent(new Event('resize'));
        if (window.Plotly) {
          document.querySelectorAll('.js-plotly-plot').forEach(function(el) {
            try { if (el.offsetWidth > 0) { window.Plotly.Plots.resize(el); } } catch (e) { /* grafico in chiusura */ }
          });
        }
      }, ms);
    });
  }
  $(document).on('shown.bs.tab', burstResize);
  $(document).on('shiny:idle', burstResize);
})();
"""),
    ),
    title=ui.tags.span(
        ui.span(icon_svg("bolt"), class_="energy-logo"),
        ui.span(
            ui.span("Confronto Forniture Energia", class_="app-title-main"),
            ui.span("Efficientamento energetico · Luce e Gas", class_="app-title-sub"),
            class_="app-title",
        ),
    ),
    window_title="Confronto Forniture Energia",
    id="navbar",
)


# ==============================================================================
# FUNZIONI DI SUPPORTO PER GRAFICI E TABELLE
# ==============================================================================

def style_fig(fig, title, height=380):
    fig.update_layout(
        template="plotly_white", height=height, font=dict(family=FONT, size=13, color="#1A1F2C"),
        title=dict(text=title, font=dict(size=15)), separators=",.",
        legend=dict(orientation="h", y=-0.2), margin=dict(l=60, r=20, t=50, b=50),
    )
    return fig


def message_fig(text, title=""):
    fig = go.Figure()
    fig.add_annotation(text=text, showarrow=False, font=dict(size=14, color="#6B7382"), xref="paper", yref="paper",
                       x=0.5, y=0.5)
    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    return style_fig(fig, title, height=320)


def responsive(fig) -> go.FigureWidget:
    """Grafico che si adatta alla larghezza della scheda (anche se disegnato mentre era nascosta)"""
    widget = go.FigureWidget(fig)
    widget._config = {"responsive": True, "displaylogo": False}
    return widget


def display_table(df: pd.DataFrame) -> pd.DataFrame:
    """Copia per lo schermo con numeri in formato italiano (l'Excel esportato mantiene la precisione piena)"""
    out = df.copy()
    for col in out.select_dtypes("float").columns:
        d = decimals_for(col)
        out[col] = out[col].map(lambda v, d=d: "" if pd.isna(v) else fmt_it(v, d))
    return out


def drop_empty_cols(df: pd.DataFrame, keep=()) -> pd.DataFrame:
    """Toglie le colonne vuote (es. 'Info' se nessun cliente la compila)"""
    empty = [c for c in df.columns if c not in keep and (df[c].isna() | (df[c].astype(str) == "")).all()]
    return df.drop(columns=empty)


def tipo_label(tipo, tipo_prezzo):
    return f"{tipo.title()} {tipo_prezzo.lower()}"


def _num(value, default):
    return default if value is None or (isinstance(value, float) and np.isnan(value)) else float(value)


def opportunity_modal(cmp):
    """Popup con i clienti che possono migliorare l'offerta (i primi 10 per priorità e risparmio)"""
    d = cmp.customers[cmp.customers["ESITO"] == "ALERT"].copy()
    d["_rank"] = d["PRIORITA"].map(PRIORITA_RANK)
    d = d.sort_values(["_rank", "RISPARMIO_PCT"], ascending=[True, False])
    sm = cmp.summary
    rows = []
    for r in d.head(10).itertuples():
        offer = r.MIGLIOR_FORNITORE + (f" · {r.MIGLIORE_OFFERTA}" if r.MIGLIORE_OFFERTA else "")
        sub = tipo_label(r.TIPO, r.TIPO_PREZZO) + (f" · {r.INFO}" if r.INFO else "")
        rows.append(ui.tags.tr(
            ui.tags.td(status_badge(PRIORITA_LABELS[r.PRIORITA], PRIO_BADGE[r.PRIORITA])),
            ui.tags.td(ui.tags.strong(r.CLIENTE), ui.tags.div(sub, class_="opp-sub")),
            ui.tags.td(f"{fmt_it(r.PREZZO_ATTUALE, 4)} → {fmt_it(r.PREZZO_MIGLIORE, 4)} {r.UNITA}"),
            ui.tags.td(offer),
            ui.tags.td(f"-{fmt_it(r.RISPARMIO_PCT, 1)}%", class_="opp-pct"),
        ))
    saving = "" if np.isnan(sm["risparmio_annuo"]) else \
        f" Risparmio annuo stimato complessivo: {fmt_it(sm['risparmio_annuo'], 0)} €."
    more = len(d) - 10
    return ui.modal(
        ui.div(f"{sm['n_alta']} con priorità alta, {sm['n_media']} media, {sm['n_bassa']} bassa." + saving,
               class_="opp-modal-intro"),
        ui.div(ui.tags.table(
            ui.tags.thead(ui.tags.tr(*[ui.tags.th(h) for h in
                                       ("Priorità", "Cliente", "Prezzo attuale → migliore", "Miglior offerta", "Risparmio")])),
            ui.tags.tbody(*rows), class_="opp-modal-table"), class_="opp-modal-scroll"),
        ui.div("... e un altro cliente nella scheda Opportunità." if more == 1 else
               f"... e altri {more} clienti nella scheda Opportunità.", class_="opp-more") if more > 0 else None,
        title=ui.span(icon_svg("triangle-exclamation"), f" {sm['n_alert']} clienti possono migliorare l'offerta"),
        footer=ui.TagList(
            ui.input_action_button("modal_go_opp", ui.span(icon_svg("bullseye"), " Vai alle opportunità"),
                                   class_="btn-primary"),
            ui.modal_button("Chiudi")),
        size="l", easy_close=True,
    )


# ==============================================================================
# SERVER
# ==============================================================================

def server(input, output, session):
    rv_customers = reactive.Value(None)   # LoadResult
    rv_suppliers = reactive.Value(None)

    # -------------------------------------------------------------------------
    # Caricamento
    # -------------------------------------------------------------------------
    def _notify_load(kind, res):
        msg = f"{kind}: {len(res.data)} righe caricate"
        if len(res.issues):
            ui.notification_show(f"{msg}, {len(res.issues)} scartate (vedi scheda Controlli).",
                                 type="warning", duration=8)
        else:
            ui.notification_show(msg + ".", type="message", duration=4)

    @reactive.effect
    @reactive.event(input.customers_file)
    def _load_customers():
        f = input.customers_file()
        if not f:
            return
        try:
            res = load_customers(f[0]["datapath"], f[0]["name"])
        except Exception as e:  # file illeggibile o colonne mancanti: l'utente deve saperlo
            rv_customers.set(None)
            ui.notification_show(f"Clienti: {e}", type="error", duration=12)
            return
        rv_customers.set(res)
        _notify_load("Clienti", res)

    @reactive.effect
    @reactive.event(input.suppliers_file)
    def _load_suppliers():
        f = input.suppliers_file()
        if not f:
            return
        try:
            res = load_suppliers(f[0]["datapath"], f[0]["name"])
        except Exception as e:
            rv_suppliers.set(None)
            ui.notification_show(f"Fornitori: {e}", type="error", duration=12)
            return
        rv_suppliers.set(res)
        _notify_load("Fornitori", res)

    @reactive.effect
    @reactive.event(input.load_sample)
    async def _load_sample():
        rv_customers.set(prepare_customers(sample_customers_raw(), "Dati di esempio (clienti)"))
        rv_suppliers.set(prepare_suppliers(sample_suppliers_raw(), "Dati di esempio (fornitori)"))
        await session.send_custom_message("energy_clear_files", {})
        ui.notification_show("Dati di esempio caricati (nomi e prezzi di fantasia).", type="message", duration=5)

    @reactive.effect
    @reactive.event(input.clear_all)
    async def _clear_all():
        rv_customers.set(None)
        rv_suppliers.set(None)
        await session.send_custom_message("energy_clear_files", {})
        ui.notification_show("Dati svuotati: puoi caricare nuovi file.", type="message", duration=4)

    @reactive.effect
    @reactive.event(input.shutdown)
    async def _shutdown():
        await session.send_custom_message("energy_shutdown", {})
        asyncio.get_running_loop().call_later(0.5, os._exit, 0)

    # -------------------------------------------------------------------------
    # Confronto e backtest (si aggiornano da soli se cambiano file o parametri)
    # -------------------------------------------------------------------------
    @reactive.calc
    def comparison():
        c, s = rv_customers.get(), rv_suppliers.get()
        if c is None or s is None:
            return None
        return compare(
            c.data, s.data, same_price_type=bool(input.same_type()), min_saving_pct=_num(input.min_saving(), 0.0),
            include_ccv=bool(input.include_ccv()), ccv_per_month=input.ccv_unit() != "anno",
            default_consumption={"LUCE": _num(input.cons_luce(), 0.0), "GAS": _num(input.cons_gas(), 0.0)},
            priority_high_pct=_num(input.prio_high(), 10.0), expiry_months=_num(input.prio_expiry(), 3.0))

    @reactive.calc
    def bt():
        cmp = comparison()
        return None if cmp is None else backtest(cmp)

    # Stato che cambia solo quando cambia davvero (dati sì/no): i contenitori dei grafici dipendono da questo e non dal
    # confronto, così cambiando un parametro non vengono ricreati mentre i grafici si stanno aggiornando.
    has_results = reactive.Value(False)
    bt_state = reactive.Value("none")   # none | nodata | ok

    @reactive.effect
    def _track_state():
        has_results.set(comparison() is not None)
        b = bt()
        bt_state.set("none" if b is None else ("nodata" if b.summary["n_con_dati"] == 0 else "ok"))

    @reactive.effect
    @reactive.event(input.run_compare)
    def _run_compare():
        c, s = rv_customers.get(), rv_suppliers.get()
        if c is None or s is None:
            missing = " e ".join(n for n, v in (("clienti", c), ("fornitori", s)) if v is None)
            ui.notification_show(f"Carica prima il file dei {missing}.", type="warning", duration=6)
            return
        cmp = comparison()
        ui.update_navset("navbar", selected="confronto")
        if cmp.summary["n_alert"]:
            ui.modal_show(opportunity_modal(cmp))   # popup con i clienti migliorabili
        else:
            ui.notification_show("Nessun fornitore caricato ha un prezzo più basso di quello dei clienti.",
                                 type="message", duration=8)

    @reactive.effect
    @reactive.event(input.modal_go_opp, input.go_opp)
    def _go_opportunities():
        ui.modal_remove()
        ui.update_navset("navbar", selected="opportunita")

    @render.ui
    def opp_pill():
        """Indicatore sempre visibile in alto: quanti clienti possono migliorare l'offerta"""
        cmp = comparison()
        if cmp is None:
            return None
        n = cmp.summary["n_alert"]
        if n == 0:
            return ui.span(icon_svg("circle-check"), " Nessuna opportunità", class_="opp-pill opp-pill-ok")
        return ui.input_action_link(
            "go_opp", ui.span(icon_svg("bell"), f" {n} client{'e' if n == 1 else 'i'} migliorabil{'e' if n == 1 else 'i'}"),
            class_="opp-pill")

    # -------------------------------------------------------------------------
    # Scheda 1: stato file e anteprima
    # -------------------------------------------------------------------------
    def _status(res):
        if res is None:
            return None
        bad = len(res.issues)
        badge = status_badge(f"{bad} scartate", "ATTENZIONE") if bad else status_badge("OK", "OK")
        return ui.div(badge, f"{len(res.data)} di {res.n_rows} righe utilizzabili", class_="file-status")

    @render.ui
    def customers_status():
        return _status(rv_customers.get())

    @render.ui
    def suppliers_status():
        return _status(rv_suppliers.get())

    @render.ui
    def preview_ui():
        c, s = rv_customers.get(), rv_suppliers.get()
        if c is None and s is None:
            return ui.TagList(ui.markdown(WELCOME_MD))
        return ui.navset_tab(
            ui.nav_panel(f"Clienti ({len(c.data) if c else 0})",
                         ui.output_data_frame("customers_table") if c else
                         empty_state("users", "File clienti non caricato", "Carica il file dei clienti dalla barra laterale.")),
            ui.nav_panel(f"Fornitori ({len(s.data) if s else 0})",
                         ui.output_data_frame("suppliers_table") if s else
                         empty_state("building", "File fornitori non caricato", "Carica il file dei fornitori dalla barra laterale.")),
            ui.nav_panel("Controlli", ui.output_ui("checks_ui")),
        )

    @render.data_frame
    def customers_table():
        c = rv_customers.get()
        if c is None:
            return None
        d = c.data
        df = pd.DataFrame({
            "Riga": d["RIGA"], "Luce/Gas": d["TIPO"].str.title(), "Nome": d["NOME"], "Cognome": d["COGNOME"],
            "Info": d["INFO"], "Fisso/Variabile": d["TIPO_PREZZO"].str.title(), "Prezzo": d["PREZZO"],
            "Unità": d["TIPO"].map(UNITS), "CCV": d["CCV"], "Fornitore attuale": d["FORNITORE"],
            "Durata (mesi)": d["DURATA"],
            "Mese prima fornitura": d["MESE_INIZIO"].map(lambda v: "" if pd.isna(v) else f"{v:%m/%Y}"),
            "Scadenza contratto": d["SCADENZA"].map(lambda v: "" if pd.isna(v) else f"{v:%m/%Y}"),
            "Erogazione": d["EROGAZIONE"], "Consumo annuo": d["CONSUMO"],
            "Fisso/Var. precedente": d["TIPO_PREZZO_PREC"].str.title(), "Prezzo precedente": d["PREZZO_PREC"],
            "CCV precedente": d["CCV_PREC"], "Fornitore precedente": d["FORNITORE_PREC"],
        })
        df = drop_empty_cols(df, keep=("Prezzo",))
        return render.DataGrid(display_table(df), filters=False, width="100%")

    @render.data_frame
    def suppliers_table():
        s = rv_suppliers.get()
        if s is None:
            return None
        d = s.data
        df = pd.DataFrame({
            "Riga": d["RIGA"], "Luce/Gas": d["TIPO"].str.title(), "Fornitore": d["FORNITORE"], "Offerta": d["OFFERTA"],
            "Fisso/Variabile": d["TIPO_PREZZO"].str.title(), "Prezzo": d["PREZZO"], "Unità": d["TIPO"].map(UNITS),
            "CCV": d["CCV"], "Durata (mesi)": d["DURATA"], "Erogazione": d["EROGAZIONE"], "Info": d["INFO"],
        })
        return render.DataGrid(display_table(drop_empty_cols(df, keep=("Prezzo",))), filters=False, width="100%")

    @render.ui
    def checks_ui():
        blocks = []
        for name, res in (("Clienti", rv_customers.get()), ("Fornitori", rv_suppliers.get())):
            if res is None:
                continue
            mapping = ", ".join(f"«{src}» → {COLUMN_LABELS[k]}" for k, src in res.columns.items())
            where = f" (foglio «{res.sheet}»)" if res.sheet else ""
            blocks.append(ui.card(
                ui.card_header(ui.span(icon_svg("circle-check" if res.issues.empty else "triangle-exclamation"),
                                       f" {name}: {res.filename}{where}"),
                               status_badge("OK", "OK") if res.issues.empty
                               else status_badge(f"{len(res.issues)} righe scartate", "ATTENZIONE")),
                ui.p(f"{len(res.data)} righe utilizzabili su {res.n_rows}."),
                ui.p(ui.strong("Colonne riconosciute: "), mapping),
            ))
        issues = [r.issues for r in (rv_customers.get(), rv_suppliers.get()) if r is not None and len(r.issues)]
        if issues:
            blocks.append(ui.card(ui.card_header(ui.span(icon_svg("triangle-exclamation"), " Righe scartate")),
                                  ui.p("Correggi queste righe nel file e ricaricalo: finché non le sistemi non "
                                       "entrano nel confronto.", class_="energy-note"),
                                  ui.output_data_frame("issues_table")))
        return ui.TagList(*blocks) if blocks else empty_state("circle-check", "Nessun file caricato", "")

    @render.data_frame
    def issues_table():
        frames = [r.issues for r in (rv_customers.get(), rv_suppliers.get()) if r is not None and len(r.issues)]
        if not frames:
            return None
        return render.DataGrid(pd.concat(frames, ignore_index=True), filters=False, width="100%")

    # -------------------------------------------------------------------------
    # Scheda 2: alert, KPI, grafici, tabella
    # -------------------------------------------------------------------------
    @render.ui
    def alert_banner():
        cmp = comparison()
        if cmp is None:
            return ui.card(empty_state(
                "bell", "Nessun confronto disponibile",
                "Carica i file dei clienti e dei fornitori nella scheda «Dati di Input» e premi «Esegui confronto»."))
        sm = cmp.summary
        note = ui.div(DISCLAIMER, class_="energy-note")
        if sm["n"] == 0:
            return ui.TagList(alert_box("nd", "circle-question", "Nessun cliente da confrontare",
                                        "Il file dei clienti non contiene righe utilizzabili."), note)
        if sm["n_alert"] == 0:
            return ui.TagList(alert_box(
                "ok", "circle-check", "Nessun fornitore caricato ha un prezzo più basso",
                f"Su {sm['n']} clienti, {sm['n_ok']} hanno già un prezzo uguale o migliore delle offerte"
                + (f"; {sm['n_nd']} non sono confrontabili." if sm["n_nd"] else ".")), note)
        top = sm["top"]
        offer = top["MIGLIOR_FORNITORE"] + (f" ({top['MIGLIORE_OFFERTA']})" if top["MIGLIORE_OFFERTA"] else "")
        text = (f"Il maggior risparmio è per {top['CLIENTE']} ({tipo_label(top['TIPO'], top['TIPO_PREZZO'])}): "
                f"-{fmt_it(top['RISPARMIO_PCT'], 1)}% passando a {offer}, "
                f"da {fmt_it(top['PREZZO_ATTUALE'], 4)} a {fmt_it(top['PREZZO_MIGLIORE'], 4)} {top['UNITA']}.")
        return ui.TagList(alert_box(
            "warn", "triangle-exclamation",
            f"ATTENZIONE: {sm['n_alert']} clienti su {sm['n']} hanno un fornitore con un prezzo più basso", text), note)

    def _annual_kpi(sm):
        if np.isnan(sm["risparmio_annuo"]):
            return "n.d.", "Risparmio annuo (imposta i consumi ipotizzati)"
        label = "Risparmio annuo stimato"
        if sm["n_alert_consumo_ipotizzato"]:
            label += f" ({sm['n_alert_consumo_ipotizzato']} su consumo ipotizzato)"
        return f"{fmt_it(sm['risparmio_annuo'], 0)} €", label

    @render.ui
    def kpi_row():
        cmp = comparison()
        if cmp is None:
            return None
        sm = cmp.summary
        annual, annual_label = _annual_kpi(sm)
        return ui.layout_columns(
            kpi_box(sm["n"], "Clienti analizzati", "INFO", "users"),
            kpi_box(sm["n_alert"], "Con offerta più conveniente", "ATTENZIONE" if sm["n_alert"] else "OK", "bell"),
            kpi_box("-" if np.isnan(sm["risparmio_medio_pct"]) else f"{fmt_it(sm['risparmio_medio_pct'], 1)}%",
                    "Risparmio medio (clienti con alert)", "INFO", "percent"),
            kpi_box(annual, annual_label, "INFO", "piggy-bank"),
            col_widths=[3, 3, 3, 3],
        )

    @render.ui
    def charts_row():
        if not has_results():
            return None
        return ui.TagList(
            ui.layout_columns(
                ui.card(ui.card_header("Risparmio potenziale per cliente"), output_widget("chart_savings")),
                ui.card(ui.card_header("Esito del confronto"), output_widget("chart_outcome")),
                col_widths=[7, 5],
            ),
            ui.layout_columns(
                ui.card(ui.card_header("Prezzo attuale vs miglior prezzo offerto"),
                        ui.p("Sotto la linea tratteggiata il cliente può pagare meno.", class_="energy-note"),
                        output_widget("chart_scatter")),
                ui.card(ui.card_header("Quali fornitori battono più clienti"), output_widget("chart_competitive")),
                col_widths=[7, 5],
            ),
        )

    @render_widget
    def chart_savings():
        cmp = comparison()
        if cmp is None:
            return responsive(go.Figure())
        d = cmp.customers[cmp.customers["ESITO"] == "ALERT"].sort_values("RISPARMIO_PCT").tail(15)
        if d.empty:
            return responsive(message_fig("Nessun cliente con un'offerta più conveniente"))
        fig = go.Figure()
        for tipo in ("LUCE", "GAS"):
            t = d[d["TIPO"] == tipo]
            if t.empty:
                continue
            fig.add_bar(
                y=[f"{r.CLIENTE} · {tipo_label(r.TIPO, r.TIPO_PREZZO)}" for r in t.itertuples()],
                x=t["RISPARMIO_PCT"], orientation="h", name=tipo.title(), marker_color=COLOR_TIPO[tipo],
                text=[f"{fmt_it(p, 1)}%  {f}" for p, f in zip(t["RISPARMIO_PCT"], t["MIGLIOR_FORNITORE"])],
                textposition="outside", cliponaxis=False,
                customdata=np.stack([t["PREZZO_ATTUALE"].map(lambda v: fmt_it(v, 4)),
                                     t["PREZZO_MIGLIORE"].map(lambda v: fmt_it(v, 4)), t["UNITA"]], axis=-1),
                hovertemplate="%{y}<br>Risparmio: %{x:.1f}%<br>Prezzo attuale: %{customdata[0]} %{customdata[2]}"
                              "<br>Migliore offerta: %{customdata[1]} %{customdata[2]}<extra></extra>",
            )
        fig.update_xaxes(title="Risparmio rispetto al costo attuale (%)", ticksuffix="%", gridcolor="#E5E5E5",
                         range=[0, float(d["RISPARMIO_PCT"].max()) * 1.9])
        fig.update_yaxes(automargin=True)
        style_fig(fig, "", height=max(320, 70 + 34 * len(d)))
        fig.update_layout(title=None, barmode="relative", margin=dict(l=10, r=20, t=10, b=50))
        return responsive(fig)

    @render_widget
    def chart_outcome():
        cmp = comparison()
        if cmp is None:
            return responsive(go.Figure())
        c = cmp.customers
        if c.empty:
            return responsive(message_fig("Nessun cliente"))
        cats = (c[["TIPO", "TIPO_PREZZO"]].drop_duplicates().sort_values(["TIPO", "TIPO_PREZZO"]))
        labels = [tipo_label(t, p) for t, p in zip(cats["TIPO"], cats["TIPO_PREZZO"])]
        fig = go.Figure()
        for code in ("ALERT", "OK", "ND"):
            counts = [int(((c["TIPO"] == t) & (c["TIPO_PREZZO"] == p) & (c["ESITO"] == code)).sum())
                      for t, p in zip(cats["TIPO"], cats["TIPO_PREZZO"])]
            fig.add_bar(x=labels, y=counts, name=ESITO_LABELS[code], marker=dict(color=COLOR_ESITO[code],
                        line=dict(color="#FFFFFF", width=2)), text=[n or "" for n in counts], textposition="inside",
                        hovertemplate="%{x}<br>" + ESITO_LABELS[code] + ": %{y}<extra></extra>")
        fig.update_layout(barmode="stack", bargap=0.35)
        fig.update_yaxes(title="N. clienti", gridcolor="#E5E5E5", dtick=1)
        style_fig(fig, "", height=340)
        fig.update_layout(title=None, margin=dict(l=50, r=10, t=10, b=70), legend=dict(orientation="h", y=-0.25))
        return responsive(fig)

    @render_widget
    def chart_scatter():
        """Ogni punto è un cliente: prezzo attuale (x) contro il prezzo più basso offerto (y)"""
        cmp = comparison()
        if cmp is None:
            return responsive(go.Figure())
        c = cmp.customers
        c = c[c["PREZZO_ATTUALE"].notna() & c["PREZZO_MIN_CONFRONTABILE"].notna()]
        if c.empty:
            return responsive(message_fig("Nessun cliente confrontabile"))
        tipi = [t for t in ("LUCE", "GAS") if (c["TIPO"] == t).any()]
        fig = make_subplots(rows=1, cols=len(tipi), subplot_titles=[f"{t.title()} ({UNITS[t]})" for t in tipi],
                            horizontal_spacing=0.12)
        legend_done = set()
        for i, tipo in enumerate(tipi, start=1):
            d = c[c["TIPO"] == tipo]
            lo = float(min(d["PREZZO_ATTUALE"].min(), d["PREZZO_MIN_CONFRONTABILE"].min())) * 0.95
            hi = float(max(d["PREZZO_ATTUALE"].max(), d["PREZZO_MIN_CONFRONTABILE"].max())) * 1.05
            fig.add_scatter(x=[lo, hi], y=[lo, hi], mode="lines", line=dict(color="#9AA4B2", dash="dash", width=2),
                            showlegend=False, hoverinfo="skip", row=1, col=i)
            for code in ("ALERT", "OK"):
                dd = d[d["ESITO"] == code]
                if dd.empty:
                    continue
                fig.add_scatter(
                    x=dd["PREZZO_ATTUALE"], y=dd["PREZZO_MIN_CONFRONTABILE"], mode="markers",
                    name=ESITO_LABELS[code], legendgroup=code, showlegend=code not in legend_done,
                    marker=dict(size=13, color=COLOR_ESITO[code], line=dict(color="#FFFFFF", width=1.5)),
                    text=dd["CLIENTE"] + " · " + dd["TIPO_PREZZO"].str.lower(),
                    hovertemplate="%{text}<br>Prezzo attuale: %{x:.4f}<br>Miglior prezzo offerto: %{y:.4f}<extra></extra>",
                    row=1, col=i)
                legend_done.add(code)
            fig.update_xaxes(title_text="Prezzo attuale", range=[lo, hi], gridcolor="#E5E5E5", row=1, col=i)
            fig.update_yaxes(title_text="Miglior prezzo offerto", range=[lo, hi], gridcolor="#E5E5E5", row=1, col=i)
        style_fig(fig, "", height=370)
        fig.update_layout(title=None, margin=dict(l=60, r=10, t=40, b=70), legend=dict(orientation="h", y=-0.25))
        return responsive(fig)

    @render_widget
    def chart_competitive():
        cmp = comparison()
        if cmp is None:
            return responsive(go.Figure())
        d = cmp.customers[cmp.customers["ESITO"] == "ALERT"]
        if d.empty:
            return responsive(message_fig("Nessun cliente con un'offerta più conveniente"))
        g = d.groupby("MIGLIOR_FORNITORE").agg(n=("RIGA", "size"), annuo=("RISPARMIO_ANNUO", "sum")).sort_values("n")
        fig = go.Figure(go.Bar(
            y=g.index, x=g["n"], orientation="h", marker=dict(color="#00338D"), text=g["n"], textposition="outside",
            customdata=g["annuo"].map(lambda v: "n.d." if pd.isna(v) or v == 0 else f"{fmt_it(v, 0)} €"),
            hovertemplate="%{y}<br>Migliore per %{x} clienti<br>Risparmio annuo stimato: %{customdata}<extra></extra>"))
        fig.update_xaxes(title="Clienti per cui è l'offerta migliore", gridcolor="#E5E5E5", dtick=1,
                         range=[0, float(g["n"].max()) * 1.2])
        fig.update_yaxes(automargin=True)
        style_fig(fig, "", height=370)
        fig.update_layout(title=None, margin=dict(l=10, r=20, t=10, b=50))
        return responsive(fig)

    @reactive.calc
    def results_view():
        cmp = comparison()
        if cmp is None:
            return None
        c = cmp.customers
        c = c[c["TIPO"].isin(list(input.f_tipo() or []))]
        if input.f_only_alert():
            c = c[c["ESITO"] == "ALERT"]
        return c.reset_index(drop=True)

    @reactive.calc
    def results_df():
        cmp, view = comparison(), results_view()
        if cmp is None or view is None:
            return None
        full = build_results_table(cmp)
        return full[full["Riga"].isin(view["RIGA"])].reset_index(drop=True)

    @render.data_frame
    def results_table():
        df = results_df()
        if df is None:
            return None
        df = df.drop(columns=["Tipologia offerta", "Risparmio unitario", "Consumo annuo usato", "Consumo ipotizzato"])
        df = drop_empty_cols(df, keep=("Esito", "Prezzo attuale"))
        styles = [
            {"rows": list(df.index[df["Esito"] == ESITO_LABELS["ALERT"]]), "style": {"background-color": "#FFF8E1"}},
            {"rows": list(df.index[df["Esito"] == ESITO_LABELS["ND"]]), "style": {"color": "#6B7382"}},
        ]
        return render.DataGrid(display_table(df), selection_mode="row", filters=False, width="100%", styles=styles)

    @render.ui
    def alternatives_card():
        if comparison() is None:
            return None
        return ui.card(
            ui.card_header(ui.span(icon_svg("list-check"), " Offerte più convenienti per il cliente selezionato")),
            ui.output_ui("alt_hint"),
            ui.output_data_frame("alt_table"),
        )

    def _selected_row():
        df = results_df()
        sel = results_table.cell_selection()
        rows = () if not sel else sel.get("rows", ())
        if df is None or not rows or rows[0] >= len(df):
            return None
        return int(df.loc[rows[0], "Riga"])

    @render.ui
    def alt_hint():
        riga = _selected_row()
        if riga is None:
            return ui.p("Clicca su un cliente nella tabella qui sopra.", class_="energy-note")
        row = comparison().customers.query("RIGA == @riga").iloc[0]
        price = "prezzo non indicato" if pd.isna(row["PREZZO_ATTUALE"]) else \
            f"prezzo attuale {fmt_it(row['PREZZO_ATTUALE'], 4)} {row['UNITA']}"
        return ui.p(ui.strong(row["CLIENTE"]), f" · {tipo_label(row['TIPO'], row['TIPO_PREZZO'])} · {price} · ",
                    row["NOTE"])

    @render.data_frame
    def alt_table():
        riga = _selected_row()
        if riga is None:
            return None
        a = alternatives_table(comparison())
        a = a[a["Riga cliente"] == riga].drop(columns=["Riga cliente", "Cliente", "Tipo", "Prezzo attuale"])
        if a.empty:
            return None
        return render.DataGrid(display_table(drop_empty_cols(a.reset_index(drop=True))), filters=False, width="100%")

    # -------------------------------------------------------------------------
    # Scheda 3: opportunità
    # -------------------------------------------------------------------------
    @reactive.calc
    def opp_df():
        cmp = comparison()
        if cmp is None:
            return None
        o = build_opportunities_table(cmp)
        keep = [PRIORITA_LABELS[p] for p in (input.f_prio() or [])]
        return o[o["Priorità"].isin(keep)].reset_index(drop=True)

    @render.ui
    def opp_body():
        cmp = comparison()
        if cmp is None:
            return ui.card(empty_state(
                "bullseye", "Nessuna opportunità da mostrare",
                "Carica i file dei clienti e dei fornitori e premi «Esegui confronto»."))
        sm = cmp.summary
        if sm["n_alert"] == 0:
            return ui.TagList(alert_box("ok", "circle-check", "Nessun cliente può migliorare l'offerta",
                                        "Con i fornitori caricati e i parametri scelti nessuna offerta è più conveniente."))
        annual, annual_label = _annual_kpi(sm)
        high = f"{cmp.priority_high_pct:g}".replace(".", ",")
        months = f"{cmp.expiry_months:g}".replace(".", ",")
        banner = alert_box(
            "warn", "bullseye", f"{sm['n_alert']} clienti possono migliorare l'offerta",
            f"{sm['n_alta']} con priorità alta, {sm['n_media']} media, {sm['n_bassa']} bassa. "
            f"Alta: risparmio dal {high}% oppure contratto scaduto o in scadenza entro {months} mesi.")
        return ui.TagList(
            banner,
            ui.layout_columns(
                kpi_box(sm["n_alta"], "Priorità alta", "KO" if sm["n_alta"] else "OK", "triangle-exclamation"),
                kpi_box(sm["n_media"], "Priorità media", "ATTENZIONE" if sm["n_media"] else "OK", "bell"),
                kpi_box(sm["n_bassa"], "Priorità bassa", "INFO", "circle-question"),
                kpi_box(annual, annual_label, "INFO", "piggy-bank"),
                col_widths=[3, 3, 3, 3],
            ),
            ui.card(
                ui.card_header(ui.span(icon_svg("users"), " Clienti che possono migliorare l'offerta"),
                               ui.span("Ordinati per priorità e risparmio", class_="energy-note", style="margin:0;")),
                ui.output_data_frame("opp_table"),
            ),
            ui.div(DISCLAIMER, class_="energy-note"),
        )

    @render.data_frame
    def opp_table():
        df = opp_df()
        if df is None or df.empty:
            return None
        df = drop_empty_cols(df, keep=("Priorità",))
        styles = [
            {"rows": list(df.index[df["Priorità"] == PRIORITA_LABELS["ALTA"]]), "style": {"background-color": "#FDECEC"}},
            {"rows": list(df.index[df["Priorità"] == PRIORITA_LABELS["MEDIA"]]), "style": {"background-color": "#FFF8E1"}},
        ]
        return render.DataGrid(display_table(df), filters=False, width="100%", styles=styles)

    # -------------------------------------------------------------------------
    # Scheda 4: backtesting
    # -------------------------------------------------------------------------
    @render.ui
    def bt_body():
        state = bt_state()
        if state == "none":
            return ui.card(empty_state(
                "clock-rotate-left", "Nessun backtesting disponibile",
                "Carica i file dei clienti e dei fornitori e premi «Esegui confronto»."))
        if state == "nodata":
            return ui.card(empty_state(
                "clock-rotate-left", "Nel file clienti mancano i dati precedenti",
                "Compila le colonne «Prezzo Precedente» (e, se vuoi, «CCV Precedente», «Fornitore Precedente») "
                "per vedere cosa pagavano prima."))
        return ui.TagList(
            ui.output_ui("bt_kpis"),
            ui.output_ui("bt_note"),
            ui.layout_columns(
                ui.card(ui.card_header("Prima, ora e migliore offerta (prezzo unitario)"),
                        output_widget("chart_bt_prices")),
                ui.card(ui.card_header("Variazione prima → ora per cliente"), output_widget("chart_bt_change")),
                col_widths=[7, 5],
            ),
            ui.layout_columns(
                ui.card(ui.card_header("Clienti per fornitore: prima e ora"), output_widget("chart_bt_suppliers")),
                ui.card(ui.card_header("Esito del backtesting"), output_widget("chart_bt_outcome")),
                col_widths=[7, 5],
            ),
            ui.card(
                ui.card_header(ui.span(icon_svg("list"), " Dettaglio backtesting per cliente")),
                ui.output_data_frame("bt_table"),
            ),
        )

    @render.ui
    def bt_kpis():
        b = bt()
        if b is None:
            return None
        s = b.summary
        impact = s["impatto_annuo"]
        sign = "+" if impact > 0 else ""
        return ui.layout_columns(
            kpi_box(s["n_con_dati"], "Clienti con dati precedenti", "INFO", "clock-rotate-left"),
            kpi_box(s["n_peggiorati"], "Pagano di più di prima", "ATTENZIONE" if s["n_peggiorati"] else "OK",
                    "arrow-trend-up"),
            kpi_box(s["n_migliorati"], "Pagano meno di prima", "OK", "arrow-trend-down"),
            kpi_box(f"{sign}{fmt_it(impact, 0)} €", "Impatto annuo stimato rispetto a prima",
                    "ATTENZIONE" if impact > 0 else "OK", "euro-sign"),
            col_widths=[3, 3, 3, 3],
        )

    @render.ui
    def bt_note():
        b = bt()
        if b is None:
            return None
        s = b.summary
        note = ("Variazioni calcolate sul costo annuo stimato (prezzo x consumo + CCV x 12)."
                + (f" Per {s['n_consumo_ipotizzato']} clienti il consumo è ipotizzato." if s["n_consumo_ipotizzato"] else "")
                + f" {s['n_nd']} clienti senza prezzo precedente o attuale sono esclusi."
                + f" Hanno cambiato fornitore {s['n_cambi_fornitore']} clienti, tipologia di prezzo {s['n_cambi_tipologia']}.")
        return ui.div(note, class_="energy-note")

    @render_widget
    def chart_bt_prices():
        b = bt()
        if b is None:
            return responsive(go.Figure())
        tipo = input.bt_tipo()
        t = b.table[(b.table["TIPO"] == tipo) & b.table["PREZZO_PREC"].notna() & b.table["PREZZO_ATTUALE"].notna()]
        if t.empty:
            return responsive(message_fig(f"Nessun cliente {tipo.lower()} con prezzo precedente e attuale"))
        labels = [r.CLIENTE + (f"<br>{r.INFO}" if r.INFO else "") for r in t.itertuples()]
        fig = go.Figure()
        for name, col, color in (("Prima", "PREZZO_PREC", "#9AA4B2"), ("Ora", "PREZZO_ATTUALE", "#00338D"),
                                 ("Migliore offerta oggi", "PREZZO_MIGLIORE", "#00B8F5")):
            fig.add_bar(x=labels, y=t[col], name=name, marker=dict(color=color, line=dict(color="#FFFFFF", width=1.5)),
                        hovertemplate="%{x}<br>" + name + ": %{y:.4f} " + UNITS[tipo] + "<extra></extra>")
        fig.update_layout(barmode="group", bargap=0.25)
        fig.update_yaxes(title=f"Prezzo ({UNITS[tipo]})", gridcolor="#E5E5E5",
                         range=[0, float(t[["PREZZO_PREC", "PREZZO_ATTUALE"]].max().max()) * 1.15])
        style_fig(fig, "", height=380)
        fig.update_layout(title=None, margin=dict(l=60, r=10, t=10, b=90), legend=dict(orientation="h", y=-0.3))
        return responsive(fig)

    @render_widget
    def chart_bt_change():
        b = bt()
        if b is None:
            return responsive(go.Figure())
        t = b.table[b.table["ESITO_BT"] != "ND"].sort_values("VAR_RIF_PCT")
        if t.empty:
            return responsive(message_fig("Nessun cliente con dati precedenti"))
        fig = go.Figure(go.Bar(
            y=[f"{r.CLIENTE} · {r.TIPO.title()}" for r in t.itertuples()], x=t["VAR_RIF_PCT"], orientation="h",
            marker_color=[COLOR_BT[e] for e in t["ESITO_BT"]],
            text=[f"{'+' if v > 0 else ''}{fmt_it(v, 1)}%" for v in t["VAR_RIF_PCT"]], textposition="outside",
            cliponaxis=False, hovertemplate="%{y}<br>Variazione: %{x:.1f}%<extra></extra>"))
        span = max(abs(float(t["VAR_RIF_PCT"].min())), abs(float(t["VAR_RIF_PCT"].max())), 1.0)
        fig.update_xaxes(title="Variazione rispetto a prima (%)", ticksuffix="%", gridcolor="#E5E5E5",
                         range=[-span * 2.1, span * 1.7], zeroline=True, zerolinecolor="#1A1F2C")
        fig.update_yaxes(automargin=True)
        style_fig(fig, "", height=max(340, 80 + 30 * len(t)))
        fig.update_layout(title=None, margin=dict(l=10, r=20, t=10, b=50))
        return responsive(fig)

    @render_widget
    def chart_bt_suppliers():
        b = bt()
        if b is None:
            return responsive(go.Figure())
        t = b.table
        before = t.loc[t["FORNITORE_PREC"] != "", "FORNITORE_PREC"].value_counts()
        now = t.loc[t["FORNITORE_ATTUALE"] != "", "FORNITORE_ATTUALE"].value_counts()
        names = sorted(set(before.index) | set(now.index))
        if not names:
            return responsive(message_fig("Nessun fornitore indicato nel file clienti"))
        fig = go.Figure()
        for label, series, color in (("Prima", before, "#9AA4B2"), ("Ora", now, "#00338D")):
            fig.add_bar(x=names, y=[int(series.get(n, 0)) for n in names], name=label,
                        marker=dict(color=color, line=dict(color="#FFFFFF", width=1.5)),
                        text=[int(series.get(n, 0)) or "" for n in names], textposition="outside",
                        hovertemplate="%{x}<br>" + label + ": %{y} clienti<extra></extra>")
        fig.update_layout(barmode="group", bargap=0.3)
        fig.update_yaxes(title="N. forniture", gridcolor="#E5E5E5", dtick=1)
        style_fig(fig, "", height=340)
        fig.update_layout(title=None, margin=dict(l=50, r=10, t=10, b=70), legend=dict(orientation="h", y=-0.3))
        return responsive(fig)

    @render_widget
    def chart_bt_outcome():
        b = bt()
        if b is None:
            return responsive(go.Figure())
        counts = b.table["ESITO_BT"].value_counts()
        order = [k for k in ("PEGGIORATO", "INVARIATO", "MIGLIORATO", "ND") if counts.get(k, 0)]
        fig = go.Figure(go.Pie(
            labels=[BT_LABELS[k] for k in order], values=[int(counts[k]) for k in order], hole=0.55, sort=False,
            marker=dict(colors=[COLOR_BT[k] for k in order], line=dict(color="#FFFFFF", width=2)),
            textinfo="value", hovertemplate="%{label}: %{value} clienti (%{percent})<extra></extra>"))
        style_fig(fig, "", height=340)
        fig.update_layout(title=None, margin=dict(l=10, r=10, t=10, b=70), legend=dict(orientation="h", y=-0.1))
        return responsive(fig)

    @render.data_frame
    def bt_table():
        b = bt()
        if b is None:
            return None
        df = backtest_table(b)
        df = drop_empty_cols(df, keep=("Esito", "Prezzo precedente", "Prezzo attuale"))
        styles = [
            {"rows": list(df.index[df["Esito"] == BT_LABELS["PEGGIORATO"]]), "style": {"background-color": "#FDECEC"}},
            {"rows": list(df.index[df["Esito"] == BT_LABELS["MIGLIORATO"]]), "style": {"background-color": "#EAF7EE"}},
            {"rows": list(df.index[df["Esito"] == BT_LABELS["ND"]]), "style": {"color": "#6B7382"}},
        ]
        return render.DataGrid(display_table(df), filters=False, width="100%", styles=styles)

    # -------------------------------------------------------------------------
    # Scheda 5: fornitori
    # -------------------------------------------------------------------------
    @render_widget
    def supplier_chart():
        s = rv_suppliers.get()
        if s is None:
            return responsive(message_fig("Carica il file dei fornitori"))
        tipo = input.sup_tipo()
        d = s.data[s.data["TIPO"] == tipo].sort_values("PREZZO")
        if d.empty:
            return responsive(message_fig(f"Nessuna offerta {tipo.lower()} nel file dei fornitori"))
        d = d.assign(LABEL=[f"{r.FORNITORE}" + (f"<br>{r.OFFERTA}" if r.OFFERTA else "") for r in d.itertuples()])
        fig = go.Figure()
        for tp in ("FISSO", "VARIABILE"):
            t = d[d["TIPO_PREZZO"] == tp]
            if t.empty:
                continue
            fig.add_bar(x=t["LABEL"], y=t["PREZZO"], name=f"Offerta {tp.lower()}",
                        marker=dict(color=COLOR_PRICE_TYPE[tp], line=dict(color="#FFFFFF", width=2)),
                        text=[fmt_it(v, 4) for v in t["PREZZO"]], textposition="outside",
                        hovertemplate="%{x}<br>" + f"{tp.title()}: " + "%{y:.4f} " + UNITS[tipo] + "<extra></extra>")
        c = rv_customers.get()
        if c is not None:
            cd = c.data[(c.data["TIPO"] == tipo) & c.data["PREZZO"].notna()]
            for tp in ("FISSO", "VARIABILE"):
                t = cd[cd["TIPO_PREZZO"] == tp]
                if t.empty:
                    continue
                mean = float(t["PREZZO"].mean())
                fig.add_hline(y=mean, line=dict(color=COLOR_PRICE_TYPE[tp], dash="dash", width=2))
                fig.add_scatter(x=[None], y=[None], mode="lines",
                                line=dict(color=COLOR_PRICE_TYPE[tp], dash="dash", width=2),
                                name=f"Prezzo medio clienti {tp.lower()}: {fmt_it(mean, 4)}")
        fig.update_layout(barmode="group", bargap=0.3)
        fig.update_yaxes(title=f"Prezzo ({UNITS[tipo]})", gridcolor="#E5E5E5",
                         range=[0, float(d["PREZZO"].max()) * 1.2])
        style_fig(fig, f"Offerte {tipo.lower()} ordinate per prezzo", height=420)
        fig.update_layout(margin=dict(l=60, r=20, t=60, b=80))
        return responsive(fig)

    @render.data_frame
    def offers_table():
        cmp = comparison()
        if cmp is not None:
            df = build_offers_table(cmp)
        else:
            s = rv_suppliers.get()
            if s is None:
                return None
            d = s.data
            df = pd.DataFrame({"Fornitore": d["FORNITORE"], "Offerta": d["OFFERTA"], "Tipo": d["TIPO"].str.title(),
                               "Tipologia prezzo": d["TIPO_PREZZO"].str.title(), "Prezzo": d["PREZZO"],
                               "Unità": d["TIPO"].map(UNITS), "CCV": d["CCV"], "Durata (mesi)": d["DURATA"],
                               "Erogazione": d["EROGAZIONE"], "Info": d["INFO"]})
        df = drop_empty_cols(df, keep=("Prezzo",)).sort_values(["Tipo", "Tipologia prezzo", "Prezzo"]).reset_index(drop=True)
        return render.DataGrid(display_table(df), filters=False, width="100%")

    # -------------------------------------------------------------------------
    # Download
    # -------------------------------------------------------------------------
    def _results_bytes():
        issues = [r.issues for r in (rv_customers.get(), rv_suppliers.get()) if r is not None and len(r.issues)]
        return results_workbook(comparison(), pd.concat(issues, ignore_index=True) if issues else None, bt())

    @render.download_button(filename=lambda: f"Confronto_Forniture_{datetime.now():%Y%m%d_%H%M}.xlsx")
    def dl_results():
        yield _results_bytes()

    @render.download_button(filename=lambda: f"Confronto_Forniture_{datetime.now():%Y%m%d_%H%M}.xlsx")
    def dl_results2():
        yield _results_bytes()


app = App(app_ui, server, static_assets=APP_DIR / "www")
