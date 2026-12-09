#!/usr/bin/env python
"""Macht aus der Streamlit-App eine installierbare PWA.

AUFRUF: einmal je Deploy, NACH pip install, VOR dem Start:

    pip install -r requirements.txt && python install_pwa.py

WARUM DAS NOETIG IST
--------------------
Eine PWA braucht drei Dinge an Stellen, an die eine Streamlit-App von sich aus
nicht herankommt:

  1. Ein Manifest, das im <head> des Dokuments verlinkt ist. Streamlit liefert
     eine feste index.html aus; Komponenten laufen in einem iframe und kommen
     dort nicht heran.
  2. Einen Service Worker, der unter "/" ausgeliefert wird. Sein
     GELTUNGSBEREICH ist der Pfad, unter dem er liegt - ein Worker unter
     /app/static/ kontrolliert nur /app/static/ und damit nichts, was zaehlt.
  3. Die Apple-Zusaetze, die iOS braucht, um das Ding als App zu behandeln.

Gemessen (Streamlit 1.58): Das Paketverzeichnis static/ wird an der WURZEL
gemountet. Was dort liegt, erscheint unter "/". Damit ist 2. loesbar - aber nur,
indem Dateien in das installierte Paket gelegt werden. Genau das tut dieses
Skript.

DREI FALLEN, die hier schon eingebaut sind
------------------------------------------
* "manifest.json" ist BELEGT. Unter diesem Namen liegt Vites Build-Manifest
  (eine Asset-Landkarte, kein Web-App-Manifest). Wer sein Manifest so nennt,
  bekommt es nie zu sehen - der Browser laedt still das falsche JSON und die
  Installation scheitert ohne Fehlermeldung. Darum "pwa.webmanifest".

* Streamlit liefert alles unter "/" mit "immutable, max-age=31536000" aus. Ein
  Service Worker unter festem Namen waere ein Jahr lang nicht zu aktualisieren.
  Darum traegt er den Hash seines Inhalts im Namen: sw-<hash>.js. Aendert sich
  der Inhalt, aendert sich der Name, und die Registrierung im (nicht gecachten)
  HTML zeigt auf die neue Datei.

* index.html gehoert dem Paket und wird bei JEDEM Streamlit-Update
  ueberschrieben. Dieses Skript muss also bei jedem Deploy laufen. Findet es
  seinen Ankerpunkt nicht mehr, BRICHT ES AB - ein stilles Durchlaufen waere
  schlimmer, weil die App dann aussieht wie immer und die Installation
  wortlos fehlt.
"""

from __future__ import annotations

import hashlib
import io
import os
import re
import shutil
import sys

HIER = os.path.dirname(os.path.abspath(__file__))
QUELLE = os.path.join(HIER, "pwa")

# Anfang und Ende des eingefuegten Blocks. Sie machen den Lauf wiederholbar:
# Ein vorhandener Block wird ersetzt, nicht ein zweiter angehaengt.
MARKE_AUF = "<!-- pwa:anfang (install_pwa.py) -->"
MARKE_ZU = "<!-- pwa:ende -->"
# Bilder NICHT an der Wurzel / unter /app/static/ ausliefern (Jan 09.12.2026: "warum
# hat die App nur einen grauen Buchstaben?"): Streamlit 1.58 mit Starlette 1.x
# beantwortet PNG/JPEG/WebP ausserhalb von /static/ mit 500 (seine gzip-Zwischenschicht
# sendet den Antwortkopf nicht mehr) - das iPhone malt dann selbst einen Buchstaben.
# Unter /static/ wird die Schicht uebersprungen. Auf dem Server: <streamlit>/static/static/.
# Icons: static/pwa/<name> -> /static/ws-<name>; Kopffotos: static/hero/* -> /static/ws-hero/*
BILD_PFAD = "static"
BILD_MARKE = "/static/ws-apple-touch-icon.png"     # steht im aktuellen Block
# Der Ankerpunkt im Streamlit-<head>. Aendert Streamlit ihn, scheitert der Lauf
# sichtbar - siehe Modulkommentar.
ANKER = "<title>Streamlit</title>"


class PwaFehler(RuntimeError):
    """Etwas hat nicht geklappt.

    Eine eigene Ausnahme statt SystemExit, weil dieses Modul ZWEI Aufrufer hat:
    den Build-Schritt (dort soll ein Fehler den Deploy abbrechen) und die App
    selbst beim Start (dort darf ein Fehler die App NICHT umbringen - eine
    fehlende PWA ist ein Schoenheitsfehler, eine tote App nicht).
    """


def fehler(text: str) -> None:
    raise PwaFehler(text)


def ist_installiert() -> bool:
    """Steht der Block schon im <head>? Billige Pruefung fuer den App-Start."""
    try:
        index = os.path.join(streamlit_static(), "index.html")
        html = io.open(index, encoding="utf-8").read()
        return MARKE_AUF in html and BILD_MARKE in html
    except Exception:  # noqa: BLE001
        return False


def streamlit_static() -> str:
    try:
        import streamlit
    except ImportError:
        fehler("streamlit ist nicht installiert - laeuft das Skript vor pip?")
    pfad = os.path.join(os.path.dirname(streamlit.__file__), "static")
    if not os.path.isdir(pfad):
        fehler(f"Streamlits static/ nicht gefunden: {pfad}")
    return pfad


def kopf_block(sw_name: str) -> str:
    """Der Block, der in den <head> kommt.

    Die Registrierung UND die Installationsleiste stehen INLINE und nicht in
    eigenen Dateien: Alles unter "/" bekommt von Streamlit ein Jahr
    "immutable" - eine ausgelieferte JS-Datei waere also ein Jahr lang nicht zu
    aendern. index.html dagegen wird nie gecacht, inline ist hier also der
    Weg. Die Quelle bleibt trotzdem eine ordentliche Datei (pwa/install-ui.js),
    sie wird beim Einbau nur hineinkopiert.
    """
    teile = []
    for name in ("install-ui.js", "push-ui.js"):
        p = os.path.join(QUELLE, name)
        if not os.path.isfile(p):
            fehler(f"{p} fehlt")
        t = io.open(p, encoding="utf-8").read()
        # "</script>" im Quelltext wuerde den umgebenden <script>-Block beenden.
        # Kommt dort nicht vor, aber lieber geprueft als spaeter gesucht.
        if "</script" in t:
            fehler(f"{name} enthaelt '</script' - das zerlegt den <head>")
        teile.append(t)
    ui_text = "\n".join(teile)

    # Welche Sportarten ein Kopffoto HABEN - aus dem Ordner gelesen, nicht
    # aufgeschrieben. Eine Liste im Quelltext waere beim naechsten neuen Sport
    # still falsch; das Verzeichnis kann das nicht sein.
    #
    # Ohne diese Pruefung wuerde "?sport=unsinn" einen Download ins Leere
    # anstossen - harmlos, aber eine 404 in der Konsole jedes Besuchers, der
    # sich an der URL vertippt.
    hero_dir = os.path.join(HIER, "static", "hero")
    sportarten = sorted({
        n[:-len("-1920.webp")]
        for n in (os.listdir(hero_dir) if os.path.isdir(hero_dir) else [])
        if n.endswith("-1920.webp")
    })
    # Kopffotos sind aus (Jan 09.12.2026, siehe HERO_FOTO in der App): dann auch
    # nichts vorab laden - sonst holt jeder Besucher ein Bild, das nie erscheint.
    HERO_VORABLADEN = False
    if not HERO_VORABLADEN:
        sportarten = []
    elif not sportarten:
        sag("install_pwa: WARNUNG - keine Kopffotos gefunden, kein Vorabladen")
    sport_js = "[" + ",".join(f"'{s}'" for s in sportarten) + "]"

    return f"""{MARKE_AUF}
    <link rel="manifest" href="/pwa.webmanifest?v=2" />
    <meta name="theme-color" content="#02162b" />
    <meta name="apple-mobile-web-app-capable" content="yes" />
    <meta name="apple-mobile-web-app-status-bar-style" content="black" />
    <meta name="apple-mobile-web-app-title" content="WaterSessions" />
    <link rel="apple-touch-icon" href="/static/ws-apple-touch-icon.png" />
    <script>
      /* Kopffoto SOFORT anfordern, nicht erst wenn Streamlit laeuft.
       *
       * DAS PROBLEM: Das Foto haengt als CSS-Variable am Kopfbereich, und dieses
       * CSS entsteht im Python-Durchlauf. Der kann aber erst beginnen, wenn das
       * JavaScript-Buendel geladen, geparst und die WebSocket-Verbindung
       * aufgebaut ist. Bis dahin weiss der Browser nichts von dem Bild -
       * sichtbar als dunkelblauer Kasten, in den das Foto spaeter nachrutscht.
       * Jan hat es als "laedt den Header zweimal" beschrieben, und so sieht es
       * auch aus.
       *
       * HIER IM <head> faengt der Browser den Download an, waehrend er das
       * Buendel noch holt - also parallel statt hintereinander.
       *
       * DIESELBE REGEL WIE DER SERVER, nicht geraten: active_sport() liest
       * ausschliesslich ?sport= und faellt auf "windsurf" zurueck. Der Browser
       * kann die Sportart damit genauso bestimmen - keine Gefahr, das falsche
       * Bild zu holen.
       *
       * 640 px ist der Umschaltpunkt der Media Query im Kopfbereich; bei einer
       * anderen Zahl laedt das Handy die grosse Fassung VORAB und die kleine
       * danach - also beide.
       *
       * Faellt hier irgendetwas aus, passiert nichts Schlimmes: Dann holt das
       * CSS das Bild wie bisher, nur eben spaeter. Darum das try ohne Inhalt.
       */
      try {{
        var _ok = {sport_js};
        var _sp = new URLSearchParams(location.search).get('sport') || 'windsurf';
        if (_ok.indexOf(_sp) >= 0) {{
          var _br = (window.innerWidth <= 640) ? '960' : '1920';
          var _l = document.createElement('link');
          _l.rel = 'preload';
          _l.as = 'image';
          _l.type = 'image/webp';
          _l.href = '/static/ws-hero/' + _sp + '-' + _br + '.webp';
          document.head.appendChild(_l);
        }}
      }} catch (e) {{}}
    </script>
    <script>
      if ('serviceWorker' in navigator) {{
        window.addEventListener('load', function () {{
          navigator.serviceWorker.register('/{sw_name}', {{ scope: '/' }})
            .catch(function () {{ /* ohne Worker laeuft die App normal weiter */ }});
        }});
      }}
    </script>
    <script>
{ui_text}
    </script>
    {MARKE_ZU}
    """


def installieren(laut: bool = True) -> str:
    """Baut die PWA-Teile ein. Wirft PwaFehler, wenn etwas nicht stimmt.

    `laut=False` schaltet die Ausgabe ab - fuer den Aufruf aus der laufenden
    App, wo niemand ein Protokoll liest.
    """
    def sag(text: str) -> None:
        if laut:
            print(text)

    ziel = streamlit_static()
    index = os.path.join(ziel, "index.html")
    sag(f"install_pwa: Ziel {ziel}")

    # --- 1. Service Worker mit Inhalts-Hash im Namen ----------------------
    sw_quelle = os.path.join(QUELLE, "sw.js")
    if not os.path.isfile(sw_quelle):
        fehler(f"{sw_quelle} fehlt")
    sw_text = io.open(sw_quelle, encoding="utf-8").read()
    sw_hash = hashlib.sha256(sw_text.encode("utf-8")).hexdigest()[:10]
    sw_name = f"sw-{sw_hash}.js"

    # Alte Worker-Dateien entfernen, sonst bleibt bei jedem Deploy eine liegen.
    for alt in os.listdir(ziel):
        if re.fullmatch(r"sw-[0-9a-f]{10}\.js", alt) and alt != sw_name:
            os.remove(os.path.join(ziel, alt))
            sag(f"install_pwa: alter Worker entfernt: {alt}")
    io.open(os.path.join(ziel, sw_name), "w", encoding="utf-8").write(sw_text)
    sag(f"install_pwa: {sw_name} geschrieben")

    # --- 2. Manifest und Offline-Seite ------------------------------------
    for name in ("pwa.webmanifest", "offline.html"):
        q = os.path.join(QUELLE, name)
        if not os.path.isfile(q):
            fehler(f"{q} fehlt")
        shutil.copy2(q, os.path.join(ziel, name))
        sag(f"install_pwa: {name} kopiert")

    # --- 2b. Bilder nach /static/ (siehe BILD_PFAD) ------------------------
    bild_ziel = os.path.join(ziel, BILD_PFAD)
    os.makedirs(os.path.join(bild_ziel, "ws-hero"), exist_ok=True)
    icon_dir = os.path.join(HIER, "static", "pwa")
    for name in sorted(os.listdir(icon_dir)):
        if name.endswith(".png"):
            shutil.copy2(os.path.join(icon_dir, name), os.path.join(bild_ziel, "ws-" + name))
    hero_dir = os.path.join(HIER, "static", "hero")
    for name in sorted(os.listdir(hero_dir) if os.path.isdir(hero_dir) else []):
        if name.endswith(".webp"):
            shutil.copy2(os.path.join(hero_dir, name), os.path.join(bild_ziel, "ws-hero", name))
    sag("install_pwa: Icons und Kopffotos nach /static/ kopiert")

    # --- 3. index.html ergaenzen ------------------------------------------
    if not os.path.isfile(index):
        fehler(f"{index} fehlt")
    html = io.open(index, encoding="utf-8").read()

    # Wiederholbar: einen frueheren Block zuerst herausnehmen.
    vorher = html
    html = re.sub(re.escape(MARKE_AUF) + r".*?" + re.escape(MARKE_ZU),
                  "", html, flags=re.S)
    if html != vorher:
        sag("install_pwa: frueheren Block ersetzt")

    if ANKER not in html:
        fehler(
            f"Ankerpunkt {ANKER!r} steht nicht mehr in index.html. Streamlit hat "
            "seinen <head> geaendert - das Skript muss angepasst werden. Es "
            "bricht hier bewusst ab, statt eine App auszuliefern, die aussieht "
            "wie immer und sich nicht installieren laesst."
        )
    html = html.replace(ANKER, kopf_block(sw_name) + ANKER, 1)
    io.open(index, "w", encoding="utf-8", newline="").write(html)
    sag("install_pwa: index.html ergaenzt")

    # --- 4. Nachpruefen ----------------------------------------------------
    # Nicht "hat geklappt" behaupten, sondern nachsehen.
    neu = io.open(index, encoding="utf-8").read()
    pruef = [
        ('rel="manifest"', 'rel="manifest"' in neu),
        ("apple-touch-icon", BILD_MARKE in neu),
        ("Icon liegt unter /static/",
         os.path.isfile(os.path.join(ziel, BILD_PFAD, "ws-apple-touch-icon.png"))),
        (f"Registrierung auf /{sw_name}", f"/{sw_name}" in neu),
        ("Installationsleiste eingebettet", "ws-install-ask" in neu),
        ("Push-Leiste eingebettet", "ws-push-auth" in neu),
        ("genau EIN Block", neu.count(MARKE_AUF) == 1),
        (f"{sw_name} liegt da", os.path.isfile(os.path.join(ziel, sw_name))),
        ("pwa.webmanifest liegt da",
         os.path.isfile(os.path.join(ziel, "pwa.webmanifest"))),
        ("offline.html liegt da",
         os.path.isfile(os.path.join(ziel, "offline.html"))),
    ]
    for text, ok in pruef:
        sag(f"install_pwa:   {'OK  ' if ok else 'NEIN'} {text}")
    if not all(ok for _, ok in pruef):
        fehler("Nachpruefung fehlgeschlagen")
    sag("install_pwa: fertig")
    return sw_name


def main() -> None:
    """Aufruf von der Kommandozeile (Build-Schritt).

    Hier ist ein Fehler ein ABBRUCH: Der Deploy soll rot werden, statt
    stillschweigend eine App auszuliefern, die sich nicht installieren laesst.
    """
    try:
        installieren(laut=True)
    except PwaFehler as exc:
        print(f"install_pwa: FEHLER - {exc}", file=sys.stderr)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
