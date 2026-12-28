#import "@preview/invoice-pro:0.6.0": *
#import "@preview/spreet:0.2.0"

// Spalten im Blatt "Positionen" (A = 0, G = 6)
#let sp-lieferdatum = 0 // Datum
#let sp-ust = 1 // Prozent
#let sp-menge = 2
#let sp-einheit = 3
#let sp-text = 4
#let sp-herkunft = 5
#let sp-preis = 6 // Währung in EUR

#let einheiten = (
  "Stk": "H87",
  "h": "HUR",
  "kg": "KGM",
  "m": "MTR",
  "Psch": "LS",
  "Bund": "XBH",
  "10er Bund": "XBE",
  "Kiste": "XCR",
  "Kisten": "XCR",
  "Schale": "XPJ",
  "Schalen": "XPJ",
)

#let roh = spreet.decode(read("eingabe.xlsx", encoding: none))

// spreet 0.2.0 liefert Zahlen als float: alle Zellen in Text umwandeln
#let als-text(x) = if x == none { "" } else if type(x) == str { x } else {
  str(x).replace("\u{2212}", "-")
}
#let mappe = (:)
#for (blatt, zeilen) in roh {
  mappe.insert(blatt, zeilen.map(z => z.map(als-text)))
}

// Blätter "Rechnung", "Empfänger", "Absender": Spalte A = Feldname, Spalte B = Wert
#let lies(blatt) = {
  let daten = (:)
  for z in mappe.at(blatt) {
    if z.at(0).trim() != "" { daten.insert(z.at(0).trim(), z.at(1, default: "").trim()) }
  }
  daten
}
#let rechnung = lies("Rechnung")
#let empfaenger = lies("Empfänger")
#let absender = lies("Absender")

// Der Feldname muss nur so beginnen, z. B. "E-Mail (optional)"
#let feld(daten, name) = (
  daten.pairs()
    .filter(((k, v)) => k.starts-with(name))
    .map(((k, v)) => v)
    .at(0, default: "")
)

#let oder-none(s) = if s == "" { none } else { s }

// Excel-Datum (fortlaufende Zahl) oder Text TT.MM.JJJJ
#let datum(s) = {
  let t = s.trim().split(".")
  if t.len() == 3 {
    datetime(day: int(t.at(0)), month: int(t.at(1)), year: int(t.at(2)))
  } else {
    datetime(year: 1899, month: 12, day: 30) + duration(days: int(float(s)))
  }
}

#let email = feld(empfaenger, "E-Mail")
#let anzahl-positionen = mappe.at("Positionen").slice(1).filter(z => z.at(sp-text).trim() != "").len()

#let abs-name = feld(absender, "Name")
#let abs-mail = feld(absender, "E-Mail")
#let steuer-nr = feld(absender, "Steuer-Nr.")
#let ust-id = feld(absender, "USt-IdNr.")
#let zahlungsziel = feld(absender, "Zahlungsziel")

#let tel(nr) = link(
  "tel:" + nr.replace(regex("[^0-9+]"), "").replace(regex("^0"), "+49"),
  nr,
)

// Firmenkopf: leere optionale Felder entfallen
#let firmenkopf = {
  let abstand = "\u{a0}\u{a0}\u{a0}"
  let zeilen = ()
  let firma = feld(absender, "Firma")
  if firma != "" { zeilen.push([#firma.replace(" - ", abstand + "–" + abstand)]) }
  zeilen.push([#abs-name])
  zeilen.push([#feld(absender, "Straße"), #feld(absender, "PLZ Ort")])
  let fax = feld(absender, "Fax")
  if fax != "" { zeilen.push([Fax:~~#tel(fax)]) }
  let mobil = ("Mobil 1", "Mobil 2").map(n => feld(absender, n)).filter(n => n != "")
  if mobil.len() > 0 { zeilen.push([mobil:~~#mobil.map(tel).join([~~/~~])]) }
  if abs-mail != "" { zeilen.push([E-Mail:~~#link("mailto:" + abs-mail, abs-mail)]) }
  zeilen.join(linebreak())
}

#let herkunft-box(inhalt) = box(width: 18mm, align(center, inhalt))
#let zahl(s) = s.trim().replace(",", ".")

#show: invoice.with(
  zugferd: "en16931",
  zugferd-errors: "panic", // report oder panic
  validation: "strict",
  theme: theme.classic.with(
    layout: theme.layout.din-5008-b,
    theme.custom.fonts(
      body: ("Arial", "Libertinus Serif"),
      regulated: ("Arial", "Libertinus Serif"),
    ),
    theme.custom.page(body-top: 80mm),
    theme.custom.area("continuation",
      parts: ([#abs-name #h(1fr) Rechnung Nr.: #feld(rechnung, "Rechnungsnummer")],),
    ),
    theme.custom.area("footer",
      parts: ("company", "registration", "bank-account"),
      arrange: (columns: (1fr, 1fr, auto)),
    ),
    theme.custom.area("letterhead",
      arrange: (columns: (1fr,), align: center + top),
      parts: (firmenkopf,),
    ),
    // Abstand zwischen Absenderzeile und Empfänger
    theme.custom.area("address",
      gap: 2.5mm,
      arrange: (rows: (15mm, 27.5mm), align: (left + bottom, left + top)),
    ),
    theme.custom.title(show-place-date: false),
    theme.custom.area("references",
      parts: ("reference-list",),
      inset: (bottom: 1em),
    ),
    theme.custom.part("reference-list", (ctx, view) => align(right, {
      set text(size: 1em)
      grid(
        columns: (auto, auto),
        column-gutter: 1em,
        row-gutter: 0.55em,
        align: right,
        ..view.references.map(((k, v)) => (k, v)).flatten(),
      )
    })),
    theme.custom.items-table(
      zebra: (none, none),
      header-fill: none,
      row-rule: 0.5pt,
      row-inset: 0.3mm,
      column-order: ("quantity", "unit-price", "total-price"),
    ),
  ),
  locale: locale.de-de.with(
    locale.custom.line-items(
      quantity: [Menge#(sym.space.thin)/#(sym.space.thin)VE],
      description: [Artikelbezeichnung #h(1fr) #herkunft-box[Herkunft]],
    ),
    locale.custom.payment(
      text: (sum, deadline) => [Bitte überweisen Sie den Gesamtbetrag in Höhe von *#sum* #deadline auf das unten angegebene Konto.],
    ),
  ),
  sender: (
    name: abs-name,
    address: feld(absender, "Straße"),
    city: feld(absender, "PLZ Ort"),
    email: abs-mail,
    vat-id: oder-none(ust-id),   // Umsatzsteuer-Identifikationsnummer
    tax-nr: oder-none(steuer-nr), // Steuernummer
  ),
  recipient: (
    name: feld(empfaenger, "Name"),
    address: if feld(empfaenger, "Zusatz") == "" {
      feld(empfaenger, "Straße")
    } else {
      (feld(empfaenger, "Zusatz"), feld(empfaenger, "Straße"))
    },
    city: feld(empfaenger, "PLZ Ort"),
    email: email,
  ),
  references: (
    ..if email != "" {
      (("Kunden E-Mail:", link("mailto:" + email, email)),)
    },
    references.customer-nr(label: "Kunden Nr.:", value: feld(empfaenger, "Kundennummer")),
    ..if steuer-nr != "" { (references.tax-nr(label: "Steuer Nr.:"),) },
    references.invoice-date(label: "Rechnungsdatum:"),
    references.service-time(label: "Lieferung (" + str(anzahl-positionen) + " Positionen):"),
  ),
  subject: "Rechnung Nr.:",
  invoice-nr: feld(rechnung, "Rechnungsnummer"),
  date: datum(feld(rechnung, "Rechnungsdatum")),
)

#v(1em)
#line-items(show-column: (date: false))[
  #let pos = mappe.at("Positionen").slice(1).filter(z => z.at(sp-text).trim() != "")

  #for lieferdatum in pos.map(z => z.at(sp-lieferdatum).trim()).dedup().sorted(key: d => datum(d)) {
    let teil = pos.filter(z => z.at(sp-lieferdatum).trim() == lieferdatum)
    let tag = datum(lieferdatum).display("[day].[month].[year]")

    group("Lieferung vom " + tag, show-subtotal: false, {
      for z in teil {
        let satz = float(zahl(z.at(sp-ust)))
        if satz > 0 and satz < 1 { satz = satz * 100 }
        let einheit = z.at(sp-einheit).trim()
        item(
          [#z.at(sp-text) #h(1fr) #herkunft-box(text(weight: "regular", z.at(sp-herkunft)))],
          date: datum(lieferdatum),
          quantity: zahl(z.at(sp-menge)),
          unit: (
            display: if einheit.starts-with(regex("[0-9]")) { "× " + einheit } else { einheit },
            code: einheiten.at(einheit),
          ),
          price: zahl(z.at(sp-preis)),
          tax: tax.vat(calc.round(satz, digits: 2) * 1%),
          description: none,
        )
      }
    })
  }
]

#payment-terms(days: int(float(if zahlungsziel == "" { "14" } else { zahlungsziel })))

#bank-details(
  bank: oder-none(feld(absender, "Bank")),
  iban: feld(absender, "IBAN"),
  bic: oder-none(feld(absender, "BIC")),
  show-reference: true, // false blendet den Verwendungszweck im menschenlesbaren Teil des PDFs aus
)
#align(right)[Betrag erhalten: #box(width: 50mm, repeat[\_])]
