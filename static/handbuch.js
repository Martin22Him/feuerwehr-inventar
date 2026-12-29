const suche = document.querySelector("#handbuch-suche");
const suchfeld = document.querySelector("#handbuch-suchfeld");
const leeren = document.querySelector("#handbuch-suche-leeren");
const ergebnis = document.querySelector("#handbuch-suchergebnis");
const inhalt = document.querySelector(".handbuch-inhalt");

function vereinheitlichen(text) {
    return text.toLowerCase()
        .replaceAll("ä", "ae").replaceAll("ö", "oe")
        .replaceAll("ü", "ue").replaceAll("ß", "ss")
        .normalize("NFD").replace(/\p{M}/gu, "");
}

const kapitel = [...document.querySelectorAll(".handbuch-kapitel")].map(abschnitt => {
    const titel = abschnitt.querySelector("h2").textContent;
    return {
        abschnitt,
        link: inhalt.querySelector(`a[href="#${abschnitt.id}"]`),
        anleitungen: [...abschnitt.querySelectorAll(".handbuch-anleitung")].map(anleitung => ({
            anleitung,
            suchtext: vereinheitlichen(`${titel} ${anleitung.dataset.suchbegriffe} ${anleitung.textContent}`),
        })),
    };
});

function filtern() {
    const begriffe = vereinheitlichen(suchfeld.value.trim()).split(/\s+/).filter(Boolean);
    let treffer = 0;
    for (const {abschnitt, link, anleitungen} of kapitel) {
        let sichtbar = 0;
        for (const {anleitung, suchtext} of anleitungen) {
            const passt = begriffe.every(begriff => suchtext.includes(begriff));
            anleitung.hidden = !passt;
            if (passt) sichtbar++;
        }
        abschnitt.hidden = link.hidden = sichtbar === 0;
        treffer += sichtbar;
    }

    inhalt.hidden = treffer === 0;
    leeren.hidden = suchfeld.value.length === 0;
    if (begriffe.length === 0) {
        ergebnis.textContent = "";
    } else if (treffer === 0) {
        ergebnis.textContent = "Keine Anleitung gefunden. Versuche es mit einem anderen Stichwort.";
    } else {
        ergebnis.textContent = treffer === 1 ? "1 Anleitung gefunden." : `${treffer} Anleitungen gefunden.`;
    }
}

suchfeld.addEventListener("input", filtern);
leeren.addEventListener("click", () => {
    suchfeld.value = "";
    filtern();
    suchfeld.focus();
});
suche.hidden = false;
filtern();
