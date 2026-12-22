# AIV Task

Pagina web del team AIV per vedere le proprie task, aggiornarne lo stato e proporne di nuove.

I dati restano nel Google Sheet **AIV | Task Management 2027**. La pagina non contiene dati né password: parla con l'Apps Script del foglio, che controlla il codice del team e legge e scrive con l'account del proprietario del foglio.

## Cosa fa

- **Le mie task**: le task assegnate a chi usa la pagina, divise in Scadute, Entro 7 giorni e Più avanti, con le caselle Iniziato / In progress / Concluso. Ogni spunta va subito nel foglio.
- **Proponi una task**: stessi campi del tab *Nuova task*. Il pulsante *Controlla* mostra i consigli dello script; la proposta finisce nel tab *Nuova task* e viene approvata dal menu **AIV Task → 2. Aggiungi le task pronte**.

## Come si entra

Si apre la pagina dal **link di invito** fissato su Discord:

```
https://accademiaitalianavideogiochi.github.io/aiv-task/#s=ID_DEPLOYMENT&c=CODICE_TEAM
```

- `ID_DEPLOYMENT` è la parte fra `/s/` e `/exec` dell'URL dell'app web di Apps Script.
- `CODICE_TEAM` è il valore della proprietà script `CODICE_TEAM`.

La pagina salva i due valori nel browser e li toglie dalla barra degli indirizzi. Al primo accesso chiede il nome della persona e lo ricorda.

## File

- `index.html`: tutta la pagina (HTML, CSS e JavaScript in un solo file).
- `apps-script/`: copia dei file dello script legato al foglio (`AIV_Task.gs`, `Web.gs`). La versione che gira è quella dentro il foglio: dopo ogni modifica qui, va incollata anche lì e ripubblicata con **Esegui il deployment → Gestisci deployment → Modifica → Nuova versione**.

## Aggiornare la pagina

Una modifica a `index.html` sul ramo `main` si pubblica da sola su GitHub Pages in un paio di minuti.
