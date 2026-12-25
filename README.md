# LLC Letter Maker

A one-file web page that writes company letters for Fujairah LLCs and single person companies. Choose the type of letter, tick what is changing, fill in the details, and download a finished Word file.

The page runs entirely in the browser. It has no server and works offline, and nothing typed into it is sent or saved.

## Use it

Download `index.html` and double-click it. There is nothing to install.

1. Choose the letter.
2. For an amendment, tick any mix of changes.
3. Fill in the boxes that appear. The letter builds beside the form as you type.
4. Click **Download Word file**. If details are missing, you get a draft with the gaps marked in yellow.

## Letters it makes

| Letter | Notes |
|---|---|
| Amendment | Any mix of trade name, activity, partners or shares, manager, manager's powers, financial year and profit distribution |
| New LLC | Arabic or English |
| New single person LLC | Arabic, or English and Arabic side by side |
| Single person company to LLC | |
| LLC to single person company | |
| Cancellation | |
| Update of an old contract | Moves it to Federal Law 32 of 2021 |
| Power of attorney | For truck drivers |

The page checks for missing details, ID number length and shares that do not add up to 100%.

## Limits

- **The wording has not been reviewed by a lawyer.** Read every letter before it is signed.
- Article numbers differ between older contracts. Check them against the client's own contract; the form lets you change them.
- It does not cover raising or reducing capital, translate names, or submit or sign anything.
- It allows up to 10 partners.

## Work on the code

You need [Node.js](https://nodejs.org) 20 or later. There are no packages to install.

```sh
npm run build    # rebuild index.html from src/
npm test         # check every letter type and all 190 amendment combinations
npm run check    # confirm index.html matches src/
```

`index.html` is generated. Change the files in `src/`, then run the build.

| Path | What it is |
|---|---|
| `src/page.html` | The form, its styles and the preview |
| `src/engine.js` | Builds the letters, checks the details and writes the Word file |
| `src/templates/` | The Word templates, unzipped, one folder each |
| `build.mjs` | Packs everything into `index.html` |
| `test/` | Tests, using made-up people and companies only |

To look at the sample letters in Word, set the `SAMPLES` environment variable to `1` and run the tests. The files go into `samples/`, which Git ignores.

### Templates

The number at the start of each template folder is the one `engine.js` uses, so keep it if you rename a folder. Blanks are written as `{{name}}`, each in a text run of its own.

## Client data

Never commit real letters. `.gitignore` blocks Word, PDF and spreadsheet files, but it cannot catch a name or ID number typed into the code, a test or a template.
