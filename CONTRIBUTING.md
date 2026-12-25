# Contributing

The most useful thing you can send is a pair of small tables that Twosheets compares wrong. Open an issue with both of them and say what you expected. Please make the data up, so that nothing private ends up here.

## Working on the code

You need Node 22.18 or newer, because the tests and the tool run directly from the TypeScript files.

```bash
npm install
npm run dev      # the web page on http://localhost:4173, rebuilt on every reload
npm test         # all tests
npm run check    # types
npm run build    # everything into dist
```

To try the command-line tool without building: `node src/cli/main.ts old.xlsx new.xlsx`

## Where things are

| Folder | What it does |
| --- | --- |
| `src/core` | The comparison: finds headers, matches columns and rows, explains changes. Start with `types.ts` and `compare.ts`. |
| `src/read` | Turns files into rows of plain values |
| `src/write` | The Excel report and the web page report |
| `src/cli` | The command-line tool and the git helper |
| `src/web` | The web page. `build.mjs` packs it into one file. |

## A few rules that keep the project healthy

- No runtime dependencies. Everything has to work in a browser without a network connection.
- A comparison must never hide a difference. When something is left out, the result says so.
- Every fixed bug gets a test with the table that showed it.
- Texts on screen use plain words that people without a technical background understand.
