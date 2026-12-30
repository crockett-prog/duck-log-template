# Duck Log

A blank duck log for one hunting spot: a phone page, a Google Sheet, and the script that connects them. It holds no group's data. Copy it for each new group and never carry names, hunts or links from one group to another.

## Files

| File | What it is |
| --- | --- |
| `config.json` | Every setting, with blank defaults |
| `build.py` | Builds the page, icons, Sheet and script from the settings |
| `app.html` | The phone page |
| `script.gs` | The Apps Script that builds the form and files each entry in the Sheet |

## Build

```
pip install openpyxl pillow
python3 build.py path/to/group
```

`path/to/group` holds that group's own `config.json` (only the settings that differ from the defaults), an optional `history.csv` and an optional logo. The results go in `path/to/group/out`. Only `out/site` belongs in a public repository. Keep `history.csv` and the Sheet out of it.

## Settings

| Setting | Meaning |
| --- | --- |
| `name` | Shown on the page, the home screen, the Sheet and the form |
| `slug` | Unique for each group. Phones store names under it, so two groups must never share one |
| `timezone` | Such as `America/Chicago` |
| `location` | `[latitude, longitude]` for weather, or `null` for no weather. It is public, so use the nearest town, not the blind |
| `sheetUrl` | Link to the group's Sheet |
| `form` | `action` and `entries`, copied from the Setup tab the script makes |
| `features` | `flocks`, `ice`, `pond` (level), `well` (hours), `dam`, `youth` (hunts): `true` or `false` |
| `river` | `null`, or `{"gauge": "NOAA gauge ID", "name": "Town", "bins": [5, 10, 15, 20]}` |
| `north` | Places whose three-day highs are tracked, in named groups. `[]` turns it off |
| `species` | The list shown on the page |
| `extras` | The group's own fields: `{"title": "Blind", "type": "pick", "choices": ["North", "South"]}`. Types are `pick`, `number` and `text` |
| `choices` | Optional replacements for the `reason`, `ice`, `sky` and `flow` lists |
| `colors` | Page colors |
| `logo`, `logoBackground` | PNG or JPG file name, and the color that pads it to a square |

## history.csv

Column names match the Hunt Log exactly. `Date` (YYYY-MM-DD), `Day type` (`Regular hunt`, `Youth hunt` or `Not hunted`) and, for hunts, `Ducks recovered` are required. Times are 24-hour `HH:MM`. One row per day. Leave unknown values blank, never 0. The build stops and lists every row that breaks a rule, then prints season totals to check against the original.
