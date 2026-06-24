# Gacha Income Planner & Roll Simulator

An open-source Google Sheets / Excel template for planning and tracking spending on gacha-style games (Genshin, FGO, Arknights, etc.). It models pull probabilities (including pity systems), simulates rolls, and tracks your real income/spending so you can see exactly what your gacha habit costs you.

## What it does

- **Rate Config** — plug in any game's SSR/SR/R rates and pity threshold. Fully customizable, so this works for any gacha game, not just one.
- **Roll Simulator** — simulates hundreds of pulls using your configured rates, including pity guarantees, and shows you the outcome of each pull.
- **Income & Spending Tracker** — log your real-world balance day to day. The sheet automatically calculates your gain/loss since the last entry and rolls everything up into a monthly summary — no manual math.
- **Dashboard** — a live summary of pulls simulated, SSR/SR/R obtained, total spend, and how your gacha spending compares to your income, plus charts.

## Why open source

This started as a personal tool, but gacha rates and pity systems vary wildly between games, and everyone's spending habits are different. Making it open means:

- Anyone can plug in their own game's rates instead of relying on a one-size-fits-all calculator.
- People can extend it (more games, more currencies, better simulations) instead of waiting on me.
- It's free. There's no reason a spreadsheet template should be paywalled.

## Using it

1. Download `gacha_income_planner.xlsx` or open it in Google Sheets.
2. Edit the blue cells in **Rate Config** to match your game.
3. Set "Number of Pulls to Simulate" in **Roll Simulator**.
4. Log your balance in **Income & Spending → Part 2** whenever you check your funds.
5. Check the **Dashboard** for the full picture.

See `HOW_IT_WORKS.md` for a breakdown of the formulas if you want to modify or extend it.

## Contributing

Happy to take requests — open an issue if you want support for something specific (multi-currency, more rarity tiers, different pity mechanics, etc.) or just submit a PR.

## License

MIT — do whatever you want with it.
