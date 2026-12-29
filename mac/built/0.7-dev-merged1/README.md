# SMF for Excel on Mac: 0.7-dev-merged1

Built from the `dnarain/mac-native-support` branch (6001407) plus:

- `modMStarReturns`, `smfGetBarChartHistoryCSV_` and `smfGetBarchartPortfolioView_`, recovered from the 2024.07.30 release. Their data sources no longer respond.
- SMF: Fix Links works on a Mac and removes only the add-in path.
- Non-breaking spaces and en dashes in web pages are recognised on a Mac.

Built with `mac/build_offline.py`, without Excel. Excel compiles the code when it first loads the add-in.
It has been loaded and used in Excel for Mac 16.118.1 (Apple silicon).
The test results in `../0.7-dev` were not repeated for this build.
Install it as described in `readme-macos.md`, using this folder instead of `0.7-dev`.
