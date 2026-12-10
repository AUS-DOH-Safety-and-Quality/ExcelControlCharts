# ExcelControlCharts
An Excel plugin for SPC charts and Funnel plots

> **Note:** This add-in is early in development. It is currently being updated regularly in response to user feedback.




## Installing the Add-in

Installing the add-in requires downloading the add-in's metadata and registering it with Excel. We provide simple scripts to perform this registration for Excel Desktop, no admin rights needed.

The commands below will download the script and then execute it, you can also download the scripts from the [install](install) folder and run them yourself.


### Windows (PowerShell):

```pwsh
irm https://aus-doh-safety-and-quality.github.io/ExcelControlCharts/install.ps1 | iex
```

You can also try the following if you have a proxy.

```pwsh
$proxy = [System.Net.WebRequest]::GetSystemWebProxy()
$proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
[System.Net.WebRequest]::DefaultWebProxy = $proxy
irm 'https://aus-doh-safety-and-quality.github.io/ExcelControlCharts/install.ps1' | iex
```

###  macOS (Terminal):

```sh
curl -fsSL https://aus-doh-safety-and-quality.github.io/ExcelControlCharts/install.sh | sh
```

Then restart Excel and choose the add-in from the Home tab.

## Uninstalling the Add-In

To remove, run the matching uninstall script:

### Windows (PowerShell):

```powershell
irm https://aus-doh-safety-and-quality.github.io/ExcelControlCharts/uninstall.ps1 | iex
```

####  macOS (Terminal):

```bash
curl -fsSL https://aus-doh-safety-and-quality.github.io/ExcelControlCharts/uninstall.sh | sh
```

## Installing and Uninstalling a Development Version

The scripts above install the published version, which is deployed from `main`. To try a branch or local changes, run the add-in from a clone of the repository instead:

```bash
git checkout <branch>
git submodule update --init --recursive
bun install
bun run start
```

`bun run start` registers `manifest.xml` (served from `https://localhost:3100/`) and opens Excel with the add-in loaded. The development server must be running for the add-in to load.

To uninstall the development version, run:

```bash
bun run stop
```

This stops debugging and unregisters the development manifest. Restart Excel to finish removing it.

> **Note:** The development and published versions share the same add-in ID, so Excel only keeps one registration at a time. Running `bun run start` replaces a published install, and running the install script replaces a development registration. If the development version is still showing after `bun run stop`, run the [uninstall script](#uninstalling-the-add-in) above, which clears the registration by ID, then restart Excel. To go back to the published version, run the install script again.

## Using It Without Excel

A standalone web version of the same charting panel now lives in its own repository,
[web-controlcharts](https://github.com/AUS-DOH-Safety-and-Quality/web-controlcharts):

**https://aus-doh-safety-and-quality.github.io/web-controlcharts/**

## Initialising the Development Environment

The repo consumes [`PowerBI-SPC`](https://github.com/AUS-DOH-Safety-and-Quality/PowerBI-SPC) and [`PowerBI-Funnels`](https://github.com/AUS-DOH-Safety-and-Quality/PowerBI-Funnels) as GitHub dependencies pinned to commits in `package.json`. Both use the shared `powerbi-visuals-core` package.

```bash
git clone https://github.com/AUS-DOH-Safety-and-Quality/ExcelControlCharts
```

Install all dependencies with Bun:

```bash
cd ExcelControlCharts
bun install
```

To update either visual, change its commit hash in `package.json` and run `bun install` to refresh `bun.lock`. The pinned commits, including the Core commit they depend on, must be available on GitHub.

## Developing Locally

### From The Command Line

To run the development server, use:

```bash
bun run start
```

This will compile the plugin and start a local server that you can use to test the plugin in Excel. A blank spreadsheet will open with the plugin loaded, but it will also be available in any existing spreadsheets you have open.

### From Visual Studio Code

VS Code also provides good support for the plugin development workflow. Start by installing the [Office Add-ins Development Kit extension](https://marketplace.visualstudio.com/items?itemName=msoffice.microsoft-office-add-in-debugger).

Next, create a new `.vscode` folder in the root of the repo (if one does not already exist) and add the files (or append their contents to your own) in the [assets/vscode-configs](assets/vscode-configs) folder to it. This will provide a launch configuration for debugging the plugin in Excel.

You can launch the plugin with debugging support by pressing `F5` or selecting the "Preview Your Office Add-In" option from the Run menu:

<img width="628" height="281" alt="image" src="https://github.com/user-attachments/assets/28895eaf-f281-4cf1-9ed4-7d60deb6538b" />


This will perform the same steps as the `bun run start` command, but will also attach a debugger to the plugin - allowing for better support of logging and debugging:

<img width="1129" height="338" alt="image" src="https://github.com/user-attachments/assets/7b95172d-19d8-4710-b50e-b08e96974802" />
