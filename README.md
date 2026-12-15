# Outlook-Add-in-Samples
Outlook Add-in Samples (hosted in Azure)

Shared assets belong in [sharedassets](./sharedassets). Each add-in should
reference only its own files or shared assets, never another add-in's folder.
Add-in identity icons are not shared: create distinct icons for each add-in in
its own `assets` folder. Reserve shared images for standard functions, such as
an Open File action.

Each add-in has its own README containing its purpose, manifest, prerequisites,
and test steps:

- [Display dialog from a command button](./displayDialogFromCommandButton/README.md)
- [On message send](./onMessageSend/README.md)

## Create and publish a new add-in

This repository hosts static Outlook add-in files in Azure Static Web Apps.
Publishing the website and installing an add-in in Outlook are separate steps:
deployment makes the HTML, JavaScript, and assets available over HTTPS; the XML
manifest tells Outlook where to find them.

### 1. Prerequisites

- Git and an editor such as Visual Studio Code.
- A GitHub account with permission to push a branch and open a pull request in
  this repository, or your own fork.
- An Outlook test mailbox and a supported Outlook client. Your organization must
  allow custom add-in installation, and the client must support the APIs and
  requirement sets used by your sample.
- Access to this repository's Azure deployment, or your own Azure Static Web App
  if you are publishing a fork.

The static workflow below does not require Node.js, npm, or a local web server.
Do not open an add-in's HTML directly from disk to test Office APIs; run it
inside Outlook from an HTTPS host.

### 2. Clone the repository and create a branch

Run these commands in PowerShell:

```powershell
git clone https://github.com/MWC-Developer/Outlook-Add-in-Samples.git
Set-Location 'Outlook-Add-in-Samples'
git switch -c add-my-new-addin
```

If using a fork, clone your fork's URL instead.

### 3. Create the sample files

Choose a unique, descriptive folder name, such as `myNewAddin`. For a ribbon
command that opens a dialog, start from
[displayDialogFromCommandButton](./displayDialogFromCommandButton):

```powershell
Copy-Item -LiteralPath 'displayDialogFromCommandButton' -Destination 'myNewAddin' -Recurse
Copy-Item -LiteralPath 'manifests\displayDialogFromCommandButton.xml' -Destination 'manifests\myNewAddin.xml'
```

Keep the layout consistent:

```text
myNewAddin/
  README.md           Sample description, prerequisites, and test steps
  commands.html       Office.js host page for ribbon commands
  commands.js         Command handlers
  dialog.html        Dialog content, if needed
  dialog.js          Dialog behavior, if needed
  assets/
    icon-*.png       Unique icons for this add-in
manifests/
  myNewAddin.xml      Outlook add-in manifest
sharedassets/
                      Reusable standard-function images, if needed
```

- Adapt the copied pages and scripts to the new scenario. See the source
  sample's README for its implementation and API requirements.
- Store sample-specific assets inside the new sample's folder. Put reusable
  assets in [sharedassets](./sharedassets), and update every affected reference
  when moving an existing asset.
- Replace copied identity icons with new icons specific to the new add-in.
  Keep the icon sizes required by its desktop and mobile command surfaces.

### 4. Configure the manifest

Edit the new XML file under [manifests](./manifests):

1. Generate a new add-in ID with `[guid]::NewGuid().ToString()` in PowerShell and
   replace the copied `Id`. Different samples must not share an ID.
2. Set `DisplayName`, `Description`, provider/support details, ribbon labels, and
   tooltips. Start a new sample at version `1.0.0.0`.
3. Replace the copied sample's URL paths with `/myNewAddin/`, including
   `SourceLocation`, command/runtime URL resources, and add-in icon URLs. Point
   identity icons to `/myNewAddin/assets/`. Only genuinely shared
   standard-function images belong under `/sharedassets/`.
4. Configure the intended command surfaces, such as
   `MessageComposeCommandSurface` or `MessageReadCommandSurface`. Remove copied
   actions and resources that the new scenario does not use.
5. Match every `resid` reference to its resource ID and every `FunctionName` to
   its registered JavaScript handler.
6. Set the minimum Mailbox requirement set and the least permissions needed by
   the APIs you actually call. Document these requirements in the sample's README.
7. Check `AppDomains` and all HTTPS URLs for the intended host.

The current production origin is:

```text
https://blue-coast-024cce810.7.azurestaticapps.net
```

For example, the new command page would be hosted at
`https://blue-coast-024cce810.7.azurestaticapps.net/myNewAddin/commands.html`.
If publishing to another Azure site, use that site's origin for the sample's
pages and shared assets. Do not leave URLs pointing at the original sample.

Create or update `README.md` inside the new add-in's folder. Describe its purpose,
link to its manifest in `../manifests/`, list prerequisites and API requirements,
and provide exact test steps and expected results. Update any copied documentation
so it describes the new sample. Add only a link to that README in the list above;
keep this root README focused on repository setup and publishing.

### 5. Commit and open a pull request

Before committing, check that the XML is well-formed and inspect your changes:

```powershell
[xml](Get-Content -Raw -LiteralPath 'manifests\myNewAddin.xml') | Out-Null
git diff --check
git status --short
git diff
```

XML parsing is not full Office manifest validation. Check the manifest structure
against the working sample and Microsoft's
[Outlook manifest guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/manifests).
The final check is installing and running the add-in in supported Outlook clients.

Stage only the files for your sample, plus any intentional shared-asset changes:

```powershell
git add -- myNewAddin manifests\myNewAddin.xml README.md
git commit -m "Add myNewAddin sample"
git push -u origin add-my-new-addin
```

Open a pull request targeting `main` on GitHub and have the changes reviewed.
Never commit credentials, deployment tokens, or real mailbox data.

### 6. Deploy the website

The [Azure Static Web Apps workflow](./.github/workflows/azure-static-web-apps-blue-coast-024cce810.yml)
runs on pull requests targeting `main` and on pushes to `main`:

- Pull requests can create preview environments when the deployment credentials
  and repository permissions are available. Fork pull requests may not have
  access to the required secret.
- Merging into `main` triggers deployment to the production site.
- Closing a pull request triggers cleanup of its preview environment.

The workflow publishes from the repository root (`app_location: "/"`,
`output_location: "/"`) and has no API project. A new static sample using the
existing layout does not need a workflow change or a new build configuration.

For your own fork, create an Azure Static Web App connected to your repository
and `main` branch, using the same static root layout. Configure the deployment
workflow and its repository secret for that Azure resource. The existing
workflow expects the secret
`AZURE_STATIC_WEB_APPS_API_TOKEN_BLUE_COAST_024CCE810`; either supply your own
resource's deployment token under that name or update both workflow references
to your chosen secret name. Do not keep a second generated deployment workflow
that publishes the same site. Update manifest origins to your Azure hostname.

In GitHub's **Actions** tab, wait for **Azure Static Web Apps CI/CD** to succeed.
Open the deployed command page, dialog/task pane pages, add-in icon URLs, and
manifest URL in a browser to confirm that they are reachable over HTTPS without
404 errors or authentication redirects. Office APIs require Outlook, so browser
access alone does not verify add-in behavior.

For preview testing, make a local copy of the manifest and change its website
URLs to the preview origin, including shared assets. Sideload that copy; the
unchanged production manifest will still load production pages. Do not commit
temporary preview URLs.

### 7. Install and test in Outlook

1. Sign in to the test mailbox and open
   [Add-Ins for Outlook](https://aka.ms/olksideload).
2. Select **My add-ins**, then under **Custom Addins**, choose
   **Add a custom add-in** > **Add from File**.
3. Select the XML manifest from your local [manifests](./manifests) folder and
   accept the installation prompts. For a deployed manifest, download it first:
   **Add from URL** is no longer available.
4. Open or compose the item type targeted by the manifest. Find the command in
   the ribbon or Apps menu and test the documented behavior.
5. Follow the sample's own README to verify expected results, cancellation,
   repeat invocation, and relevant error paths. Test in every Outlook client
   you intend to support.

If the add-in does not appear, check custom-installation policy, manifest
requirements, the selected item/command surface, and deployment URLs. Refresh or
restart Outlook; classic Outlook may take up to 24 hours to show a manually
sideloaded add-in because of caching. See Microsoft's
[sideloading instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing).

### 8. Publish updates or distribute to others

For later changes, keep the add-in's `Id`, increment its manifest `Version` when
updating the manifest, and repeat the branch, review, deployment, and testing
steps. Reinstall the updated manifest for sideload testing when its URLs,
commands, permissions, or other manifest settings change. HTML and JavaScript
changes deploy at the existing URLs, although client caching can delay updates.

Deploying this repository does not automatically install the add-in for other
users or publish it to Microsoft Marketplace. Share the manifest for individual
testing, or ask a Microsoft 365 administrator to deploy it through
**Integrated apps** in the Microsoft 365 admin center. Public Marketplace
publication is a separate submission and certification process; see
[Deploy and publish Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish).

