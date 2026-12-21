# Slate

A fast handwriting notebook for teaching. Your notebooks are `.slate` files that stay on your own computer (or OneDrive / Google Drive). Nothing you write is ever uploaded here: this repository only holds the app itself.

## Putting Slate online (one time)

1. **Create a repository.** On GitHub, click **+** (top right) → **New repository**. Name it `slate`, choose **Public**, tick **Add a README file**, and click **Create repository**.
2. **Upload the app.** In the new repository, click **Add file → Upload files**. Drag in *everything inside* this folder (`index.html`, `manifest.webmanifest`, `sw.js`, `README.md` and the `icons` folder). Click **Commit changes**.
3. **Switch on GitHub Pages.** Go to **Settings → Pages**. Under *Build and deployment*, set *Source* to **Deploy from a branch**, *Branch* to **main** and **/(root)**, then click **Save**.
4. After a minute or two, the page shows your address, e.g. `https://your-username.github.io/slate/`.

## Installing on each computer

1. Open your Slate address in **Chrome**.
2. Click **Install app** in Slate's top bar (or the install icon at the right of Chrome's address bar).
3. Slate now has its own window and a Start-menu icon, and works without internet.
4. **Double-click any `.slate` file** in File Explorer and it opens in Slate. The first time, Windows may ask which app to use: choose **Slate** and tick *Always*.

The first time Slate saves to a file, Chrome asks for permission. Choose **Allow on every visit** so you're not asked again.

## Moving over from the single-file version

The installed app keeps its own browser storage, separate from the old `slate-V22.html` file. Before switching, open your notebook in the old version and press **Save** so it's in a `.slate` file. Then double-click that file once the app is installed.

## Updating

Upload the new files over the old ones (**Add file → Upload files**, then **Commit changes**). Each computer picks up the new version the next time Slate opens, so close and reopen it once to see the changes.
