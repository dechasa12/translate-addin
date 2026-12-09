# One-Click Translate for Word and PowerPoint

Install guide in plain language. Set aside about 30 minutes the first time. After that, translating takes one click.

## What it does

1. In Word or PowerPoint, select your text (or press **Ctrl+A** / **Cmd+A**).
2. Right-click and choose **Translate...** (or click **Translate All** on the **Home** tab).
3. A panel opens on the right. Pick a language and click **Translate**.
4. All the text is replaced with the translation in the same place. Fonts, sizes, colours, bullets, tables and layout stay the same.

In the panel you can also choose **The whole document** or **The whole presentation**, so you don't need to select anything. This is the main difference from PowerPoint's own Translate, which only does one text box at a time.

## What you need

* A **translation key**. This is a password that lets the add-in use a translation service. Step 1 shows you how to get a free one.
* A free place on the internet to keep the add-in's files. Office only loads add-ins from a secure web address. Step 2 uses GitHub Pages, which is free.
* Word and PowerPoint from Microsoft 365, or Office 2021 or newer. They can be on Windows, Mac, or the web (office.com).

---

## Step 1: Get a free translation key (Microsoft Translator)

**Cost:** The free plan includes **2 million characters a month**. That's about 300 to 400 pages of text. If you go over, translation stops until the next month. You are **not** charged unless you choose a paid plan yourself. The paid plan costs about **$10 for each extra million characters**; see [Azure Translator pricing](https://azure.microsoft.com/pricing/details/translator/).

1. Go to **https://azure.microsoft.com/free** and create a free Azure account. Microsoft asks for a card to check you're a real person. The free Translator plan doesn't charge it.
2. Sign in at **https://portal.azure.com**.
3. In the search bar at the top, type **Translator** and click **Translators** (under Services).
4. Click **+ Create**.
5. Fill in the form:
   * **Subscription:** leave the one that's there.
   * **Resource group:** click *Create new* and type `translate`.
   * **Region:** pick one near you (for example *East US* or *West Europe*). If you'd rather skip the Region box in the add-in, pick **Global**.
   * **Name:** any name, for example `my-office-translator-123`.
   * **Pricing tier:** choose **Free F0**. This is important.
6. Click **Review + create**, then **Create**. Wait about a minute, then click **Go to resource**.
7. In the left menu, click **Keys and Endpoint**. Copy **KEY 1** and note the **Location/Region** (for example `eastus`). You'll paste both into the add-in later.

> **Prefer Google?** The add-in also works with Google Cloud Translation. In Google Cloud Console, turn on the *Cloud Translation API* and create an API key under *APIs & Services → Credentials*. The first 500,000 characters each month are free, then it's about $20 per million characters. Google needs a billing account.
>
> **Why not DeepL?** DeepL blocks requests that come straight from add-ins and web pages, so it would need an extra server in between. That can be added later if you want it.

---

## Step 2: Put the add-in files online (GitHub Pages, free)

1. Create a free account at **https://github.com** if you don't have one. Remember your **username**.
2. Click the **+** at the top right and choose **New repository**.
   * **Repository name:** `translate-addin`
   * Choose **Public**. GitHub Pages is free only for public repositories. The files contain no keys or private information.
   * Click **Create repository**.
3. On the next page, click the **uploading an existing file** link.
4. Unzip the `translate-addin.zip` file you received. Open the folder and drag **everything inside it** onto the GitHub page: `taskpane.html`, `taskpane.js`, `taskpane.css`, `translate-core.js`, `commands.html`, `manifest.xml`, `INSTALL-GUIDE.md` and the **assets** folder. Then click **Commit changes**.
5. Click **Settings** at the top of the repository, then **Pages** on the left.
6. Under **Branch**, choose **main** and **/ (root)**, then click **Save**.
7. Wait 1 to 2 minutes. Your add-in's address is:

   `https://YOUR-GITHUB-USERNAME.github.io/translate-addin`

   To check it, open `https://YOUR-GITHUB-USERNAME.github.io/translate-addin/taskpane.html` in your browser. You should see the add-in panel (the buttons won't do anything outside Office, and that's fine).

---

## Step 3: Point the add-in at your address

1. Open `manifest.xml` (the copy on your computer) in **Notepad** on Windows or **TextEdit** on a Mac. In TextEdit, open **Format → Make Plain Text** first.
2. Use **Find and Replace** (**Ctrl+H** in Notepad, **Cmd+Option+F** in TextEdit):
   * Find: `https://YOUR-SITE-ADDRESS`
   * Replace with: `https://YOUR-GITHUB-USERNAME.github.io/translate-addin` (no slash at the end)
   * Click **Replace All**.
3. Save the file and keep the name `manifest.xml`.

---

## Step 4: Install it in Word and PowerPoint

Choose the option that matches how you use Office.

### Option A: Office on the web (office.com), the easiest

1. Go to **https://www.office.com** and open any Word document.
2. Click **Home → Add-ins → More Settings** (or **More Add-ins**).
3. Click **Upload My Add-in**, then **Browse**, pick your edited `manifest.xml`, and click **Upload**.
4. Do the same once more in PowerPoint on the web.

Note: if you clear your browser data or switch browsers, you'll need to upload it again.

### Option B: Word and PowerPoint on Windows

Office on Windows installs your own add-ins from a "shared folder". You set it up once:

1. Make a new folder, for example `C:\TranslateAddin`, and copy your edited `manifest.xml` into it.
2. Right-click the folder and choose **Properties → Sharing → Share...**. Make sure your name is listed, then click **Share** and **Done**. Note the network path it shows, which looks like `\\YOUR-PC-NAME\TranslateAddin`. You can also see it on the Sharing tab.
3. Open **Word** and go to **File → Options → Trust Center → Trust Center Settings... → Trusted Add-in Catalogs**.
4. In **Catalog Url**, paste the network path (for example `\\YOUR-PC-NAME\TranslateAddin`) and click **Add catalog**.
5. Tick **Show in Menu**, then click **OK** and **OK** again.
6. **Close Word completely and open it again.**
7. Go to **Home → Add-ins → Advanced** (on older versions, **Insert → My Add-ins**). Click the **SHARED FOLDER** tab, pick **One-Click Translate**, and click **Add**.
8. Open **PowerPoint**, go to **Home → Add-ins → Advanced → SHARED FOLDER**, and add it there too. The trusted folder setting is shared by all Office apps, so you don't need to repeat steps 3 to 5.

### Option C: Word and PowerPoint on a Mac

1. Quit Word and PowerPoint.
2. In **Finder**, press **Cmd+Shift+G** and paste this, then press Enter:
   `~/Library/Containers/com.microsoft.Word/Data/Documents/wef`
   If it says the folder doesn't exist, go to `~/Library/Containers/com.microsoft.Word/Data/Documents/` and create a new folder named `wef`.
3. Copy your edited `manifest.xml` into that `wef` folder.
4. Do the same for PowerPoint, using this folder:
   `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef`
5. Open Word or PowerPoint, open a file, and choose **Home → Add-ins**. Pick **One-Click Translate**.

---

## Step 5: First use

1. Click **Translate All** on the **Home** tab, or select text, right-click, and choose **Translate...**.
2. The panel opens with **Settings** showing. Choose **Microsoft Translator**, paste **KEY 1**, and type the **region** (for example `eastus`). Leave the region empty if you picked *Global*. Click **Save settings**.
3. Choose **Translate into** (for example *French*), and **What to translate**.
4. Click **Translate**. A progress bar shows while it works.

You only enter the key once. It's saved on that computer.

**Tip:** Save a copy of your file before translating a large document. You can undo with **Ctrl+Z** / **Cmd+Z**, but a big document may need several undos.

---

## Good to know (limits)

* **Formatting inside a sentence:** each paragraph or text box keeps its look: style, font, size, colour, bullets and position. If *one word* in a paragraph is bold or a different colour, the whole translated paragraph takes the formatting from the start of the paragraph. That's because the word order changes when you translate, so there's no reliable place to put the bold word.
* **Word paragraphs that contain a picture** are left untouched, so the picture isn't deleted. The panel tells you how many were skipped.
* **Not translated yet:** Word headers, footers, footnotes and comments; PowerPoint speaker notes, charts and SmartArt.
* **PowerPoint tables and grouped shapes** need a recent version of Microsoft 365. On older versions they're skipped.
* **Text gets longer** in some languages, such as German or French. Check that text still fits in its boxes.
* **Selection in PowerPoint:** if you selected shapes, only those are translated. If you selected slides in the left-hand thumbnail list, all text on those slides is translated. If nothing is selected, the whole presentation is translated.

## If something goes wrong

| What you see | What to do |
|---|---|
| "The service rejected your key" | Copy KEY 1 again and check the region matches the *Location/Region* in Azure. |
| "You've hit your limit" | You've used the free 2 million characters this month, or sent a lot at once. Wait a minute and try again, or wait until next month. |
| The add-in isn't in the list | Check you replaced `YOUR-SITE-ADDRESS` in `manifest.xml`, then restart Office. On Windows, check **Show in Menu** is ticked. |
| The panel is blank or says it can't load | Open `https://YOUR-GITHUB-USERNAME.github.io/translate-addin/taskpane.html` in a browser. If it doesn't load, GitHub Pages isn't turned on yet (Step 2.5 to 2.7). |
| No **Translate...** in the right-click menu | Right-click on selected **text**. On pictures or empty slide space it won't appear. Use **Home → Translate All** instead. |
