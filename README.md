# Language Signature for Outlook

When you press **Send**, this Outlook add-in adds a **Swedish** signature to Swedish emails and an **English** one to everything else. It works in **new Outlook for Windows** and **Outlook on the web**.

## How it decides
- It reads only the text you wrote and ignores the quoted conversation below it.
- It counts common Swedish words and English words. Words with å/ä/ö count as Swedish.
- If your text is very short (like "Ok!"), it uses the language of the email thread instead.
- If it can't tell, it uses English. You can change this with `DEFAULT_LANGUAGE`.

## 1. Edit your signatures
Open [src/commands.js](src/commands.js) and change the two signatures in `SIGNATURES` at the top.

## 2. Put the files online (GitHub Pages, free)
Outlook loads add-ins from an HTTPS web address, so the files have to be hosted online.
1. Create a **public** repository on github.com, for example `outlook-signature`.
2. Upload `src/` and `assets/` to it. You can drag and drop them on the website.
3. In the repository, go to **Settings → Pages**. Set Source to *Deploy from a branch*, choose `main` and `/ (root)`, then click Save.
4. After a minute your site is live at `https://YOURNAME.github.io/outlook-signature/`.

## 3. Point the manifest to your site
```powershell
.\set-url.ps1 YOURNAME.github.io/outlook-signature
```

## 4. Install the add-in in Outlook
1. Open Outlook on the web at https://aka.ms/olksideload. It opens the add-in dialog directly.
   You can also use new Outlook: **Apps → Add apps → My add-ins**.
2. Under **Custom add-ins**, choose **Add a custom add-in → Add from file…** and select `manifest.xml`.
3. Installing it once covers both new Outlook and Outlook on the web.

## 5. Turn off Outlook's own signature
Go to **Settings → Account → Signatures** and set both default signatures to *(no signature)*. Otherwise each email gets two signatures.

## Using it
- Write your email and press Send. The signature is added automatically.
- To see it before you send, click **Signature** in the compose ribbon (it may be under the **Apps** button), then **Insert signature now**.

## Changing the signature later
Edit `src/commands.js` in your GitHub repository. Outlook picks up the change within a few minutes, and you don't need to reinstall anything.

## Test the detection locally
```powershell
node test/detect.test.js
```
