# Deploying to Streamlit Community Cloud

Result: a public link such as `https://<your-name>-question-paper-maker.streamlit.app` that anyone can open.

## 1. Put the project on GitHub

1. Create a GitHub account (free) and a **new repository**. Choose **Private** unless you want the code public
   (Streamlit Cloud can deploy private repositories after you allow access).
2. In PowerShell, from this folder:

```powershell
git init
git add .
git status          # check: no .venv, output, snapshots or personal files are listed
git commit -m "Question Paper Maker"
git branch -M main
git remote add origin https://github.com/<your-user>/<your-repo>.git
git push -u origin main
```

`.gitignore` already leaves out `.venv`, `output/`, `snapshots/` and your sample answer key. `QNS.docx` (the paper
template) **must** be in the repository; the app cannot build papers without it.

## 2. Deploy

1. Go to https://share.streamlit.io and sign in with GitHub.
2. **Create app** → pick the repository, branch `main`, main file `app.py`.
3. **Advanced settings** → Python version **3.12** (the pinned packages are tested there).
4. **Deploy**. The first start takes a few minutes while packages install. Then copy the app link and share it.

## Things to know before sharing the link

- **Anyone with the link can use the app and upload files.** Uploaded question banks are processed in memory on
  Streamlit's servers. Do not use it for confidential papers unless you restrict access (Streamlit app settings →
  Sharing → "Only specific people can view this app", which needs the viewers' email addresses).
- Free apps go to sleep after a period without visitors; opening the link wakes them (about a minute).
- Memory is limited on the free plan (about 1 GB). Very large PDFs with many pictures may be slow.
- To update the app later: change the files, `git add . && git commit -m "..." && git push`. The app redeploys itself.
