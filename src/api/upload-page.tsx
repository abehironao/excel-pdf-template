import { raw } from 'hono/html';

const styles = `
body { font-family: sans-serif; max-width: 40rem; margin: 3rem auto; padding: 0 1rem; color: #1a1a1a; line-height: 1.7; }
h1 { font-size: 1.4rem; }
form { display: flex; gap: 0.5rem; align-items: center; margin: 1.5rem 0; }
#errors { color: #b00020; }
`;

/** Sends the file to the API. On success the PDF is downloaded; on error the messages are shown. */
const script = `
const form = document.querySelector('form');
const errors = document.querySelector('#errors');
form.addEventListener('submit', async (event) => {
  event.preventDefault();
  errors.replaceChildren();
  const response = await fetch(form.action, { method: 'POST', body: new FormData(form) });
  if (!response.ok) {
    const body = await response.json();
    for (const message of body.errors) {
      errors.append(Object.assign(document.createElement('li'), { textContent: message }));
    }
    return;
  }
  const name = response.headers.get('Content-Disposition').match(/filename="(.+)"/)[1];
  const link = document.createElement('a');
  link.href = URL.createObjectURL(await response.blob());
  link.download = name;
  link.click();
  URL.revokeObjectURL(link.href);
});
`;

/** A page to try the convert API in a browser */
export const UploadPage = () => (
  <html lang="ja">
    <head>
      <meta charset="utf-8" />
      <title>見積書 PDF 変換</title>
      <style>{raw(styles)}</style>
    </head>
    <body>
      <h1>見積書（.xlsx）から PDF を作る</h1>
      <p>
        <a href="/api/template">テンプレート</a>
        をダウンロードし、Excel で黄色のセルに入力してからアップロードしてください。
      </p>
      <form action="/api/conversions" method="post" enctype="multipart/form-data">
        <input type="file" name="file" accept=".xlsx" required />
        <button type="submit">PDF を作る</button>
      </form>
      <ul id="errors"></ul>
      <script>{raw(script)}</script>
    </body>
  </html>
);
