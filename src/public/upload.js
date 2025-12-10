document.getElementById('btn').onclick = async () => {
  const fileEl = document.getElementById('file');
  if (!fileEl.files.length) return alert('请选择 docx 文件');

  const form = new FormData();
  form.append("docxfile", fileEl.files[0]);

  const res = await fetch("/upload", {
    method: "POST",
    body: form
  });

  const html = await res.text();

  const blob = new Blob([html], {type: 'text/html'});
  const url = URL.createObjectURL(blob);
  window.open(url);
};
