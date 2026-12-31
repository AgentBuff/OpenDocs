// Standalone, offline-only migration. No editor imports and no network access.
const prefix = "open-office:offline-artifact:v1:";
const button = document.querySelector("button");
const statusText = document.querySelector('[role="status"]');
function upgrade(key, artifactId) {
  const source = localStorage.getItem(key);
  const record = JSON.parse(source);
  const artifact = record?.base?.artifact;
  if (artifact?.schemaVersion === 36) return 0;
  if (artifact?.schemaVersion !== 35 || artifact.artifactId !== artifactId ||
      record.version !== 1 || !Array.isArray(record.pending) || !Array.isArray(record.redo) ||
      artifact.format !== "open-office-artifact" || artifact.kind !== artifact.payload.kind) throw Error();
  if (artifact.kind === "spreadsheet") {
    for (const sheet of artifact.payload.data.sheets) {
      for (const rule of sheet.metadata?.dataValidations ?? []) {
        if ("multiple" in rule || "warningOnly" in rule) throw Error();
      }
    }
  }
  // Change only the version token. A JSON round trip could lose integer precision.
  const pattern = /"schemaVersion"\s*:\s*35(?=\s*[,}])/g;
  if (source.match(pattern)?.length !== 1) throw Error();
  const updated = source.replace(pattern, token => token.slice(0,-2)+"36");
  if (JSON.parse(updated).base.artifact.schemaVersion !== 36) throw Error();
  const backup = "open-office:backup-v35:" + key;
  const previous = localStorage.getItem(backup);
  if (previous !== null && previous !== source) throw Error();
  if (localStorage.getItem(key) !== source) throw Error();
  localStorage.setItem(backup, source);
  localStorage.setItem(key, updated);
  return 1;
}
button.onclick = async () => {
  button.disabled = true;
  let upgraded = 0, blocked = 0;
  try {
    for (const key of Object.keys(localStorage).filter(key => key.startsWith(prefix))) {
      try {
        const parts = key.slice(prefix.length).split(":").map(decodeURIComponent);
        if (parts.length !== 2 || !parts[0] || !parts[1]) throw Error();
        const [id,owner] = parts;
        upgraded += await navigator.locks.request("open-office-draft:"+id+":"+owner,{ifAvailable:true}, lock=>{
          if (!lock) throw Error();
          return upgrade(key,id);
        });
      } catch { blocked++; }
    }
    statusText.textContent = "完成升级 " + upgraded + " 条。" + (blocked
      ? "另有 " + blocked + " 条未更改，请检查页面占用、浏览器存储空间和草稿版本。"
      : "可以重新打开文件。");
  } catch { statusText.textContent = "无法访问本机存储，请检查浏览器权限。"; }
  finally { button.disabled = false; }
};
