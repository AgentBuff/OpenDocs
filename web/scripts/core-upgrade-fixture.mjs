// Exercise the actual old and new servers only on synthetic data in the
// harness's private directory. Both user IDs come from its temporary Core.
import assert from "node:assert/strict";
import { spawn, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFile, writeFile, stat } from "node:fs/promises";
import { join, resolve } from "node:path";

async function checksum(path) {
  return createHash("sha256").update(await readFile(path)).digest("hex");
}

export async function rehearse({ project, options, work, subject, tenant, enterpriseToken, personalToken,
  freePort, ready, stop, server, host }) {
  const previous = resolve(process.env.TEST_PREVIOUS_SERVER);
  const migrator = resolve(process.env.TEST_CORE_MIGRATOR);
  const source = join(work, "previous");
  const destination = join(work, "staged");
  const manifest = join(work, "plan.json");
  const db = join(source, "open-office.db");
  const legacy = { "x-oo-user": subject };
  const owner = { authorization: "Bearer " + enterpriseToken };
  const other = { authorization: "Bearer " + personalToken };
  const start = async (binary, directory, extra, run) => {
    const origin = "http://" + host + ":" + await freePort();
    const child = spawn(binary, [], { ...options, env: { ...options.env,
      OO_BIND: new URL(origin).host, OO_DATA_DIR: directory, OO_SQLITE_JOURNAL_MODE: "delete", ...extra } });
    try {
      await ready(child, origin + "/api/health");
      await run(async (headers, path, expected = 200, body, method = body ? "POST" : "GET") => {
        assert.equal(child.exitCode, null);
        const response = await fetch(origin + "/api/artifacts" + path, {
          method, redirect: "error", headers: { ...headers, "content-type": "application/json" }, body: JSON.stringify(body),
        });
        assert.equal(response.status, expected, method + " " + path + " responded " + response.status);
        return response.json().catch(() => null);
      });
    } finally { await stop(child); }
  };
  let space, folder, childFolder, id, original;
  await start(previous, source, { OO_TRUST_USER_HEADER: "1" }, async call => {
    folder = (await call(legacy, "/folders", 201, { name: "工作" })).id;
    childFolder = (await call(legacy, "/folders", 201, { name: "存档", parentId: folder })).id;
    space = (await call(legacy, "/spaces", 201, { name: "共享目录" })).id;
    id = (await call(legacy, "", 201, { kind: "document", title: "版本核对", folderId: childFolder, spaceId: space })).id;
    const tx = "before-upgrade";
    await call({ ...legacy, "if-match": '"1"', "x-transaction-id": tx }, "/" + id + "/transactions", 200,
      { protocolVersion: 1, transactionId: tx, intentId: "fixture", artifactId: id, actorId: subject,
        baseRevision: 1, origin: "local", commands: [{ commandId: "edit", typeId: "document.replaceBlockText",
          payload: { type: "replaceBlockText", blockId: "block-1", content: { text: "升级与回滚", runs: [] } } }] });
    original = await call(legacy, "/" + id + "/snapshot");
    assert.equal(original.artifact.revision, 2);
  });

  const plan = {
    databaseSha256: await checksum(db), verifiedSubjects: { [tenant]: [subject] },
    artifacts: { [id]: tenant }, artifact_folders: { [folder]: tenant, [childFolder]: tenant },
    artifact_spaces: { [space]: tenant },
  };
  const stage = async (input, error) => {
    await writeFile(manifest, JSON.stringify(input), { mode: 0o600 });
    const result = spawnSync("python3", ["-I", "-B", join(project, "scripts/stage-core-tenants.py"),
      source, destination, "--manifest", manifest, "--migrator", migrator], { encoding: "utf8", timeout: 15000 });
    if (error) {
      assert.notEqual(result.status, 0);
      assert.ok(result.stderr.includes(error), result.stderr);
      await assert.rejects(stat(destination), { code: "ENOENT" });
    } else assert.equal(result.status, 0, result.stderr);
    assert.equal(await checksum(db), plan.databaseSha256);
  };
  await stage({ ...plan, databaseSha256: "0".repeat(64) }, "摘要不一致");
  await stage({ ...plan, artifact_folders: {} }, "遗漏对象");
  await stage({ ...plan, verifiedSubjects: { [tenant]: ["another"] } }, "所有者未获核实");
  const mixed = { ...plan, verifiedSubjects: { ...plan.verifiedSubjects, other: [subject] } };
  await stage({ ...mixed, artifact_folders: { ...plan.artifact_folders, [folder]: "other" } }, "父子目录租户不一致");
  await stage({ ...mixed, artifact_spaces: { [space]: "other" } }, "共享空间与文件租户不一致");
  await stage(plan);

  const verify = async (call, headers) => {
    const folders = await call(headers, "/folders");
    assert.equal(folders.folders.length, 2);
    assert.equal(folders.folders.find(f => f.id === childFolder)?.parentId, folder);
    assert.deepEqual(folders.placements, [{ artifactId: id, folderId: childFolder }]);
    const spaces = await call(headers, "/spaces");
    assert.equal(spaces.spaces[0].id, space);
    assert.equal(spaces.files[0].id, id);
    assert.deepEqual((await call(headers, "/" + id + "/snapshot")).artifact, original.artifact);
    assert.equal((await call(headers, "/" + id + "/revisions/1")).artifact.revision, 1);
  };
  await start(server, destination, {}, async call => {
    await verify(call, owner);
    await call(other, "/" + id + "/snapshot", 403);
    await call(other, "/folders", 403);
    await call(other, "/spaces", 403);
    const tx = "after-upgrade";
    await call({ ...owner, "if-match": '"2"', "x-transaction-id": tx }, "/" + id + "/transactions", 200,
      { protocolVersion: 1, transactionId: tx, intentId: "after", artifactId: id, actorId: subject,
        baseRevision: 2, origin: "local", commands: [{ commandId: "after", typeId: "document.replaceBlockText",
          payload: { type: "replaceBlockText", blockId: "block-1", content: { text: "副本继续编辑", runs: [] } } }] });
    const updated = await call(owner, "/" + id + "/snapshot");
    assert.equal(updated.artifact.revision, 3);
    assert.ok(JSON.stringify(updated.artifact.payload).includes("副本继续编辑"));
    assert.deepEqual((await call(owner, "/" + id + "/revisions/2")).artifact, original.artifact);
  });
  await start(previous, source, { OO_TRUST_USER_HEADER: "1" }, call => verify(call, legacy));
}
