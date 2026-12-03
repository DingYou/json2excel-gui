const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const script = path.join(__dirname, '../scripts/verify-macos-dmg.sh');
const posix = { skip: process.platform === 'win32' };

function fixture(t) {
  const dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'json2excel-dmg-contract-')));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const bin = path.join(dir, 'bin');
  const tmp = path.join(dir, 'mount paths');
  const log = path.join(dir, 'calls');
  const dmg = 'fixture with spaces.dmg';
  fs.mkdirSync(bin);
  fs.mkdirSync(tmp);
  fs.writeFileSync(path.join(dir, dmg), '');

  const write = (name, body) => {
    fs.writeFileSync(path.join(bin, name), `#!/bin/sh\nset -eu\n${body}\n`, { mode: 0o755 });
  };
  write('hdiutil', `case "$1" in
attach)
  test "$#" -eq 7
  test "$2 $3 $4 $5" = '-readonly -nobrowse -noautoopen -mountpoint'
  test "$7" = "$PWD/$TEST_DMG"
  printf 'attach\\n' >> "$TEST_LOG"
  test "\${TEST_ATTACH_FAIL:-0}" != 1 || exit 19
  touch "$6/.mounted"
  test "\${TEST_ATTACH_FAIL:-0}" != 2 || exit 19
  test "\${TEST_NO_APP:-0}" = 0 || exit 0
  app="$6/Fixture App.app/Contents"
  mkdir -p "$app/MacOS" "$app/_CodeSignature"
  touch "$app/Info.plist" "$app/MacOS/fixture"
  if [ "\${TEST_NO_MCP:-0}" = 0 ]; then
    touch "$app/MacOS/json2excel-mcp"
    chmod +x "$app/MacOS/json2excel-mcp"
  fi
  if [ "\${TEST_NO_RESOURCES:-0}" = 0 ]; then touch "$app/_CodeSignature/CodeResources"; fi
  ;;
detach)
  case "$2" in "$TMPDIR"/json2excel-dmg.*) ;; *) exit 98 ;; esac
  printf 'detach%s\\n' "\${3:+ $3}" >> "$TEST_LOG"
  if [ "\${TEST_BUSY:-0}" = 1 ] && [ "\${3:-}" != -force ]; then exit 20; fi
  test "\${TEST_DETACH_FAIL:-0}" = 0 || exit 21
  rm -rf "$2/Fixture App.app" "$2/.mounted"
  ;;
*) exit 99 ;;
esac`);
  write('codesign', `case "$1" in
--verify)
  test "$2 $3 $4" = '--deep --strict --verbose=2'
  test -d "$5/Contents"
  printf 'verify\\n' >> "$TEST_LOG"
  if [ "\${TEST_TERMINATE:-0}" = 1 ]; then kill -TERM "$PPID"; fi
  test "\${TEST_VERIFY_FAIL:-0}" = 0 || exit 22
  ;;
-d)
  test "$2" = '--verbose=4'
  printf 'describe\\n' >> "$TEST_LOG"
  printf 'Signature=%s\\n' "\${TEST_SIGNATURE:-adhoc}" >&2
  if [ "\${TEST_LINKER:-0}" = 1 ]; then printf 'flags=0x20002(adhoc,linker-signed)\\n' >&2; fi
  ;;
*) exit 99 ;;
esac`);
  write('plutil', 'test "$1 $2 $3 $4 $5" = "-extract CFBundleExecutable raw -o -"\ntest -f "$6"\nprintf "fixture\\n"');
  write('lipo', `test "$1" = -archs
test -f "$2"
case "$2" in
*/json2excel-mcp)
  printf 'lipo-mcp\\n' >> "$TEST_LOG"
  printf '%s\\n' "\${TEST_MCP_ARCH:-$TEST_ARCH}";;
*)
  printf 'lipo\\n' >> "$TEST_LOG"
  printf '%s\\n' "$TEST_ARCH";;
esac`);
  write('node', `test -x "$2"
printf 'smoke-%s\\n' "$3" >> "$TEST_LOG"
test "\${TEST_SMOKE_FAIL:-0}" = 0`);

  return {
    tmp,
    run(target = 'aarch64-apple-darwin', overrides = {}, file = dmg, extra = []) {
      fs.rmSync(log, { force: true });
      return spawnSync('/bin/bash', [script, file, target, ...extra], {
        cwd: dir,
        env: {
          ...process.env,
          PATH: `${bin}:/usr/bin:/bin`,
          TMPDIR: tmp,
          TEST_DMG: dmg,
          TEST_LOG: log,
          TEST_ARCH: 'arm64',
          ...overrides,
        },
        encoding: 'utf8',
      });
    },
    calls: () => fs.existsSync(log) ? fs.readFileSync(log, 'utf8').trimEnd().split('\n') : [],
  };
}

test('DMG verification checks the mounted bundle for both macOS targets', posix, t => {
  const f = fixture(t);
  for (const [target, arch] of [['aarch64-apple-darwin', 'arm64'], ['x86_64-apple-darwin', 'x86_64']]) {
    const result = f.run(target, { TEST_ARCH: arch });
    assert.equal(result.status, 0, result.stderr);
    assert.deepEqual(f.calls(), ['attach', 'verify', 'describe', 'lipo', 'lipo-mcp', 'detach']);
    assert.deepEqual(fs.readdirSync(f.tmp), []);
  }
});

test('DMG verification requires the MCP binary and runs an optional stdio check', posix, t => {
  const f = fixture(t);
  const missing = f.run(undefined, { TEST_NO_MCP: 1 });
  assert.notEqual(missing.status, 0);
  assert.match(missing.stderr, /缺少可执行的 json2excel-mcp/);
  assert.equal(f.calls().at(-1), 'detach');

  const wrongArch = f.run(undefined, { TEST_MCP_ARCH: 'x86_64' });
  assert.notEqual(wrongArch.status, 0);
  assert.match(wrongArch.stderr, /MCP 架构.*x86_64.*arm64/);
  assert.equal(f.calls().at(-1), 'detach');

  const smoke = f.run('x86_64-apple-darwin', { TEST_ARCH: 'x86_64' }, undefined, ['--mcp-smoke']);
  assert.equal(smoke.status, 0, smoke.stderr);
  assert.deepEqual(f.calls().slice(-3), ['lipo-mcp', 'smoke-x64', 'detach']);

  assert.notEqual(f.run(undefined, { TEST_SMOKE_FAIL: 1 }, undefined, ['--mcp-smoke']).status, 0);
  assert.deepEqual(f.calls().slice(-3), ['lipo-mcp', 'smoke-arm64', 'detach']);
});

test('DMG verification rejects invalid, non-ad-hoc and incomplete signatures before checking architecture', posix, t => {
  const f = fixture(t);
  for (const [overrides, describe] of [
    [{ TEST_VERIFY_FAIL: 1 }, false],
    [{ TEST_SIGNATURE: 'adhoc-extra' }, true],
    [{ TEST_LINKER: 1 }, true],
    [{ TEST_NO_RESOURCES: 1 }, true],
  ]) {
    assert.notEqual(f.run(undefined, overrides).status, 0);
    assert.deepEqual(f.calls(), describe ? ['attach', 'verify', 'describe', 'detach'] : ['attach', 'verify', 'detach']);
    assert.deepEqual(fs.readdirSync(f.tmp), []);
  }
});

test('DMG verification rejects wrong architecture and a missing app, and unmounts both', posix, t => {
  const f = fixture(t);
  const wrongArch = f.run(undefined, { TEST_ARCH: 'x86_64' });
  assert.notEqual(wrongArch.status, 0);
  assert.match(wrongArch.stderr, /x86_64.*arm64/);
  assert.deepEqual(f.calls(), ['attach', 'verify', 'describe', 'lipo', 'detach']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);

  assert.notEqual(f.run(undefined, { TEST_NO_APP: 1 }).status, 0);
  assert.deepEqual(f.calls(), ['attach', 'detach']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);
});

test('DMG verification rejects missing inputs and cleans up a failed attach', posix, t => {
  const f = fixture(t);
  assert.notEqual(f.run(undefined, {}, 'missing.dmg').status, 0);
  assert.deepEqual(f.calls(), []);
  assert.notEqual(f.run('universal-apple-darwin').status, 0);
  assert.deepEqual(f.calls(), []);

  assert.equal(f.run(undefined, { TEST_ATTACH_FAIL: 1 }).status, 19);
  assert.deepEqual(f.calls(), ['attach']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);

  assert.equal(f.run(undefined, { TEST_ATTACH_FAIL: 2 }).status, 19);
  assert.deepEqual(f.calls(), ['attach', 'detach']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);
});

test('DMG verification releases the mount on cancellation', posix, t => {
  const f = fixture(t);
  assert.equal(f.run(undefined, { TEST_TERMINATE: 1 }).status, 143);
  assert.deepEqual(f.calls(), ['attach', 'verify', 'detach']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);
});

test('DMG verification retries a busy detach and fails if it cannot release the mount', posix, t => {
  const f = fixture(t);
  const busy = f.run(undefined, { TEST_BUSY: 1 });
  assert.equal(busy.status, 0, busy.stderr);
  assert.deepEqual(f.calls().slice(-2), ['detach', 'detach -force']);
  assert.deepEqual(fs.readdirSync(f.tmp), []);

  const stuck = f.run(undefined, { TEST_DETACH_FAIL: 1 });
  assert.notEqual(stuck.status, 0);
  assert.match(stuck.stderr, /无法卸载 DMG/);
  assert.deepEqual(f.calls().slice(-2), ['detach', 'detach -force']);
});
