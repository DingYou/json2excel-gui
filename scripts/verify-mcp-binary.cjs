const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const { accessSync, constants, readFileSync } = require('node:fs');
const { resolve } = require('node:path');
const { createInterface } = require('node:readline');

function verifyArchitecture(binary, architecture) {
  assert.ok(architecture === 'x64' || architecture === 'arm64', `Unsupported architecture: ${architecture}`);
  accessSync(binary, constants.X_OK);
  const image = readFileSync(binary);
  const arm = architecture === 'arm64';
  let actual;
  let expected;
  switch (process.platform) {
    case 'darwin':
      assert.equal(image.readUInt32LE(0), 0xfeedfacf, 'Expected a thin 64-bit Mach-O');
      actual = image.readUInt32LE(4);
      expected = arm ? 0x0100000c : 0x01000007;
      break;
    case 'linux':
      assert.equal(image.subarray(0, 6).toString('hex'), '7f454c460201', 'Expected a 64-bit little-endian ELF');
      actual = image.readUInt16LE(18);
      expected = arm ? 183 : 62;
      break;
    case 'win32': {
      assert.equal(image.subarray(0, 2).toString(), 'MZ', 'Missing DOS image signature');
      const header = image.readUInt32LE(0x3c);
      assert.equal(image.readUInt32LE(header), 0x00004550, 'Missing PE signature');
      actual = image.readUInt16LE(header + 4);
      expected = arm ? 0xaa64 : 0x8664;
      break;
    }
    default:
      throw new Error(`Unsupported platform: ${process.platform}`);
  }
  assert.equal(actual, expected, `Expected a ${architecture} MCP binary`);
}

async function verifyStdio(binary) {
  const child = spawn(binary, [], { stdio: ['pipe', 'pipe', 'inherit'], windowsHide: true });
  const exited = new Promise(resolveExit => child.once('close', resolveExit));
  let processError;
  child.on('error', error => { processError = error; });
  child.stdin.on('error', error => { processError = error; });
  const lines = createInterface({ input: child.stdout });
  const responses = lines[Symbol.asyncIterator]();
  const timer = setTimeout(() => {
    processError = new Error('Timed out waiting for MCP over stdio');
    child.kill();
  }, 15_000);

  function send(message) {
    child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', ...message })}\n`);
  }

  async function result(id) {
    const line = await responses.next();
    if (line.done) throw processError || new Error('MCP exited without replying');
    const response = JSON.parse(line.value);
    assert.equal(response.jsonrpc, '2.0');
    assert.equal(response.id, id);
    assert.ok(response.result, JSON.stringify(response));
    return response.result;
  }

  try {
    const version = '2025-11-25';
    send({ id: 1, method: 'initialize', params: {
      protocolVersion: version, capabilities: {}, clientInfo: { name: 'bundle-check', version: '1' },
    } });
    const initialized = await result(1);
    assert.equal(initialized.protocolVersion, version);
    assert.equal(initialized.serverInfo.name, 'json2excel-mcp');
    send({ method: 'notifications/initialized' });
    send({ id: 2, method: 'tools/list' });
    const listed = await result(2);
    assert.deepEqual(listed.tools.map(tool => tool.name).sort(), ['inspect_json', 'json_to_excel']);
    child.stdin.end();
    assert.equal((await responses.next()).done, true, 'Unexpected output after the MCP reply');
    const code = await exited;
    if (processError) throw processError;
    assert.equal(code, 0, 'MCP failed to exit cleanly');
  } finally {
    clearTimeout(timer);
    lines.close();
    child.kill();
    await exited;
  }
}

async function main() {
  const [file, architecture] = process.argv.slice(2);
  assert.ok(file && architecture, 'Usage: node scripts/verify-mcp-binary.cjs <path> <x64|arm64>');
  const binary = resolve(file);
  verifyArchitecture(binary, architecture);
  if (architecture === process.arch) {
    await verifyStdio(binary);
    console.log(`Verified ${architecture} MCP binary and stdio handshake: ${binary}`);
  } else {
    console.log(`Verified ${architecture} MCP binary: ${binary}`);
  }
}

main().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
