// Launch Electron from plain Node, stripping ELECTRON_RUN_AS_NODE so the
// Electron binary starts as a GUI app even in hosts that set that variable.
const { spawn } = require('child_process');
const electronPath = require('electron');

const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;

const child = spawn(electronPath, [__dirname, ...process.argv.slice(2)], {
  stdio: 'inherit',
  env,
});

child.on('exit', (code, signal) => {
  if (signal) process.kill(process.pid, signal);
  else process.exit(code ?? 0);
});

child.on('error', (error) => {
  console.error('无法启动 Electron:', error);
  process.exit(1);
});
