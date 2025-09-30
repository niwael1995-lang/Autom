try {
  require('./index');
  console.log('index.js loaded (it will attempt to run and may exit if env vars are missing).');
} catch (err) {
  console.error('Failed to load index.js:', err.message);
  process.exit(1);
}
