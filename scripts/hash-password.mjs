import crypto from "node:crypto";

const password = process.argv[2];

if (!password) {
  console.error('Uporaba: node scripts/hash-password.mjs "VaseGeslo"');
  process.exit(1);
}

const iterations = 100000;
const salt = crypto.randomBytes(16).toString("hex");
const derived = crypto
  .pbkdf2Sync(password, salt, iterations, 32, "sha256")
  .toString("hex");

console.log(`pbkdf2:${iterations}:${salt}:${derived}`);
