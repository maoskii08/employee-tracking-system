const { execFileSync } = require('node:child_process');
const { existsSync, readFileSync, writeFileSync } = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..');
const stamp = path.join(root, '.build-commit');
const archiveCommit = '$Format:%H$';

function resolveBuildCommit() {
    let installedCommit;
    try {
        installedCommit = readFileSync(stamp, 'utf8').trim();
    } catch (error) {
        if (error.code !== 'ENOENT') throw error;
    }

    const suppliedCommit = [
        process.env.GIT_COMMIT_SHA, process.env.COMMIT_SHA, archiveCommit, installedCommit
    ].find(value => /^[a-f0-9]{40}$/i.test(value ?? ''));
    if (suppliedCommit) return suppliedCommit.toLowerCase();
    if (!existsSync(path.join(root, '.git'))) return null;

    try {
        const commit = execFileSync('git', ['rev-parse', '--verify', 'HEAD'], {
            cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'], timeout: 2000
        }).trim();
        return /^[a-f0-9]{40}$/i.test(commit) ? commit.toLowerCase() : null;
    } catch {
        return null;
    }
}

if (require.main === module) {
    const commit = resolveBuildCommit();
    if (commit) writeFileSync(stamp, commit + '\n');
}

module.exports = resolveBuildCommit;
