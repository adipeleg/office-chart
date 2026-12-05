const { copyFileSync, mkdirSync } = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');

for (const format of ['xlsx', 'pptx']) {
    const source = path.join(root, 'lib', format, 'templates', `template.${format}`);
    const destination = path.join(root, 'dist', format, 'templates');
    mkdirSync(destination, { recursive: true });
    copyFileSync(source, path.join(destination, `template.${format}`));
}
