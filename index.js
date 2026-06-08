const fs = require('fs');
const path = require('path');

const { readPsd, initializeCanvas } = require('ag-psd');
const { createCanvas, ImageData } = require('canvas');

initializeCanvas(
    (width, height) => createCanvas(width, height),
    (data, width, height) => new ImageData(data, width, height)
);

const inputFolder = 'input';
const outputFolder = 'output';

if (!fs.existsSync(outputFolder)) {
    fs.mkdirSync(outputFolder, { recursive: true });
}

function getAllPsdFiles(dir) {
    let results = [];

    if (!fs.existsSync(dir)) return results;

    for (const file of fs.readdirSync(dir)) {
        const filePath = path.join(dir, file);
        const stat = fs.statSync(filePath);

        if (stat.isDirectory()) {
            results = results.concat(getAllPsdFiles(filePath));
        } else if (file.toLowerCase().endsWith('.psd')) {
            results.push(filePath);
        }
    }

    return results;
}

function cleanName(name) {
    return String(name || 'layer')
        .trim()
        .replace(/[\/\\?%*:|"<>]/g, '')
        .replace(/\s+/g, '_');
}

function getUniqueFileBaseName(basePath, name) {
    let finalName = name;
    let count = 1;

    while (
        fs.existsSync(path.join(basePath, `${finalName}.png`)) ||
        fs.existsSync(path.join(basePath, `${finalName}.json`))
    ) {
        finalName = `${name}_${count}`;
        count++;
    }

    return finalName;
}

function getAlphaBounds(canvas) {
    const ctx = canvas.getContext('2d');
    const width = canvas.width;
    const height = canvas.height;

    const imageData = ctx.getImageData(0, 0, width, height);
    const data = imageData.data;

    let minX = width;
    let minY = height;
    let maxX = -1;
    let maxY = -1;

    for (let y = 0; y < height; y++) {
        for (let x = 0; x < width; x++) {
            const alpha = data[(y * width + x) * 4 + 3];

            if (alpha > 0) {
                if (x < minX) minX = x;
                if (y < minY) minY = y;
                if (x > maxX) maxX = x;
                if (y > maxY) maxY = y;
            }
        }
    }

    if (maxX === -1 || maxY === -1) {
        return null;
    }

    return {
        x: minX,
        y: minY,
        width: maxX - minX + 1,
        height: maxY - minY + 1
    };
}

function cropCanvas(sourceCanvas, bounds) {
    const canvas = createCanvas(bounds.width, bounds.height);
    const ctx = canvas.getContext('2d');

    ctx.clearRect(0, 0, bounds.width, bounds.height);

    ctx.drawImage(
        sourceCanvas,
        bounds.x,
        bounds.y,
        bounds.width,
        bounds.height,
        0,
        0,
        bounds.width,
        bounds.height
    );

    return canvas;
}

let globalZ = 0;

async function exportLayer(layer, basePath, prefix = '', parentHidden = false) {
    const isHidden = parentHidden || layer.hidden;

    if (isHidden) return;

    if (layer.children && layer.children.length > 0) {
        for (let i = layer.children.length - 1; i >= 0; i--) {
            await exportLayer(
                layer.children[i],
                basePath,
                prefix + cleanName(layer.name || 'group') + '_',
                isHidden
            );
        }

        return;
    }

    if (!layer.canvas) return;

    const rawCanvas = layer.canvas;
    const bounds = getAlphaBounds(rawCanvas);

    if (!bounds) return;

    const finalCanvas = cropCanvas(rawCanvas, bounds);

    const left = (layer.left || 0) + bounds.x;
    const top = (layer.top || 0) + bounds.y;

    const zIndex = globalZ++;

    const rawName = cleanName(prefix + (layer.name || `layer_${zIndex}`));
    const name = getUniqueFileBaseName(basePath, rawName);

    fs.writeFileSync(
        path.join(basePath, `${name}.png`),
        finalCanvas.toBuffer('image/png')
    );

    fs.writeFileSync(
        path.join(basePath, `${name}.json`),
        JSON.stringify({
            left,
            top,
            width: finalCanvas.width,
            height: finalCanvas.height,
            zIndex,
            opacity: layer.opacity ?? 255,
            hidden: layer.hidden ?? false,
            blendMode: layer.blendMode || 'normal',
            hasEffects: !!layer.effects,
            originalName: layer.name || null
        }, null, 2)
    );

    console.log(`✔ Saved: ${name} (z=${zIndex})`);
}

(async () => {
    try {
        const files = getAllPsdFiles(inputFolder);

        if (files.length === 0) {
            console.log('❌ Không tìm thấy file PSD nào');
            return;
        }

        for (const file of files) {
            console.log(`\n🚀 Processing: ${file}`);

            globalZ = 0;

            const buffer = fs.readFileSync(file);

            const psd = readPsd(buffer, {
                skipLayerImageData: false,
                skipCompositeImageData: false,
                useImageData: false
            });

            const parentFolder = path.basename(path.dirname(file));
            const psdName = path.parse(file).name;

            const outputPath = path.join(
                outputFolder,
                parentFolder,
                psdName
            );

            fs.mkdirSync(outputPath, { recursive: true });

            fs.writeFileSync(
                path.join(outputPath, '__psd.json'),
                JSON.stringify({
                    width: psd.width,
                    height: psd.height
                }, null, 2)
            );

            if (psd.children && psd.children.length > 0) {
                for (let i = psd.children.length - 1; i >= 0; i--) {
                    await exportLayer(psd.children[i], outputPath);
                }
            }

            console.log(`✅ Done: ${file}`);
        }

        console.log('\n🎉 ALL DONE');
    } catch (err) {
        console.error('\n❌ ERROR:\n');
        console.error(err);
    }
})();