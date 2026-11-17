/* Generates only new development fixtures, never an existing user's presentation. */
const fs = require('fs');
const path = require('path');
const PptxGenJS = require('pptxgenjs');

async function main() {
  const output = path.resolve(process.argv[2] || 'examples/04-live-demo/slides');
  fs.mkdirSync(output, { recursive: true });
  for (const [channel, color] of [['A', '166534'], ['B', '7C2D12']]) {
    const file = path.join(output, channel.toLowerCase() + '.pptx');
    if (fs.existsSync(file)) throw new Error('Refusing to replace an existing file: ' + file);
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.author = 'MultiPPT';
    pptx.subject = 'Disposable integration test presentation';
    pptx.title = `MultiPPT ${channel}`;
    for (const [index, title] of ['READY', 'LINKED', 'RETURN'].entries()) {
      const slide = pptx.addSlide();
      slide.background = { color: 'FFFFFF' };
      slide.addText(`CHANNEL ${channel}`, { x: 0.65, y: 0.55, w: 9, h: 0.6,
        fontFace: 'Calibri', fontSize: 28, bold: true, color });
      slide.addText(title, { x: 0.65, y: 1.75, w: 9, h: 1.1,
        fontFace: 'Calibri', fontSize: 52, bold: true, color: '171717' });
      slide.addShape(pptx.ShapeType.ellipse, { x: 10.4, y: 1.65, w: 2, h: 2,
        fill: { color }, line: { color } });
      slide.addText(String(index + 1), { x: 10.4, y: 2.03, w: 2, h: 1,
        fontFace: 'Calibri', fontSize: 44, bold: true, align: 'center', color: 'FFFFFF' });
      slide.addText('MultiPPT native playback test', { x: 0.65, y: 4.2, w: 10.5, h: 0.6,
        fontFace: 'Calibri', fontSize: 24, color: '525252' });
      slide.addText('Use the terminal commands or the slideshow arrow keys.', { x: 0.65, y: 5.0,
        w: 11.7, h: 0.8, fontFace: 'Calibri', fontSize: 20, color: '525252' });
      slide.addNotes(`Channel ${channel}, slide ${index + 1}. Generated test fixture only.`);
    }
    await pptx.writeFile({ fileName: file });
    process.stdout.write(file + '\n');
  }
}
main().catch(error => { process.stderr.write(error.message + '\n'); process.exitCode = 1; });
