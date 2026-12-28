import { MARKER } from './marker';

/** Whether the file in the app is one of the scratch files. Nothing is run in any other. */
export async function isScratch(host: string): Promise<boolean> {
  if (host === 'word')
    return Word.run(async (context) => {
      const first = context.document.body.paragraphs.getFirst().load({ text: true });
      await context.sync();
      return first.text === MARKER;
    });
  if (host === 'excel')
    return Excel.run(async (context) => {
      const first = context.workbook.worksheets.getFirst().getRange('A1').load({ values: true });
      await context.sync();
      return first.values[0][0] === MARKER;
    });
  return PowerPoint.run(async (context) => {
    const { shapes } = context.presentation.slides.getItemAt(0);
    shapes.load({ type: true });
    await context.sync();
    const texts = shapes.items
      .filter((shape) => ['GeometricShape', 'TextBox'].includes(shape.type))
      .map((shape) => shape.textFrame.textRange.load({ text: true }));
    await context.sync();
    return texts.some((range) => range.text === MARKER);
  });
}
