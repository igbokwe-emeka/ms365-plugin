import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const PowerPoint: any;

export async function readPowerPointContext(): Promise<OfficeContextSnapshot> {
  return PowerPoint.run(async (context: any) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();

    return {
      host_app: 'powerpoint',
      file_name: 'Active PowerPoint Deck',
      active_view: `${slides.items.length} Slide(s)`,
      selection: 'Active Slide',
      summary: `PowerPoint presentation with ${slides.items.length} slide(s) inheriting active Slide Master.`,
      data: { slideCount: slides.items.length },
    };
  });
}

export async function applyPowerPointAction(action: ProposedAction): Promise<string> {
  return PowerPoint.run(async (context: any) => {
    const slideSpec = action.payload?.slide;
    if (!slideSpec) return 'No slide payload found.';

    const slides = context.presentation.slides;
    slides.load('items');
    await context.sync();

    let targetSlide: any;
    if (action.action_type === 'powerpoint_add_slide' || slides.items.length === 0) {
      slides.add();
      await context.sync();
      slides.load('items');
      await context.sync();
      targetSlide = slides.items[slides.items.length - 1];
    } else {
      const idx = Math.max(0, Math.min((action.payload?.targetIndex || 1) - 1, slides.items.length - 1));
      targetSlide = slides.items[idx];
    }

    const shapes = targetSlide.shapes;
    const headlineBox = shapes.addTextBox(
      `${slideSpec.eyebrow || ''}\n${slideSpec.headline || ''}\n${slideSpec.subtitle || ''}`,
      { left: 42, top: 24, width: 636, height: 92 }
    );
    headlineBox.textFrame.textRange.font.size = 18;
    headlineBox.textFrame.textRange.font.bold = true;

    const bulletsText = (slideSpec.bullets || []).map((b: string) => `• ${b}`).join('\n');
    if (bulletsText) {
      const bodyBox = shapes.addTextBox(bulletsText, { left: 42, top: 130, width: 636, height: 180 });
      bodyBox.textFrame.textRange.font.size = 13;
    }

    await context.sync();
    return `${action.action_type === 'powerpoint_add_slide' ? 'Added' : 'Updated'} PowerPoint slide "${slideSpec.headline}" inheriting Slide Master.`;
  });
}
