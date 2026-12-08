import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const PowerPoint: any;
declare const Office: any;

const MAX_SLIDES_TO_READ = 15;
// Only these shape types have a textFrame. Loading textFrame on a picture, chart, table or group
// fails the whole batch at sync time, so filter by type first.
const TEXT_SHAPE_TYPES = new Set(['geometricshape', 'textbox', 'placeholder']);

function isTextShape(shape: any): boolean {
  return TEXT_SHAPE_TYPES.has(String(shape?.type || '').toLowerCase());
}

function pptApiSupported(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported?.('PowerPointApi', version));
  } catch {
    return false;
  }
}

/** Locate title/body placeholders by placeholder type (locale-independent), falling back to shape names. */
async function findPlaceholders(context: any, shapes: any): Promise<{ title: any | null; body: any | null }> {
  const items: any[] = shapes.items || [];
  if (pptApiSupported('1.8')) {
    const placeholders = items.filter((sh) => String(sh.type || '').toLowerCase() === 'placeholder');
    for (const sh of placeholders) sh.placeholderFormat.load('type');
    if (placeholders.length > 0) await context.sync();
    const typeOf = (sh: any) => String(sh.placeholderFormat?.type || '').toLowerCase();
    const title = placeholders.find((sh) => ['title', 'centertitle', 'verticaltitle'].includes(typeOf(sh))) || null;
    const body =
      placeholders.find((sh) => ['body', 'content', 'verticalbody', 'object'].includes(typeOf(sh))) ||
      placeholders.find((sh) => typeOf(sh) === 'subtitle') ||
      null;
    if (title || body) return { title, body };
  }
  const textItems = items.filter(isTextShape);
  const title = textItems.find((sh) => /title|headline/i.test(String(sh.name || ''))) || null;
  const body =
    textItems.find((sh) => sh !== title && /content|body|text|placeholder|subtitle/i.test(String(sh.name || ''))) || null;
  return { title, body };
}

export async function readPowerPointContext(): Promise<OfficeContextSnapshot> {
  return PowerPoint.run(async (context: any) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();

    const slideCount = slides.items.length;
    const toInspect = slides.items.slice(0, MAX_SLIDES_TO_READ);
    for (const sl of toInspect) {
      sl.shapes.load('items/id,items/name,items/type');
    }
    await context.sync();

    const textLoads: Array<{ slideIdx: number; shape: any }> = [];
    for (let i = 0; i < toInspect.length; i++) {
      for (const sh of toInspect[i].shapes.items || []) {
        if (!isTextShape(sh)) continue;
        sh.textFrame.textRange.load('text');
        textLoads.push({ slideIdx: i, shape: sh });
      }
    }
    if (textLoads.length > 0) {
      await context.sync();
    }

    const slideSummaries: Array<{ index: number; id: string; texts: string[] }> = toInspect.map(
      (sl: any, idx: number) => ({
        index: idx + 1,
        id: String(sl.id || ''),
        texts: [],
      })
    );
    for (const item of textLoads) {
      try {
        const t = String(item.shape.textFrame?.textRange?.text || '').trim();
        if (t) slideSummaries[item.slideIdx].texts.push(t.slice(0, 400));
      } catch {
        // ignore shapes without textFrame
      }
    }

    const preview = slideSummaries
      .slice(0, 5)
      .map((s) => `Slide ${s.index}: ${s.texts[0] || '(no text)'}`)
      .join(' | ');

    return {
      host_app: 'powerpoint',
      file_name: 'Active PowerPoint Deck',
      active_view: `${slideCount} Slide(s)`,
      selection: 'Active Slide',
      summary: `PowerPoint presentation (${slideCount} slide(s)): ${preview.slice(0, 400)}`,
      data: {
        slideCount,
        slides: slideSummaries,
      },
    };
  });
}

/** Session-only undo snapshots for deleted slides (exported .pptx base64 is too large for document settings). */
const DELETED_SLIDE_BACKUPS = new Map<string, { base64: string; prevSlideId: string; position: number }>();

export async function revertPowerPointAction(action: ProposedAction): Promise<string> {
  const backup = DELETED_SLIDE_BACKUPS.get(action.id);
  if (!backup) return 'Action status reverted (no slide snapshot available to restore).';
  return PowerPoint.run(async (context: any) => {
    const opts: Record<string, any> = { formatting: 'KeepSourceFormatting' };
    if (backup.prevSlideId) opts.targetSlideId = backup.prevSlideId;
    context.presentation.insertSlidesFromBase64(backup.base64, opts);
    await context.sync();
    DELETED_SLIDE_BACKUPS.delete(action.id);
    return `Re-inserted the deleted slide at position ${backup.position}.`;
  });
}

export async function applyPowerPointAction(action: ProposedAction): Promise<string> {
  return PowerPoint.run(async (context: any) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();

    if (action.action_type === 'powerpoint_insert_table') {
      if (!pptApiSupported('1.8')) {
        throw new Error('Native PowerPoint tables require PowerPointApi 1.8+.');
      }
      const idx = Math.max(0, Math.min((action.payload?.targetIndex || 1) - 1, Math.max(0, slides.items.length - 1)));
      const targetSlide = slides.items[idx];
      if (!targetSlide) throw new Error('No slide available for table insertion.');
      const headers: string[] = Array.isArray(action.payload?.headers) ? action.payload.headers.map(String) : [];
      const rows: string[][] = Array.isArray(action.payload?.rows)
        ? action.payload.rows.map((r: any[]) => r.map(String))
        : [];
      const values = headers.length ? [headers, ...rows] : rows;
      if (values.length === 0 || values[0].length === 0) throw new Error('Table payload is empty.');
      targetSlide.shapes.addTable(values.length, values[0].length, {
        left: 42,
        top: 160,
        width: 636,
        height: Math.min(300, 32 * values.length),
        values,
      });
      await context.sync();
      return `Inserted native ${values.length}×${values[0].length} table on Slide ${idx + 1}.`;
    }

    if (action.action_type === 'powerpoint_manage_slides') {
      const op = String(action.payload?.operation || '');
      const idx = Math.max(0, Math.min((action.payload?.targetIndex || 1) - 1, slides.items.length - 1));
      const targetSlide = slides.items[idx];
      if (!targetSlide) throw new Error('Target slide not found.');
      if (op === 'delete') {
        // Never clamp a delete onto a different slide than the one asked for.
        const requested = Number(action.payload?.targetIndex);
        if (!Number.isInteger(requested) || requested < 1 || requested > slides.items.length) {
          throw new Error(`Slide ${action.payload?.targetIndex} does not exist (deck has ${slides.items.length}). Nothing was deleted.`);
        }
        // Snapshot the slide so Undo can re-insert it; without PowerPointApi 1.8 there is no snapshot, so refuse.
        if (!pptApiSupported('1.8') || typeof targetSlide.exportAsBase64 !== 'function') {
          throw new Error('Deleting a slide needs PowerPointApi 1.8 (slide export) so it can be undone. Delete it manually instead.');
        }
        const exported = targetSlide.exportAsBase64();
        await context.sync();
        const prevId = idx > 0 ? String(slides.items[idx - 1].id) : '';
        DELETED_SLIDE_BACKUPS.set(action.id, { base64: String(exported.value), prevSlideId: prevId, position: idx + 1 });
        targetSlide.delete();
        await context.sync();
        return `Deleted Slide ${idx + 1}. Undo re-inserts it until this pane is closed.`;
      }
      if (op === 'move' && typeof targetSlide.moveTo === 'function') {
        const dest = Math.max(0, Math.min((action.payload?.toIndex || 1) - 1, slides.items.length - 1));
        targetSlide.moveTo(dest);
        await context.sync();
        return `Moved Slide ${idx + 1} to position ${dest + 1}.`;
      }
      throw new Error(`Slide operation '${op}' is not supported on this PowerPoint host.`);
    }

    if (action.action_type === 'powerpoint_set_notes') {
      const idx = Math.max(0, Math.min((action.payload?.targetIndex || 1) - 1, slides.items.length - 1));
      const targetSlide = slides.items[idx];
      const notesText = String(action.payload?.notes || '');
      if (!targetSlide) throw new Error('Target slide not found.');
      if (!targetSlide.notesSlide) {
        throw new Error('Speaker notes editing is not exposed by this PowerPoint Office.js host version.');
      }
      targetSlide.notesSlide.notesTextFrame.textRange.text = notesText;
      await context.sync();
      return `Updated Speaker Notes on Slide ${idx + 1}.`;
    }

    const slideSpec = action.payload?.slide;
    if (!slideSpec) return 'No slide payload found.';

    let targetSlide: any;
    if (action.action_type === 'powerpoint_add_slide' || slides.items.length === 0) {
      // Attempt to add using the presentation's Slide Master "Title and Content" layout when supported
      let addedWithLayout = false;
      try {
        const masters = context.presentation.slideMasters;
        masters.load('items/id,items/layouts/items/id,items/layouts/items/name');
        await context.sync();
        const master = masters.items?.[0];
        const layout =
          master?.layouts?.items?.find((l: any) => /title.*content|content/i.test(String(l.name || ''))) ||
          master?.layouts?.items?.[0];
        if (master && layout) {
          slides.add({ slideMasterId: master.id, layoutId: layout.id });
          addedWithLayout = true;
        }
      } catch {
        // Host version does not support slideMasters/layoutId options
      }
      if (!addedWithLayout) {
        slides.add();
      }
      await context.sync();
      slides.load('items/id');
      await context.sync();
      targetSlide = slides.items[slides.items.length - 1];
    } else {
      const idx = Math.max(0, Math.min((action.payload?.targetIndex || 1) - 1, slides.items.length - 1));
      targetSlide = slides.items[idx];
    }

    // Inspect existing shapes/placeholders so we populate placeholders in place instead of stacking boxes
    const shapes = targetSlide.shapes;
    shapes.load('items/id,items/name,items/type');
    await context.sync();

    const titleText = [slideSpec.eyebrow, slideSpec.headline, slideSpec.subtitle].filter(Boolean).join('\n');
    const bullets: string[] = (slideSpec.bullets || []).map((b: string) => String(b).replace(/^\s*[•\-–]\s*/, ''));
    // Placeholders apply the layout's own bullet style; only free text boxes need a literal "•".
    const placeholderBulletsText = bullets.join('\n');
    const bulletsText = bullets.map((b) => `• ${b}`).join('\n');

    const { title: titleShape, body: bodyShape } = await findPlaceholders(context, shapes);

    if (titleShape && titleText) {
      try {
        titleShape.textFrame.textRange.text = titleText;
      } catch {
        const headlineBox = shapes.addTextBox(titleText, { left: 42, top: 24, width: 636, height: 92 });
        headlineBox.textFrame.textRange.font.size = 18;
        headlineBox.textFrame.textRange.font.bold = true;
      }
    } else if (titleText) {
      const headlineBox = shapes.addTextBox(titleText, { left: 42, top: 24, width: 636, height: 92 });
      headlineBox.textFrame.textRange.font.size = 18;
      headlineBox.textFrame.textRange.font.bold = true;
    }

    if (bulletsText) {
      if (bodyShape) {
        try {
          bodyShape.textFrame.textRange.text = placeholderBulletsText;
        } catch {
          const bodyBox = shapes.addTextBox(bulletsText, { left: 42, top: 130, width: 636, height: 180 });
          bodyBox.textFrame.textRange.font.size = 13;
        }
      } else {
        const bodyBox = shapes.addTextBox(bulletsText, { left: 42, top: 130, width: 636, height: 180 });
        bodyBox.textFrame.textRange.font.size = 13;
      }
    }

    await context.sync();
    return `${action.action_type === 'powerpoint_add_slide' ? 'Added' : 'Updated'} PowerPoint slide "${slideSpec.headline || 'Slide'}".`;
  });
}
