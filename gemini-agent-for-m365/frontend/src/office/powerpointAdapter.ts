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
    let selectedSlideLabel = slideCount > 0 ? 'Slide 1' : 'Empty Deck';
    let selectedSlideIndex = 1;
    if (pptApiSupported('1.5') && typeof context.presentation.getSelectedSlides === 'function') {
      try {
        const selected = context.presentation.getSelectedSlides();
        selected.load('items/id');
        await context.sync();
        const selId = String(selected?.items?.[0]?.id || '');
        if (selId) {
          const pos = slides.items.findIndex((s: any) => String(s.id || '') === selId);
          if (pos >= 0) {
            selectedSlideIndex = pos + 1;
            selectedSlideLabel = `Slide ${selectedSlideIndex}`;
          }
        }
      } catch {
        // Host does not support getSelectedSlides; keep Slide 1 default
      }
    }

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
      selection: selectedSlideLabel,
      summary: `PowerPoint presentation (${slideCount} slide(s), selected ${selectedSlideLabel}): ${preview.slice(0, 400)}`,
      data: {
        slideCount,
        selectedSlideIndex,
        slides: slideSummaries,
      },
    };
  });
}

type PptUndoBackup =
  | { kind: 'deleted_slide'; base64: string; prevSlideId: string; position: number }
  | { kind: 'added_slide'; slideId: string }
  | { kind: 'inserted_table'; slideIndex: number; shapeId: string }
  | { kind: 'updated_notes'; slideIndex: number; previousNotes: string };

/** Session-only undo snapshots for PowerPoint actions. */
const PPT_ACTION_BACKUPS = new Map<string, PptUndoBackup>();

export async function revertPowerPointAction(action: ProposedAction): Promise<string> {
  const backup = PPT_ACTION_BACKUPS.get(action.id);
  if (!backup) return 'Action status reverted (no slide snapshot available to restore).';
  return PowerPoint.run(async (context: any) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();

    if (backup.kind === 'deleted_slide') {
      const opts: Record<string, any> = { formatting: 'KeepSourceFormatting' };
      if (backup.prevSlideId) opts.targetSlideId = backup.prevSlideId;
      context.presentation.insertSlidesFromBase64(backup.base64, opts);
      await context.sync();
      PPT_ACTION_BACKUPS.delete(action.id);
      return `Re-inserted the deleted slide at position ${backup.position}.`;
    }

    if (backup.kind === 'added_slide') {
      const target = slides.items.find((s: any) => String(s.id || '') === backup.slideId);
      if (target && typeof target.delete === 'function') {
        target.delete();
        await context.sync();
      }
      PPT_ACTION_BACKUPS.delete(action.id);
      return 'Removed the added slide.';
    }

    if (backup.kind === 'inserted_table') {
      const sl = slides.items[backup.slideIndex];
      if (sl) {
        sl.shapes.load('items/id');
        await context.sync();
        const sh = (sl.shapes.items || []).find((x: any) => String(x.id || '') === backup.shapeId);
        if (sh && typeof sh.delete === 'function') {
          sh.delete();
          await context.sync();
        }
      }
      PPT_ACTION_BACKUPS.delete(action.id);
      return `Removed inserted table from Slide ${backup.slideIndex + 1}.`;
    }

    if (backup.kind === 'updated_notes') {
      const sl = slides.items[backup.slideIndex];
      if (sl?.notesSlide) {
        sl.notesSlide.notesTextFrame.textRange.text = backup.previousNotes;
        await context.sync();
      }
      PPT_ACTION_BACKUPS.delete(action.id);
      return `Restored Speaker Notes on Slide ${backup.slideIndex + 1}.`;
    }

    PPT_ACTION_BACKUPS.delete(action.id);
    return 'Reverted PowerPoint action.';
  });
}

function resolveRequestedSlideIndex(payload: Record<string, any> | undefined, slideCount: number): number {
  const raw = payload?.targetIndex ?? payload?.slideIndex ?? payload?.slide?.index ?? 1;
  return Math.max(0, Math.min((Number(raw) || 1) - 1, Math.max(0, slideCount - 1)));
}

export async function jumpToPowerPointCitation(ref: string): Promise<void> {
  const m = String(ref || '').match(/slide\s*(\d+)/i) || String(ref || '').match(/^(\d+)$/);
  if (!m) return;
  const idx = Math.max(1, Number(m[1]));
  await PowerPoint.run(async (context: any) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    const target = slides.items[idx - 1];
    if (target && typeof context.presentation.setSelectedSlides === 'function') {
      context.presentation.setSelectedSlides([target.id]);
      await context.sync();
    }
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
      const idx = resolveRequestedSlideIndex(action.payload, slides.items.length);
      const targetSlide = slides.items[idx];
      if (!targetSlide) throw new Error('No slide available for table insertion.');
      const headers: string[] = Array.isArray(action.payload?.headers) ? action.payload.headers.map(String) : [];
      const rows: string[][] = Array.isArray(action.payload?.rows)
        ? action.payload.rows.map((r: any[]) => r.map(String))
        : [];
      const values = headers.length ? [headers, ...rows] : rows;
      if (values.length === 0 || values[0].length === 0) throw new Error('Table payload is empty.');
      const tblShape = targetSlide.shapes.addTable(values.length, values[0].length, {
        left: 42,
        top: 160,
        width: 636,
        height: Math.min(300, 32 * values.length),
        values,
      });
      if (tblShape?.load) tblShape.load('id');
      await context.sync();
      if (tblShape?.id) {
        PPT_ACTION_BACKUPS.set(action.id, { kind: 'inserted_table', slideIndex: idx, shapeId: String(tblShape.id) });
      }
      return `Inserted native ${values.length}×${values[0].length} table on Slide ${idx + 1}.`;
    }

    if (action.action_type === 'powerpoint_manage_slides') {
      const op = String(action.payload?.operation || '');
      const rawIdx = action.payload?.targetIndex ?? action.payload?.slideIndex;
      const idx = resolveRequestedSlideIndex(action.payload, slides.items.length);
      const targetSlide = slides.items[idx];
      if (!targetSlide) throw new Error('Target slide not found.');
      if (op === 'delete') {
        // Never clamp a delete onto a different slide than the one asked for.
        const requested = Number(rawIdx);
        if (!Number.isInteger(requested) || requested < 1 || requested > slides.items.length) {
          throw new Error(`Slide ${rawIdx} does not exist (deck has ${slides.items.length}). Nothing was deleted.`);
        }
        // Snapshot the slide so Undo can re-insert it; without PowerPointApi 1.8 there is no snapshot, so refuse.
        if (!pptApiSupported('1.8') || typeof targetSlide.exportAsBase64 !== 'function') {
          throw new Error('Deleting a slide needs PowerPointApi 1.8 (slide export) so it can be undone. Delete it manually instead.');
        }
        const exported = targetSlide.exportAsBase64();
        await context.sync();
        const prevId = idx > 0 ? String(slides.items[idx - 1].id) : '';
        PPT_ACTION_BACKUPS.set(action.id, {
          kind: 'deleted_slide',
          base64: String(exported.value),
          prevSlideId: prevId,
          position: idx + 1,
        });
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
      const idx = resolveRequestedSlideIndex(action.payload, slides.items.length);
      const targetSlide = slides.items[idx];
      const notesText = String(action.payload?.notes || '');
      if (!targetSlide) throw new Error('Target slide not found.');
      if (!targetSlide.notesSlide) {
        throw new Error('Speaker notes editing is not exposed by this PowerPoint Office.js host version.');
      }
      let prevNotes = '';
      try {
        targetSlide.notesSlide.notesTextFrame.textRange.load('text');
        await context.sync();
        prevNotes = String(targetSlide.notesSlide.notesTextFrame.textRange.text || '');
      } catch {
        // ignore if host cannot pre-read notes
      }
      targetSlide.notesSlide.notesTextFrame.textRange.text = notesText;
      await context.sync();
      PPT_ACTION_BACKUPS.set(action.id, { kind: 'updated_notes', slideIndex: idx, previousNotes: prevNotes });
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
      if (targetSlide?.id) {
        PPT_ACTION_BACKUPS.set(action.id, { kind: 'added_slide', slideId: String(targetSlide.id) });
      }
    } else {
      const idx = resolveRequestedSlideIndex(action.payload, slides.items.length);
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
