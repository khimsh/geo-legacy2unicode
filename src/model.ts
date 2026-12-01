/** What the readers produce: a document's text, split where the font changes. */

export type Story =
  | "main"
  | "header"
  | "footer"
  | "headers and footers" // .doc keeps them in one story
  | "footnotes"
  | "endnotes"
  | "comments"
  | "textboxes";

/** Consecutive text in one font within one paragraph. */
export interface Segment {
  story: Story;
  font: string;
  text: string;
}

export interface ReadDocument {
  format: "docx" | "doc";
  segments: Segment[];
  notes: string[];
}

/** Collects segments, joining text that continues the previous one. */
export class SegmentBuilder {
  readonly segments: Segment[] = [];
  private newParagraph = true;

  paragraph(): void {
    this.newParagraph = true;
  }

  add(story: Story, font: string, text: string): void {
    if (!text) return;
    const last = this.segments.at(-1);
    if (last && !this.newParagraph && last.font === font && last.story === story) last.text += text;
    else this.segments.push({ story, font, text });
    this.newParagraph = false;
  }

  /** Text that stands alone, such as a symbol from a w:sym element. */
  addSeparate(story: Story, font: string, text: string): void {
    this.paragraph();
    this.add(story, font, text);
    this.paragraph();
  }
}
