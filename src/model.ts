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
  /** Index of the paragraph the text belongs to, counting from 0 across the document. */
  paragraph: number;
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
  private paragraphIndex = 0;
  private atParagraphStart = true;

  /** Starts a new paragraph. Empty paragraphs leave gaps in the numbering. */
  paragraph(): void {
    this.paragraphIndex++;
    this.atParagraphStart = true;
  }

  add(story: Story, font: string, text: string): void {
    if (!text) return;
    const last = this.segments.at(-1);
    if (last && !this.atParagraphStart && last.font === font && last.story === story) last.text += text;
    else this.segments.push({ story, paragraph: this.paragraphIndex, font, text });
    this.atParagraphStart = false;
  }

  /** Text kept in a segment of its own, such as a w:sym symbol. */
  addSeparate(story: Story, font: string, text: string): void {
    this.segments.push({ story, paragraph: this.paragraphIndex, font, text });
    this.atParagraphStart = false;
  }
}
