import mammoth from 'mammoth';
import type { JSONContent } from '@tiptap/react';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';

type DocChild = Paragraph | Table;

export async function docxBytesToHtml(bytes: Uint8Array): Promise<{ html: string; warnings: string[] }> {
  const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const result = await mammoth.convertToHtml({ arrayBuffer });
  return {
    html: result.value || '<p></p>',
    warnings: result.messages.map((m) => m.message),
  };
}

function normalizeHexColor(color?: string): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (trimmed.startsWith('#')) {
    const hex = trimmed.slice(1);
    if (hex.length === 3) {
      return hex
        .split('')
        .map((c) => c + c)
        .join('')
        .toUpperCase();
    }
    if (hex.length === 6) return hex.toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)/i);
  if (rgbMatch) {
    return [rgbMatch[1], rgbMatch[2], rgbMatch[3]]
      .map((v) => Number(v).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  return undefined;
}

function mapAlignment(align?: string): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  switch (align) {
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.JUSTIFIED;
    case 'left':
      return AlignmentType.LEFT;
    default:
      return undefined;
  }
}

function mapHeadingLevel(level?: number): (typeof HeadingLevel)[keyof typeof HeadingLevel] {
  switch (level) {
    case 1:
      return HeadingLevel.HEADING_1;
    case 2:
      return HeadingLevel.HEADING_2;
    case 3:
      return HeadingLevel.HEADING_3;
    case 4:
      return HeadingLevel.HEADING_4;
    case 5:
      return HeadingLevel.HEADING_5;
    default:
      return HeadingLevel.HEADING_6;
  }
}

function dataUrlToImageRun(src: string): ImageRun | null {
  const match = src.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
  if (!match) return null;
  const rawType = match[1].toLowerCase();
  const imgType: 'png' | 'jpg' | 'gif' = rawType === 'jpeg' ? 'jpg' : (rawType as 'png' | 'jpg' | 'gif');
  const binary = atob(match[2]);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new ImageRun({
    data: bytes,
    type: imgType,
    transformation: {
      width: 420,
      height: 280,
    },
  });
}

function convertInlineNodes(nodes?: JSONContent[]): (TextRun | ImageRun)[] {
  if (!nodes || nodes.length === 0) return [];
  const runs: (TextRun | ImageRun)[] = [];

  for (const node of nodes) {
    if (node.type === 'text') {
      const marks = node.marks ?? [];
      let bold = false;
      let italics = false;
      let underline: { type: (typeof UnderlineType)[keyof typeof UnderlineType] } | undefined;
      let strike = false;
      let color: string | undefined;
      let highlight: 'yellow' | undefined;

      for (const mark of marks) {
        if (mark.type === 'bold') bold = true;
        if (mark.type === 'italic') italics = true;
        if (mark.type === 'underline') underline = { type: UnderlineType.SINGLE };
        if (mark.type === 'strike') strike = true;
        if (mark.type === 'textStyle' && mark.attrs?.color) {
          color = normalizeHexColor(String(mark.attrs.color));
        }
        if (mark.type === 'highlight') {
          highlight = 'yellow';
        }
      }

      runs.push(
        new TextRun({
          text: node.text ?? '',
          bold,
          italics,
          underline,
          strike,
          color,
          highlight,
        }),
      );
    } else if (node.type === 'hardBreak') {
      runs.push(new TextRun({ text: '', break: 1 }));
    } else if (node.type === 'image' && typeof node.attrs?.src === 'string') {
      const imgRun = dataUrlToImageRun(node.attrs.src);
      if (imgRun) runs.push(imgRun);
    }
  }
  return runs;
}

function convertBlockNodes(
  nodes: JSONContent[] | undefined,
  listContext?: { kind: 'bullet' | 'ordered'; level: number },
): DocChild[] {
  if (!nodes) return [];
  const output: DocChild[] = [];

  for (const node of nodes) {
    switch (node.type) {
      case 'heading': {
        output.push(
          new Paragraph({
            heading: mapHeadingLevel(Number(node.attrs?.level ?? 1)),
            alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
            children: convertInlineNodes(node.content),
          }),
        );
        break;
      }

      case 'paragraph': {
        const runs = convertInlineNodes(node.content);
        if (listContext?.kind === 'bullet') {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              bullet: { level: Math.min(listContext.level, 4) },
              children: runs,
            }),
          );
        } else if (listContext?.kind === 'ordered') {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              numbering: { reference: 'default-ordered', level: Math.min(listContext.level, 4) },
              children: runs,
            }),
          );
        } else {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              children: runs,
            }),
          );
        }
        break;
      }

      case 'bulletList': {
        const nextLevel = listContext ? listContext.level + 1 : 0;
        for (const item of node.content ?? []) {
          output.push(...convertBlockNodes(item.content, { kind: 'bullet', level: nextLevel }));
        }
        break;
      }

      case 'orderedList': {
        const nextLevel = listContext ? listContext.level + 1 : 0;
        for (const item of node.content ?? []) {
          output.push(...convertBlockNodes(item.content, { kind: 'ordered', level: nextLevel }));
        }
        break;
      }

      case 'blockquote': {
        for (const child of node.content ?? []) {
          if (child.type === 'paragraph') {
            output.push(
              new Paragraph({
                indent: { left: 480 },
                border: {
                  left: { color: '3B82F6', size: 12, space: 8, style: BorderStyle.SINGLE },
                },
                children: convertInlineNodes(child.content),
              }),
            );
          } else {
            output.push(...convertBlockNodes([child]));
          }
        }
        break;
      }

      case 'image': {
        if (typeof node.attrs?.src === 'string') {
          const imgRun = dataUrlToImageRun(node.attrs.src);
          if (imgRun) {
            output.push(new Paragraph({ children: [imgRun] }));
          }
        }
        break;
      }

      case 'horizontalRule': {
        output.push(
          new Paragraph({
            border: {
              bottom: { color: 'CBD5E1', size: 6, space: 1, style: BorderStyle.SINGLE },
            },
            children: [],
          }),
        );
        break;
      }

      case 'table': {
        const rows: TableRow[] = [];
        for (const rowNode of node.content ?? []) {
          if (rowNode.type !== 'tableRow') continue;
          const cells: TableCell[] = [];
          for (const cellNode of rowNode.content ?? []) {
            const isHeader = cellNode.type === 'tableHeader';
            const cellParagraphs = convertBlockNodes(cellNode.content).filter(
              (c): c is Paragraph => c instanceof Paragraph,
            );
            cells.push(
              new TableCell({
                shading: isHeader
                  ? { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }
                  : undefined,
                borders: {
                  top: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  left: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  right: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                },
                children: cellParagraphs.length > 0 ? cellParagraphs : [new Paragraph({ text: '' })],
              }),
            );
          }
          if (cells.length > 0) {
            rows.push(new TableRow({ children: cells }));
          }
        }
        if (rows.length > 0) {
          output.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows,
            }),
          );
        }
        break;
      }

      default:
        if (node.content) {
          output.push(...convertBlockNodes(node.content, listContext));
        }
    }
  }

  return output;
}

export async function tiptapJsonToDocxBytes(docJson: JSONContent): Promise<Uint8Array> {
  const children = convertBlockNodes(docJson.content);
  const doc = new Document({
    numbering: {
      config: [
        {
          reference: 'default-ordered',
          levels: [0, 1, 2, 3, 4].map((level) => ({
            level,
            format: 'decimal',
            text: `%${level + 1}.`,
            alignment: AlignmentType.START,
            style: {
              paragraph: {
                indent: { left: 720 * (level + 1), hanging: 360 },
              },
            },
          })),
        },
      ],
    },
    sections: [
      {
        properties: {},
        children: children.length > 0 ? children : [new Paragraph({ text: '' })],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  return new Uint8Array(await blob.arrayBuffer());
}
