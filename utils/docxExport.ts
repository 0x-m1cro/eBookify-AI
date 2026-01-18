
import { Document, Packer, Paragraph, HeadingLevel, AlignmentType, PageBreak, ImageRun, TextRun } from 'docx';
import { EbookData, TypographyConfig } from '../types';

export const downloadAsDocx = async (data: EbookData, config: TypographyConfig) => {
  const sections = [];

  // --- 1. TITLE PAGE (Cover Image + Title + Author) ---
  const titlePageChildren: Paragraph[] = [];

  if (data.coverUrl && data.coverUrl.startsWith('data:')) {
    try {
      const parts = data.coverUrl.split(',');
      if (parts.length > 1) {
        const base64Data = parts[1];
        const binaryString = atob(base64Data);
        const bytes = new Uint8Array(binaryString.length);
        for (let i = 0; i < binaryString.length; i++) {
          bytes[i] = binaryString.charCodeAt(i);
        }

        titlePageChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new ImageRun({
                data: bytes,
                transformation: {
                  width: 450,
                  height: 600,
                },
              }),
            ],
          })
        );
      }
    } catch (err) {
      console.error("DOCX cover image export failed:", err);
    }
  }

  titlePageChildren.push(
    new Paragraph({
      text: data.title,
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
      spacing: { before: data.coverUrl ? 400 : 2400 },
    }),
    new Paragraph({
      text: (data.author || "Unknown Author").toUpperCase(),
      alignment: AlignmentType.CENTER,
      spacing: { before: 400 },
    }),
    new Paragraph({
      text: data.genre || "General",
      alignment: AlignmentType.CENTER,
      spacing: { before: 800 },
    }),
    new Paragraph({
      children: [new PageBreak()],
    })
  );

  sections.push({
    properties: {},
    children: titlePageChildren,
  });

  // --- 2. INTRODUCTION (Synopsis) ---
  sections.push({
    properties: {},
    children: [
      new Paragraph({
        text: "Introduction",
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 400, after: 400 },
      }),
      new Paragraph({
        text: data.synopsis,
        spacing: { after: 400 },
        alignment: AlignmentType.JUSTIFY,
      }),
      new Paragraph({
        children: [new PageBreak()],
      }),
    ],
  });

  // --- 3. TABLE OF CONTENTS ---
  const tocChildren: Paragraph[] = [
    new Paragraph({
      text: "Table of Contents",
      heading: HeadingLevel.HEADING_1,
      alignment: AlignmentType.CENTER,
      spacing: { before: 400, after: 800 },
    })
  ];

  data.chapters.forEach((chapter, index) => {
    tocChildren.push(
      new Paragraph({
        children: [
          new TextRun({
            text: `Chapter ${index + 1}: ${chapter.title}`,
            size: 24,
          })
        ],
        spacing: { before: 200 },
        alignment: AlignmentType.LEFT,
      })
    );
  });

  tocChildren.push(new Paragraph({ children: [new PageBreak()] }));

  sections.push({
    properties: {},
    children: tocChildren,
  });

  // --- 4. CHAPTERS ---
  data.chapters.forEach((chapter, index) => {
    const chapterChildren = [
      new Paragraph({
        text: `Chapter ${index + 1}`,
        alignment: AlignmentType.CENTER,
        spacing: { before: 400 },
      }),
      new Paragraph({
        text: chapter.title.toUpperCase(),
        heading: HeadingLevel.HEADING_1,
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 800 },
      }),
    ];

    chapter.content.split('\n\n').forEach(para => {
      chapterChildren.push(
        new Paragraph({
          text: para,
          spacing: { after: 200 },
          alignment: AlignmentType.JUSTIFY,
        })
      );
    });

    if (index < data.chapters.length - 1) {
      chapterChildren.push(new Paragraph({ children: [new PageBreak()] }));
    }

    sections.push({
      properties: {},
      children: chapterChildren,
    });
  });

  const doc = new Document({
    sections: sections,
  });

  const blob = await Packer.toBlob(doc);
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${(data.title || "Ebook").replace(/\s+/g, '_')}.docx`;
  a.click();
  window.URL.revokeObjectURL(url);
};
