/**
 * Word event handlers unit tests
 *
 * 测试 Word 事件处理器的核心功能。
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { GetSelectedContentHandler, InsertTextHandler, ReplaceSelectionHandler, ReplaceTextHandler, GetStylesHandler, GetVisibleContentHandler, GetDocumentStructureHandler, GetDocumentStatsHandler, GetSelectionHandler, MoveCursorHandler, SelectTextHandler } from '@/socketio/handlers/word-handlers';
import * as selectedContent from '@/word-tools/selectedContent';
import * as replaceSelection from '@/word-tools/replaceSelection';
import * as replaceText from '@/word-tools/replaceText';
import * as styles from '@/word-tools/styles';
import * as visibleContent from '@/word-tools/visibleContent';
import * as documentStructure from '@/word-tools/documentStructure';
import * as documentStats from '@/word-tools/documentStats';
import * as cursorControl from '@/word-tools/cursorControl';
import * as selectText from '@/word-tools/selectText';
import { ErrorCodes } from '@office4ai/shared';

// Mock Word API functions
vi.mock('@/word-tools/selectedContent', () => ({
  getSelectedContent: vi.fn(),
}));

vi.mock('@/word-tools/replaceSelection', () => ({
  replaceSelection: vi.fn(),
}));

vi.mock('@/word-tools/replaceText', () => ({
  replaceText: vi.fn(),
}));

vi.mock('@/word-tools/styles', () => ({
  getDocumentStyles: vi.fn(),
}));

vi.mock('@/word-tools/visibleContent', () => ({
  getVisibleContentForSocket: vi.fn(),
}));

vi.mock('@/word-tools/documentStats', () => ({
  getDocumentStats: vi.fn(),
}));

vi.mock('@/word-tools/documentStructure', () => ({
  getDocumentStructureStats: vi.fn(),
}));

vi.mock('@/word-tools/cursorControl', () => ({
  getSelection: vi.fn(),
  moveCursor: vi.fn(),
}));

vi.mock('@/word-tools/selectText', () => ({
  selectText: vi.fn(),
}));

// Mock Word.run globally
global.Word = {
  run: vi.fn((callback) => {
    let insertedRange: any = null;

    const mockContext = {
      document: {
        getSelection: vi.fn(() => ({
          text: 'Mock selection',
          load: vi.fn(),
          insertText: vi.fn((text: string) => {
            insertedRange = {
              font: {},
              text,
              load: vi.fn(),
            };
            return insertedRange;
          }),
        })),
        body: {
          getRange: vi.fn(() => ({
            insertText: vi.fn((text: string) => {
              insertedRange = {
                font: {},
                text,
                load: vi.fn(),
              };
              return insertedRange;
            }),
          })),
          load: vi.fn(),
        },
        load: vi.fn(),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return Promise.resolve(callback(mockContext));
  }),
} as any;

describe('GetSelectedContentHandler', () => {
  let handler: GetSelectedContentHandler;

  beforeEach(() => {
    handler = new GetSelectedContentHandler();
    vi.clearAllMocks();
  });

  it('should handle get selected content request', async () => {
    const mockContent = {
      text: 'Selected text',
      elements: [],
      metadata: {
        isEmpty: false,
        characterCount: 13,
        paragraphCount: 1,
        tableCount: 0,
        imageCount: 0,
      },
    };

    vi.mocked(selectedContent.getSelectedContent).mockResolvedValue(mockContent);

    const request = {
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      options: { includeText: true },
    };

    // 使用 callback 模式
    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(selectedContent.getSelectedContent).toHaveBeenCalledWith(request.options);
    expect(response).toEqual({
      requestId: 'req-123',
      success: true,
      data: mockContent,
      timestamp: expect.any(Number),
      duration: expect.any(Number),
    });
  });

  it('should handle errors gracefully', async () => {
    vi.mocked(selectedContent.getSelectedContent).mockRejectedValue(
      new Error('Office API error')
    );

    const request = {
      requestId: 'req-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error).toEqual({
      code: ErrorCodes.OFFICE_API_ERROR,
      message: 'Office API error',
    });
  });

  it('should map selection empty errors', async () => {
    vi.mocked(selectedContent.getSelectedContent).mockRejectedValue(
      new Error('Selection is empty')
    );

    const request = {
      requestId: 'req-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.SELECTION_EMPTY);
  });
});

describe('InsertTextHandler', () => {
  let handler: InsertTextHandler;

  beforeEach(() => {
    handler = new InsertTextHandler();
    vi.clearAllMocks();
  });

  it('should insert text at cursor', async () => {
    const request = {
      requestId: 'req-456',
      documentUri: 'file:///test.docx',
      text: 'Hello World',
      location: 'Cursor' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data).toEqual({
      inserted: true,
    });
  });

  it('should insert text at start', async () => {
    const request = {
      requestId: 'req-start',
      documentUri: 'file:///test.docx',
      text: 'Start text',
      location: 'Start' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(Word.run).toHaveBeenCalled();
  });

  it('should insert text at end', async () => {
    const request = {
      requestId: 'req-end',
      documentUri: 'file:///test.docx',
      text: 'End text',
      location: 'End' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(Word.run).toHaveBeenCalled();
  });

  it('should handle Office API errors', async () => {
    (Word.run as any).mockRejectedValue(new Error('Insert failed'));

    const request = {
      requestId: 'req-error',
      documentUri: 'file:///test.docx',
      text: 'Test',
      location: 'Cursor' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});

describe('ReplaceSelectionHandler', () => {
  let handler: ReplaceSelectionHandler;

  beforeEach(() => {
    handler = new ReplaceSelectionHandler();
    vi.clearAllMocks();
  });

  it('should replace selection with text', async () => {
    vi.mocked(replaceSelection.replaceSelection).mockResolvedValue(undefined);

    const request = {
      requestId: 'req-789',
      documentUri: 'file:///test.docx',
      content: {
        text: 'New content',
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(replaceSelection.replaceSelection).toHaveBeenCalledWith({
      text: 'New content',
      format: undefined,
      images: undefined,
      styleName: undefined,
    });
    expect(response.success).toBe(true);
  });

  it('should handle replace errors', async () => {
    vi.mocked(replaceSelection.replaceSelection).mockRejectedValue(
      new Error('Replace failed')
    );

    const request = {
      requestId: 'req-replace-error',
      documentUri: 'file:///test.docx',
      content: {
        text: 'Test',
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});

describe('GetStylesHandler', () => {
  let handler: GetStylesHandler;

  beforeEach(() => {
    handler = new GetStylesHandler();
    vi.clearAllMocks();
  });

  it('should get document styles with default options', async () => {
    const mockStyles = [
      {
        name: '标题一',
        type: 'Paragraph' as const,
        builtIn: true,
        inUse: true,
      },
      {
        name: '正文',
        type: 'Paragraph' as const,
        builtIn: true,
        inUse: true,
      },
    ];

    vi.mocked(styles.getDocumentStyles).mockResolvedValue(mockStyles);

    const request = {
      requestId: 'req-styles-1',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(styles.getDocumentStyles).toHaveBeenCalledWith(undefined);
    expect(response.success).toBe(true);
    expect(response.data).toEqual({ styles: mockStyles });
  });

  it('should get document styles with custom options', async () => {
    const mockStyles = [
      {
        name: 'Custom Style',
        type: 'Character' as const,
        builtIn: false,
        inUse: true,
      },
    ];

    vi.mocked(styles.getDocumentStyles).mockResolvedValue(mockStyles);

    const request = {
      requestId: 'req-styles-2',
      documentUri: 'file:///test.docx',
      options: {
        includeBuiltIn: false,
        includeCustom: true,
        includeUnused: true,
        detailedInfo: false,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(styles.getDocumentStyles).toHaveBeenCalledWith(request.options);
    expect(response.success).toBe(true);
    expect(response.data).toEqual({ styles: mockStyles });
  });

  it('should get styles with detailed info', async () => {
    const mockStyles = [
      {
        name: '标题一',
        type: 'Paragraph' as const,
        builtIn: true,
        inUse: true,
        description: '标题1样式',
      },
    ];

    vi.mocked(styles.getDocumentStyles).mockResolvedValue(mockStyles);

    const request = {
      requestId: 'req-styles-3',
      documentUri: 'file:///test.docx',
      options: {
        detailedInfo: true,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(styles.getDocumentStyles).toHaveBeenCalledWith(request.options);
    expect(response.success).toBe(true);
    expect(response.data.styles[0]).toHaveProperty('description');
  });

  it('should handle Office API errors', async () => {
    vi.mocked(styles.getDocumentStyles).mockRejectedValue(
      new Error('Failed to retrieve styles')
    );

    const request = {
      requestId: 'req-styles-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toBe('Failed to retrieve styles');
  });

  it('should handle validation errors', async () => {
    vi.mocked(styles.getDocumentStyles).mockRejectedValue(
      new Error('Validation failed')
    );

    const request = {
      requestId: 'req-validation-error',
      documentUri: 'file:///test.docx',
      options: {
        includeBuiltIn: 'invalid' as any,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should handle empty styles list', async () => {
    vi.mocked(styles.getDocumentStyles).mockResolvedValue([]);

    const request = {
      requestId: 'req-styles-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data).toEqual({ styles: [] });
    expect(response.data.styles.length).toBe(0);
  });
});

describe('GetVisibleContentHandler', () => {
  let handler: GetVisibleContentHandler;

  beforeEach(() => {
    handler = new GetVisibleContentHandler();
    vi.clearAllMocks();
  });

  it('should handle get visible content request with default options', async () => {
    const mockContentInfo = {
      text: 'Visible content from page 1\n\nVisible content from page 2',
      elements: [
        {
          type: 'text' as const,
          content: {
            id: 'para-0-0',
            type: 'Paragraph',
            text: 'Visible content from page 1',
          },
        },
        {
          type: 'text' as const,
          content: {
            id: 'para-1-0',
            type: 'Paragraph',
            text: 'Visible content from page 2',
          },
        },
      ],
      metadata: {
        isEmpty: false,
        characterCount: 54,
        paragraphCount: 2,
        tableCount: 0,
        imageCount: 0,
      },
    };

    vi.mocked(visibleContent.getVisibleContentForSocket).mockResolvedValue(mockContentInfo);

    const request = {
      requestId: 'req-visible-1',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(visibleContent.getVisibleContentForSocket).toHaveBeenCalledWith(undefined);
    expect(response.success).toBe(true);
    expect(response.data).toEqual(mockContentInfo);
    expect(response.data.metadata?.characterCount).toBe(54);
    expect(response.data.elements[0].type).toBe('text'); // 协议类型
  });

  it('should handle get visible content with custom options', async () => {
    const mockContentInfo = {
      text: 'Text only content',
      elements: [
        {
          type: 'text' as const,
          content: {
            id: 'para-0-0',
            type: 'Paragraph',
            text: 'Text only content',
          },
        },
      ],
      metadata: {
        isEmpty: false,
        characterCount: 18,
        paragraphCount: 1,
        tableCount: 0,
        imageCount: 0,
      },
    };

    vi.mocked(visibleContent.getVisibleContentForSocket).mockResolvedValue(mockContentInfo);

    const request = {
      requestId: 'req-visible-2',
      documentUri: 'file:///test.docx',
      options: {
        includeText: true,
        includeImages: false,
        includeTables: false,
        maxTextLength: 1000,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(visibleContent.getVisibleContentForSocket).toHaveBeenCalledWith(request.options);
    expect(response.success).toBe(true);
    expect(response.data.text).toBe('Text only content');
  });

  it('should handle empty visible content', async () => {
    const mockEmptyContent = {
      text: '',
      elements: [],
      metadata: {
        isEmpty: true,
        characterCount: 0,
        paragraphCount: 0,
        tableCount: 0,
        imageCount: 0,
      },
    };

    vi.mocked(visibleContent.getVisibleContentForSocket).mockResolvedValue(mockEmptyContent);

    const request = {
      requestId: 'req-visible-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.metadata?.isEmpty).toBe(true);
    expect(response.data.elements).toHaveLength(0);
  });

  it('should handle Office API errors', async () => {
    vi.mocked(visibleContent.getVisibleContentForSocket).mockRejectedValue(
      new Error('Failed to get visible content')
    );

    const request = {
      requestId: 'req-visible-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toBe('Failed to get visible content');
  });

  it('should map document not found errors', async () => {
    vi.mocked(visibleContent.getVisibleContentForSocket).mockRejectedValue(
      new Error('Document not found')
    );

    const request = {
      requestId: 'req-visible-notfound',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
  });

  it('should handle validation errors', async () => {
    vi.mocked(visibleContent.getVisibleContentForSocket).mockRejectedValue(
      new Error('Validation failed: Invalid options')
    );

    const request = {
      requestId: 'req-visible-validation',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should include content with multiple element types (protocol format)', async () => {
    const mockContentInfo = {
      text: 'Paragraph text',
      elements: [
        {
          type: 'text' as const,
          content: {
            id: 'para-0-0',
            type: 'Paragraph',
            text: 'Paragraph text',
          },
        },
        {
          type: 'table' as const,
          content: {
            id: 'table-0-1',
            type: 'Table',
            rowCount: 2,
            columnCount: 3,
          },
        },
        {
          type: 'image' as const,
          content: {
            id: 'img-0-2',
            type: 'InlinePicture',
            width: 100,
            height: 100,
          },
        },
      ],
      metadata: {
        isEmpty: false,
        characterCount: 14,
        paragraphCount: 1,
        tableCount: 1,
        imageCount: 1,
      },
    };

    vi.mocked(visibleContent.getVisibleContentForSocket).mockResolvedValue(mockContentInfo);

    const request = {
      requestId: 'req-visible-mixed',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.elements).toHaveLength(3);
    expect(response.data.elements[0].type).toBe('text'); // 协议类型
    expect(response.data.elements[1].type).toBe('table'); // 协议类型
    expect(response.data.elements[2].type).toBe('image'); // 协议类型
    expect(response.data.metadata?.paragraphCount).toBe(1);
    expect(response.data.metadata?.tableCount).toBe(1);
    expect(response.data.metadata?.imageCount).toBe(1);
  });
});

describe('GetDocumentStatsHandler', () => {
  let handler: GetDocumentStatsHandler;

  beforeEach(() => {
    handler = new GetDocumentStatsHandler();
    vi.clearAllMocks();
  });

  it('should handle get document stats request successfully', async () => {
    const mockDocumentStats = {
      characterCount: 1200,
      characterCountNoSpaces: 1000,
      wordCount: 200,
      paragraphCount: 10,
      pageCount: 1,
      sectionCount: 1,
      tableCount: 2,
      imageCount: 3,
      inlinePictureCount: 3,
      contentControlCount: 0,
      listCount: 1,
      footnoteCount: 0,
      endnoteCount: 0,
      headingCounts: { 1: 2, 2: 1 },
      totalHeadingCount: 3,
    };

    vi.mocked(documentStats.getDocumentStats).mockResolvedValue(mockDocumentStats);

    const request = {
      requestId: 'req-stats-1',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(documentStats.getDocumentStats).toHaveBeenCalledWith();
    expect(response.success).toBe(true);
    expect(response.data).toEqual({
      characterCount: 1000, // characterCountNoSpaces from word-tools
      characterCountWithSpaces: 1200, // characterCount from word-tools
      wordCount: 200,
      paragraphCount: 10,
      pageCount: 1,
    });
    expect(response.timestamp).toBeTypeOf('number');
    expect(response.duration).toBeTypeOf('number');
  });

  it('should map document stats fields correctly', async () => {
    const mockDocumentStats = {
      characterCount: 5000,
      characterCountNoSpaces: 4500,
      wordCount: 800,
      paragraphCount: 50,
      pageCount: 3,
      sectionCount: 5,
      tableCount: 10,
      imageCount: 5,
      inlinePictureCount: 5,
      contentControlCount: 2,
      listCount: 3,
      footnoteCount: 1,
      endnoteCount: 2,
      headingCounts: { 1: 5, 2: 3, 3: 2 },
      totalHeadingCount: 10,
    };

    vi.mocked(documentStats.getDocumentStats).mockResolvedValue(mockDocumentStats);

    const request = {
      requestId: 'req-stats-2',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    // Verify the mapping from word-tools DocumentStats to protocol DocumentStatsResult
    expect(response.data.characterCount).toBe(4500); // characterCountNoSpaces
    expect(response.data.characterCountWithSpaces).toBe(5000); // characterCount
    expect(response.data.wordCount).toBe(800);
    expect(response.data.paragraphCount).toBe(50);
    expect(response.data.pageCount).toBe(3);
  });

  it('should handle empty document stats', async () => {
    const mockEmptyStats = {
      characterCount: 0,
      characterCountNoSpaces: 0,
      wordCount: 0,
      paragraphCount: 0,
      pageCount: 1,
      sectionCount: 1,
      tableCount: 0,
      imageCount: 0,
      inlinePictureCount: 0,
      contentControlCount: 0,
      listCount: 0,
      footnoteCount: 0,
      endnoteCount: 0,
      headingCounts: {},
      totalHeadingCount: 0,
    };

    vi.mocked(documentStats.getDocumentStats).mockResolvedValue(mockEmptyStats);

    const request = {
      requestId: 'req-stats-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.characterCount).toBe(0);
    expect(response.data.wordCount).toBe(0);
    expect(response.data.paragraphCount).toBe(0);
    expect(response.data.pageCount).toBe(1);
  });

  it('should handle Office API errors', async () => {
    vi.mocked(documentStats.getDocumentStats).mockRejectedValue(
      new Error('Failed to get document stats')
    );

    const request = {
      requestId: 'req-stats-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toBe('Failed to get document stats');
  });

  it('should map document not found errors', async () => {
    vi.mocked(documentStats.getDocumentStats).mockRejectedValue(
      new Error('Document not found')
    );

    const request = {
      requestId: 'req-stats-notfound',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
  });

  it('should handle validation errors', async () => {
    vi.mocked(documentStats.getDocumentStats).mockRejectedValue(
      new Error('Validation failed: Invalid request')
    );

    const request = {
      requestId: 'req-stats-validation',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with missing required fields', async () => {
    const request = {
      requestId: 'req-stats-missing-uri',
      // Missing documentUri - should fail schema validation
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with invalid documentUri format', async () => {
    const request = {
      requestId: 'req-stats-invalid-uri',
      documentUri: 'not-a-valid-uri',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should handle request with timestamp', async () => {
    const mockDocumentStats = {
      characterCount: 100,
      characterCountNoSpaces: 90,
      wordCount: 20,
      paragraphCount: 2,
      pageCount: 1,
      sectionCount: 1,
      tableCount: 0,
      imageCount: 0,
      inlinePictureCount: 0,
      contentControlCount: 0,
      listCount: 0,
      footnoteCount: 0,
      endnoteCount: 0,
      headingCounts: {},
      totalHeadingCount: 0,
    };

    vi.mocked(documentStats.getDocumentStats).mockResolvedValue(mockDocumentStats);

    const request = {
      requestId: 'req-stats-timestamp',
      documentUri: 'file:///test.docx',
      timestamp: Date.now(),
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data).toBeDefined();
  });
});

describe('GetDocumentStructureHandler', () => {
  let handler: GetDocumentStructureHandler;

  beforeEach(() => {
    handler = new GetDocumentStructureHandler();
    vi.clearAllMocks();
  });

  it('should handle get document structure request successfully', async () => {
    const mockStructureStats = {
      sectionCount: 1,
      paragraphCount: 50,
      tableCount: 3,
      imageCount: 5,
    };

    vi.mocked(documentStructure.getDocumentStructureStats).mockResolvedValue(mockStructureStats);

    const request = {
      requestId: 'req-structure-1',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(documentStructure.getDocumentStructureStats).toHaveBeenCalledWith();
    expect(response.success).toBe(true);
    expect(response.data).toEqual(mockStructureStats);
    expect(response.data.sectionCount).toBe(1);
    expect(response.data.paragraphCount).toBe(50);
    expect(response.data.tableCount).toBe(3);
    expect(response.data.imageCount).toBe(5);
    expect(response.timestamp).toBeTypeOf('number');
    expect(response.duration).toBeTypeOf('number');
  });

  it('should handle Office API errors', async () => {
    vi.mocked(documentStructure.getDocumentStructureStats).mockRejectedValue(
      new Error('Failed to get document structure')
    );

    const request = {
      requestId: 'req-structure-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toBe('Failed to get document structure');
  });

  it('should map document not found errors', async () => {
    vi.mocked(documentStructure.getDocumentStructureStats).mockRejectedValue(
      new Error('Document not found')
    );

    const request = {
      requestId: 'req-structure-notfound',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
  });

  it('should handle validation errors', async () => {
    vi.mocked(documentStructure.getDocumentStructureStats).mockRejectedValue(
      new Error('Validation failed: Invalid request')
    );

    const request = {
      requestId: 'req-structure-validation',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should handle document with no content', async () => {
    const mockEmptyStats = {
      sectionCount: 1,
      paragraphCount: 0,
      tableCount: 0,
      imageCount: 0,
    };

    vi.mocked(documentStructure.getDocumentStructureStats).mockResolvedValue(mockEmptyStats);

    const request = {
      requestId: 'req-structure-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.paragraphCount).toBe(0);
    expect(response.data.tableCount).toBe(0);
    expect(response.data.imageCount).toBe(0);
  });

  it('should validate request with missing required fields', async () => {
    const request = {
      requestId: 'req-structure-missing-uri',
      // Missing documentUri - should fail schema validation
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });
});

describe('ReplaceTextHandler', () => {
  let handler: ReplaceTextHandler;

  beforeEach(() => {
    handler = new ReplaceTextHandler();
    vi.clearAllMocks();
  });

  it('should replace text successfully with default options', async () => {
    const mockResult = {
      count: 3,
      success: true,
    };

    vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-replace-1',
      documentUri: 'file:///test.docx',
      searchText: 'old text',
      replaceText: 'new text',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(replaceText.replaceText).toHaveBeenCalledWith({
      locator: {
        type: 'search',
        searchText: 'old text',
        searchOptions: {
          matchCase: undefined,
          matchWholeWord: undefined,
        },
      },
      newText: 'new text',
      replaceAll: false,
    });
    expect(response.success).toBe(true);
    expect(response.data.replaceCount).toBe(3);
  });

  it('should replace all occurrences with options', async () => {
    const mockResult = {
      count: 5,
      success: true,
    };

    vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-replace-2',
      documentUri: 'file:///test.docx',
      searchText: 'test',
      replaceText: 'exam',
      options: {
        matchCase: true,
        matchWholeWord: true,
        replaceAll: true,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(replaceText.replaceText).toHaveBeenCalledWith({
      locator: {
        type: 'search',
        searchText: 'test',
        searchOptions: {
          matchCase: true,
          matchWholeWord: true,
        },
      },
      newText: 'exam',
      replaceAll: true,
    });
    expect(response.success).toBe(true);
    expect(response.data.replaceCount).toBe(5);
  });

  it('should handle no matches found', async () => {
    const mockResult = {
      count: 0,
      success: false,
      error: 'No matching text found "nonexistent"',
    };

    vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-replace-3',
      documentUri: 'file:///test.docx',
      searchText: 'nonexistent',
      replaceText: 'replacement',
      options: {
        replaceAll: true,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });

  it('should handle replaceText function error', async () => {
    vi.mocked(replaceText.replaceText).mockRejectedValue(
      new Error('Document not found')
    );

    const request = {
      requestId: 'req-replace-error',
      documentUri: 'file:///test.docx',
      searchText: 'test',
      replaceText: 'replacement',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    // Error contains "document" and "not found", should map to DOCUMENT_NOT_FOUND
    expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
  });

  it('should validate request with missing searchText', async () => {
    const request = {
      requestId: 'req-replace-validation',
      documentUri: 'file:///test.docx',
      replaceText: 'new text',
      // Missing searchText - should fail schema validation
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with empty searchText', async () => {
    const request = {
      requestId: 'req-replace-empty',
      documentUri: 'file:///test.docx',
      searchText: '', // Empty searchText should fail validation
      replaceText: 'new text',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should handle case-sensitive replacement', async () => {
    const mockResult = {
      count: 1,
      success: true,
    };

    vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-replace-case',
      documentUri: 'file:///test.docx',
      searchText: 'Test',
      replaceText: 'Replacement',
      options: {
        matchCase: true,
        replaceAll: false,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(replaceText.replaceText).toHaveBeenCalledWith({
      locator: {
        type: 'search',
        searchText: 'Test',
        searchOptions: {
          matchCase: true,
          matchWholeWord: undefined,
        },
      },
      newText: 'Replacement',
      replaceAll: false,
    });
    expect(response.success).toBe(true);
    expect(response.data.replaceCount).toBe(1);
  });

  describe('ReplaceTextHandler - Schema Validation Tests', () => {
    let handler: ReplaceTextHandler;

    beforeEach(() => {
      handler = new ReplaceTextHandler();
      vi.clearAllMocks();
    });

    it('should validate request with invalid documentUri format', async () => {
      const request = {
        requestId: 'req-replace-invalid-uri',
        documentUri: 'not-a-valid-uri', // Invalid URI format
        searchText: 'test',
        replaceText: 'replacement',
      };

      let response: any;
      const callback = (res: any) => { response = res; };

      await handler.handle(request as any, callback);

      expect(response.success).toBe(false);
      expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
    });

    it('should validate request with wrong type for searchText', async () => {
      const request = {
        requestId: 'req-replace-wrong-type',
        documentUri: 'file:///test.docx',
        searchText: 12345 as any, // Should be string, not number
        replaceText: 'replacement',
      };

      let response: any;
      const callback = (res: any) => { response = res; };

      await handler.handle(request as any, callback);

      expect(response.success).toBe(false);
      expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
    });

    it('should validate request with invalid boolean value for matchCase', async () => {
      const request = {
        requestId: 'req-replace-invalid-bool',
        documentUri: 'file:///test.docx',
        searchText: 'test',
        replaceText: 'replacement',
        options: {
          matchCase: 'yes' as any, // Should be boolean, not string
        },
      };

      let response: any;
      const callback = (res: any) => { response = res; };

      await handler.handle(request as any, callback);

      expect(response.success).toBe(false);
      expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
    });

    it('should apply default values for optional options', async () => {
      const mockResult = {
        count: 1,
        success: true,
      };

      vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

      const request = {
        requestId: 'req-replace-defaults',
        documentUri: 'file:///test.docx',
        searchText: 'test',
        replaceText: 'replacement',
        // No options provided - should use defaults
      };

      let response: any;
      const callback = (res: any) => { response = res; };

      await handler.handle(request, callback);

      expect(replaceText.replaceText).toHaveBeenCalledWith({
        locator: {
          type: 'search',
          searchText: 'test',
          searchOptions: {
            matchCase: undefined,
            matchWholeWord: undefined,
          },
        },
        newText: 'replacement',
        replaceAll: false, // Default value
      });
      expect(response.success).toBe(true);
    });
  });
});

describe('GetSelectionHandler', () => {
  let handler: GetSelectionHandler;

  beforeEach(() => {
    handler = new GetSelectionHandler();
    vi.clearAllMocks();
  });

  it('should handle get selection request', async () => {
    const mockSelection = {
      isEmpty: false,
      type: 'Normal' as const,
      start: 10,
      end: 20,
      text: 'Selected text',
    };

    vi.mocked(cursorControl.getSelection).mockResolvedValue(mockSelection);

    const request = {
      requestId: 'req-selection-001',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(cursorControl.getSelection).toHaveBeenCalled();
    expect(response).toEqual({
      requestId: 'req-selection-001',
      success: true,
      data: mockSelection,
      timestamp: expect.any(Number),
      duration: expect.any(Number),
    });
  });

  it('should handle empty selection', async () => {
    const mockSelection = {
      isEmpty: true,
      type: 'InsertionPoint' as const,
      start: 15,
      end: 15,
      text: '',
    };

    vi.mocked(cursorControl.getSelection).mockResolvedValue(mockSelection);

    const request = {
      requestId: 'req-selection-002',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.isEmpty).toBe(true);
  });

  it('should handle errors gracefully', async () => {
    vi.mocked(cursorControl.getSelection).mockRejectedValue(
      new Error('Office API error')
    );

    const request = {
      requestId: 'req-selection-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});

describe('MoveCursorHandler', () => {
  let handler: MoveCursorHandler;

  beforeEach(() => {
    handler = new MoveCursorHandler();
    vi.clearAllMocks();
  });

  it('should handle absolute mode cursor movement', async () => {
    const mockSelection = {
      isEmpty: true,
      type: 'InsertionPoint' as const,
      start: 100,
      end: 100,
      text: '',
    };

    vi.mocked(cursorControl.moveCursor).mockResolvedValue(mockSelection);

    const request = {
      requestId: 'req-move-001',
      documentUri: 'file:///test.docx',
      mode: 'absolute' as const,
      absolutePosition: 100,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(cursorControl.moveCursor).toHaveBeenCalledWith({
      absolutePosition: 100,
    });
    expect(response.success).toBe(true);
    expect(response.data.start).toBe(100);
  });

  it('should handle relative mode cursor movement', async () => {
    const mockSelection = {
      isEmpty: true,
      type: 'InsertionPoint' as const,
      start: 25,
      end: 25,
      text: '',
    };

    vi.mocked(cursorControl.moveCursor).mockResolvedValue(mockSelection);

    const request = {
      requestId: 'req-move-002',
      documentUri: 'file:///test.docx',
      mode: 'relative' as const,
      relativeOffset: 10,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(cursorControl.moveCursor).toHaveBeenCalledWith({
      relativeOffset: 10,
    });
    expect(response.success).toBe(true);
  });

  it('should handle goTo mode cursor movement', async () => {
    const mockSelection = {
      isEmpty: false,
      type: 'Normal' as const,
      start: 50,
      end: 60,
      text: 'Target line',
    };

    vi.mocked(cursorControl.moveCursor).mockResolvedValue(mockSelection);

    const request = {
      requestId: 'req-move-003',
      documentUri: 'file:///test.docx',
      mode: 'goTo' as const,
      goToTarget: {
        what: 'Line' as const,
        which: 'next' as const,
        count: 1,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(cursorControl.moveCursor).toHaveBeenCalledWith({
      goTo: {
        what: 'Line',
        which: 'next',
        count: 1,
      },
    });
    expect(response.success).toBe(true);
  });

  it('should validate missing required parameters for absolute mode', async () => {
    const request = {
      requestId: 'req-move-validation',
      documentUri: 'file:///test.docx',
      mode: 'absolute' as const,
      // Missing absolutePosition
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should handle API not supported errors (goTo mode on non-Windows)', async () => {
    vi.mocked(cursorControl.moveCursor).mockRejectedValue(
      new Error('API_NOT_AVAILABLE: goTo mode requires WordApiDesktop 1.4')
    );

    const request = {
      requestId: 'req-move-api-error',
      documentUri: 'file:///test.docx',
      mode: 'goTo' as const,
      goToTarget: {
        what: 'Line' as const,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.NOT_IMPLEMENTED);
  });

  it('should handle invalid parameter errors', async () => {
    vi.mocked(cursorControl.moveCursor).mockRejectedValue(
      new Error('INVALID_PARAM: Relative offset results in negative position')
    );

    const request = {
      requestId: 'req-move-invalid',
      documentUri: 'file:///test.docx',
      mode: 'relative' as const,
      relativeOffset: -9999,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.INVALID_PARAM);
  });
});

describe('SelectTextHandler', () => {
  let handler: SelectTextHandler;

  beforeEach(() => {
    handler = new SelectTextHandler();
    vi.clearAllMocks();
  });

  it('should select text with default options', async () => {
    const mockResult = {
      success: true,
      matchCount: 3,
      selectedIndex: 1,
      selectedText: 'test text 1',
      selectionInfo: {
        type: 'Normal' as const,
        start: 10,
        end: 20,
        text: 'test text 1',
        isEmpty: false,
      },
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-001',
      documentUri: 'file:///test.docx',
      searchText: 'test text',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(selectText.selectText).toHaveBeenCalledWith({
      searchText: 'test text',
      searchOptions: undefined,
      selectionMode: undefined,
      selectIndex: undefined,
    });
    expect(response.success).toBe(true);
    expect(response.data).toEqual(mockResult);
    expect(response.timestamp).toBeTypeOf('number');
    expect(response.duration).toBeTypeOf('number');
  });

  it('should select text with search options', async () => {
    const mockResult = {
      success: true,
      matchCount: 1,
      selectedIndex: 1,
      selectedText: 'Test',
      selectionInfo: {
        type: 'Normal' as const,
        start: 0,
        end: 4,
        text: 'Test',
        isEmpty: false,
      },
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-002',
      documentUri: 'file:///test.docx',
      searchText: 'Test',
      searchOptions: {
        matchCase: true,
        matchWholeWord: true,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(selectText.selectText).toHaveBeenCalledWith({
      searchText: 'Test',
      searchOptions: {
        matchCase: true,
        matchWholeWord: true,
      },
      selectionMode: undefined,
      selectIndex: undefined,
    });
    expect(response.success).toBe(true);
    expect(response.data.selectedText).toBe('Test');
  });

  it('should select text with selection mode', async () => {
    const mockResult = {
      success: true,
      matchCount: 5,
      selectedIndex: 3,
      selectedText: 'test text 3',
      selectionInfo: {
        type: 'InsertionPoint' as const,
        start: 30,
        end: 30,
        text: '',
        isEmpty: true,
      },
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-003',
      documentUri: 'file:///test.docx',
      searchText: 'test text',
      selectIndex: 3,
      selectionMode: 'start' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(selectText.selectText).toHaveBeenCalledWith({
      searchText: 'test text',
      searchOptions: undefined,
      selectionMode: 'start',
      selectIndex: 3,
    });
    expect(response.success).toBe(true);
    expect(response.data.selectedIndex).toBe(3);
  });

  it('should return error when text not found (success=false)', async () => {
    const mockResult = {
      success: false,
      matchCount: 0,
      selectedIndex: 0,
      selectedText: '',
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-404',
      documentUri: 'file:///test.docx',
      searchText: 'nonexistent text',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toContain('Text not found');
    expect(response.error?.message).toContain('nonexistent text');
  });

  it('should handle Office API errors', async () => {
    vi.mocked(selectText.selectText).mockRejectedValue(
      new Error('Failed to search document')
    );

    const request = {
      requestId: 'req-select-error',
      documentUri: 'file:///test.docx',
      searchText: 'test',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    expect(response.error?.message).toBe('Failed to search document');
  });

  it('should validate request with missing searchText', async () => {
    const request = {
      requestId: 'req-select-validation',
      documentUri: 'file:///test.docx',
      // Missing searchText - should fail schema validation
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with empty searchText', async () => {
    const request = {
      requestId: 'req-select-empty',
      documentUri: 'file:///test.docx',
      searchText: '', // Empty searchText should fail validation
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with searchText exceeding 255 characters', async () => {
    const request = {
      requestId: 'req-select-too-long',
      documentUri: 'file:///test.docx',
      searchText: 'a'.repeat(256), // Exceeds 255 character limit
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with invalid selectionMode', async () => {
    const request = {
      requestId: 'req-select-invalid-mode',
      documentUri: 'file:///test.docx',
      searchText: 'test',
      selectionMode: 'invalid-mode' as any,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate request with invalid selectIndex (not positive)', async () => {
    const request = {
      requestId: 'req-select-invalid-index',
      documentUri: 'file:///test.docx',
      searchText: 'test',
      selectIndex: 0, // Should be positive
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request as any, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
  });

  it('should validate all selection modes', async () => {
    const mockResult = {
      success: true,
      matchCount: 1,
      selectedIndex: 1,
      selectedText: 'test',
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const modes: Array<'select' | 'start' | 'end'> = ['select', 'start', 'end'];

    for (const mode of modes) {
      const request = {
        requestId: `req-select-mode-${mode}`,
        documentUri: 'file:///test.docx',
        searchText: 'test',
        selectionMode: mode,
      };

      let response: any;
      const callback = (res: any) => { response = res; };

      await handler.handle(request, callback);

      expect(response.success).toBe(true);
      expect(selectText.selectText).toHaveBeenCalledWith(
        expect.objectContaining({
          selectionMode: mode,
        })
      );
      vi.clearAllMocks();
    }
  });

  it('should handle text found with wildcards', async () => {
    const mockResult = {
      success: true,
      matchCount: 2,
      selectedIndex: 1,
      selectedText: 'test123',
      selectionInfo: {
        type: 'Normal' as const,
        start: 5,
        end: 12,
        text: 'test123',
        isEmpty: false,
      },
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-wildcard',
      documentUri: 'file:///test.docx',
      searchText: 't*st',
      searchOptions: {
        matchWildcards: true,
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(selectText.selectText).toHaveBeenCalledWith({
      searchText: 't*st',
      searchOptions: {
        matchWildcards: true,
      },
      selectionMode: undefined,
      selectIndex: undefined,
    });
  });

  it('should handle all search options combined', async () => {
    const mockResult = {
      success: true,
      matchCount: 1,
      selectedIndex: 1,
      selectedText: 'ExactMatch',
      selectionInfo: {
        type: 'Normal' as const,
        start: 0,
        end: 10,
        text: 'ExactMatch',
        isEmpty: false,
      },
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-combined',
      documentUri: 'file:///test.docx',
      searchText: 'ExactMatch',
      searchOptions: {
        matchCase: true,
        matchWholeWord: true,
        matchWildcards: false,
      },
      selectionMode: 'select' as const,
      selectIndex: 1,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data.selectionInfo).toBeDefined();
    expect(response.data.selectionInfo?.type).toBe('Normal');
  });

  it('should return proper error response for document not found', async () => {
    vi.mocked(selectText.selectText).mockRejectedValue(
      new Error('Document not found')
    );

    const request = {
      requestId: 'req-select-doc-error',
      documentUri: 'file:///test.docx',
      searchText: 'test',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
  });

  it('should include duration in response', async () => {
    const mockResult = {
      success: true,
      matchCount: 1,
      selectedIndex: 1,
      selectedText: 'test',
    };

    vi.mocked(selectText.selectText).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-select-duration',
      documentUri: 'file:///test.docx',
      searchText: 'test',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.duration).toBeTypeOf('number');
    expect(response.duration).toBeGreaterThanOrEqual(0);
  });
});
