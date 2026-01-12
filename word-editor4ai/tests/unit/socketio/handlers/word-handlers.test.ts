/**
 * Word event handlers unit tests
 *
 * 测试 Word 事件处理器的核心功能。
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { GetSelectedContentHandler, InsertTextHandler, ReplaceSelectionHandler, GetStylesHandler, GetVisibleContentHandler } from '@/socketio/handlers/word-handlers';
import * as selectedContent from '@/word-tools/selectedContent';
import * as replaceSelection from '@/word-tools/replaceSelection';
import * as styles from '@/word-tools/styles';
import * as visibleContent from '@/word-tools/visibleContent';
import { ErrorCodes } from '@office4ai/shared';

// Mock Word API functions
vi.mock('@/word-tools/selectedContent', () => ({
  getSelectedContent: vi.fn(),
}));

vi.mock('@/word-tools/replaceSelection', () => ({
  replaceSelection: vi.fn(),
}));

vi.mock('@/word-tools/styles', () => ({
  getDocumentStyles: vi.fn(),
}));

vi.mock('@/word-tools/visibleContent', () => ({
  getVisibleContentForSocket: vi.fn(),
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
      replaceSelection: true,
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
