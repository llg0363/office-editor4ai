/**
 * Word Socket.IO Integration Tests
 *
 * 测试 Handler + word-tools 的完整集成流程
 */

import { describe, it, expect, vi, beforeEach } from "vitest";
import {
  GetSelectedContentHandler,
  InsertTextHandler,
  ReplaceSelectionHandler,
  ReplaceTextHandler,
  GetStylesHandler,
  GetVisibleContentHandler,
  GetDocumentStructureHandler,
  GetDocumentStatsHandler,
} from "@/socketio/handlers/word-handlers";
import * as selectedContent from "@/word-tools/selectedContent";
import * as insertText from "@/word-tools/insertText";
import * as replaceSelection from "@/word-tools/replaceSelection";
import * as replaceText from "@/word-tools/replaceText";
import * as styles from "@/word-tools/styles";
import * as visibleContent from "@/word-tools/visibleContent";
import * as documentStructure from "@/word-tools/documentStructure";
import * as documentStats from "@/word-tools/documentStats";
import { ErrorCodes } from "@office4ai/shared";

// Mock all word-tools
vi.mock("@/word-tools/selectedContent");
vi.mock("@/word-tools/insertText");
vi.mock("@/word-tools/replaceSelection");
vi.mock("@/word-tools/replaceText");
vi.mock("@/word-tools/styles");
vi.mock("@/word-tools/visibleContent");
vi.mock("@/word-tools/documentStructure");
vi.mock("@/word-tools/documentStats");

describe("Word Socket.IO Integration Tests", () => {
  // ==========================================================================
  // GetSelectedContent Integration Tests
  // ==========================================================================
  describe("GetSelectedContentHandler Integration", () => {
    let handler: GetSelectedContentHandler;

    beforeEach(() => {
      handler = new GetSelectedContentHandler();
      vi.clearAllMocks();
    });

    it("should successfully complete full flow: request -> handler -> word-tools -> response", async () => {
      const mockContent = {
        text: "Selected text content",
        elements: [
          {
            type: "Paragraph" as const,
            id: "para-1",
            text: "Selected text content",
          },
        ],
        metadata: {
          isEmpty: false,
          characterCount: 24,
          paragraphCount: 1,
          tableCount: 0,
          imageCount: 0,
        },
      };

      vi.mocked(selectedContent.getSelectedContent).mockResolvedValue(mockContent);

      const request = {
        requestId: "integration-test-001",
        documentUri: "file:///test.docx",
        options: {
          includeText: true,
          includeImages: true,
          includeTables: false,
          includeContentControls: false,
          detailedMetadata: false,
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools was called with correct parameters
      expect(selectedContent.getSelectedContent).toHaveBeenCalledWith(request.options);
      expect(selectedContent.getSelectedContent).toHaveBeenCalledTimes(1);

      // Verify response structure
      expect(response).toBeDefined();
      expect(response.success).toBe(true);
      expect(response.requestId).toBe(request.requestId);
      expect(response.data).toBeDefined();
      expect(response.data.text).toBe(mockContent.text);
      expect(response.timestamp).toBeTypeOf("number");
      expect(response.duration).toBeTypeOf("number");
      expect(response.duration).toBeGreaterThanOrEqual(0);
    });

    it("should propagate errors from word-tools to handler response", async () => {
      const mockError = new Error("Selection is empty");
      vi.mocked(selectedContent.getSelectedContent).mockRejectedValue(mockError);

      const request = {
        requestId: "integration-test-002",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify error was caught and transformed
      expect(response.success).toBe(false);
      expect(response.error).toBeDefined();
      expect(response.error.code).toBe(ErrorCodes.SELECTION_EMPTY);
      expect(response.error.message).toBeDefined();
      expect(response.timestamp).toBeTypeOf("number");
    });
  });

  // ==========================================================================
  // InsertText Integration Tests
  // ==========================================================================
  describe("InsertTextHandler Integration", () => {
    let handler: InsertTextHandler;

    beforeEach(() => {
      handler = new InsertTextHandler();
      vi.clearAllMocks();
    });

    it("should successfully complete full flow with formatted text", async () => {
      vi.mocked(insertText.insertText).mockResolvedValue({
        inserted: true,
      });

      const request = {
        requestId: "integration-test-003",
        documentUri: "file:///test.docx",
        text: "Formatted text",
        location: "Cursor" as const,
        format: {
          bold: true,
          fontSize: 14,
          color: "#FF0000",
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools was called
      expect(insertText.insertText).toHaveBeenCalledWith({
        text: request.text,
        location: request.location,
        format: request.format,
      });

      // Verify response
      expect(response.success).toBe(true);
      expect(response.data.inserted).toBe(true);
      expect(response.duration).toBeTypeOf("number");
    });

    it("should handle word-tools errors with proper error mapping", async () => {
      vi.mocked(insertText.insertText).mockRejectedValue(new Error("Validation failed"));

      const request = {
        requestId: "integration-test-004",
        documentUri: "file:///test.docx",
        text: "Test",
        location: "Cursor" as const,
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error.code).toBe(ErrorCodes.VALIDATION_ERROR);
    });
  });

  // ==========================================================================
  // ReplaceSelection Integration Tests
  // ==========================================================================
  describe("ReplaceSelectionHandler Integration", () => {
    let handler: ReplaceSelectionHandler;

    beforeEach(() => {
      handler = new ReplaceSelectionHandler();
      vi.clearAllMocks();
    });

    it("should successfully complete full flow with text replacement", async () => {
      vi.mocked(replaceSelection.replaceSelection).mockResolvedValue(undefined);

      const request = {
        requestId: "integration-test-005",
        documentUri: "file:///test.docx",
        content: {
          text: "New replacement text that is longer than zero",
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools was called
      expect(replaceSelection.replaceSelection).toHaveBeenCalledWith({
        text: request.content.text,
        format: undefined,
        images: undefined,
        replaceSelection: true,
      });

      // Verify response
      expect(response.success).toBe(true);
      expect(response.data.replaced).toBe(true);
      expect(response.data.characterCount).toBe(request.content.text.length);
    });

    it("should handle empty selection error from word-tools", async () => {
      vi.mocked(replaceSelection.replaceSelection).mockRejectedValue(
        new Error("Selection is empty")
      );

      const request = {
        requestId: "integration-test-006",
        documentUri: "file:///test.docx",
        content: {
          text: "Test",
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error.code).toBe(ErrorCodes.SELECTION_EMPTY);
    });
  });

  // ==========================================================================
  // GetStyles Integration Tests
  // ==========================================================================
  describe("GetStylesHandler Integration", () => {
    let handler: GetStylesHandler;

    beforeEach(() => {
      handler = new GetStylesHandler();
      vi.clearAllMocks();
    });

    it("should successfully retrieve and transform styles from word-tools", async () => {
      const mockStyles = [
        {
          name: "Heading 1",
          type: "Paragraph" as const,
          builtIn: true,
          inUse: true,
          description: "Heading style",
        },
        {
          name: "Custom Style",
          type: "Character" as const,
          builtIn: false,
          inUse: true,
        },
      ];

      vi.mocked(styles.getDocumentStyles).mockResolvedValue(mockStyles);

      const request = {
        requestId: "integration-test-007",
        documentUri: "file:///test.docx",
        options: {
          includeBuiltIn: true,
          includeCustom: true,
          includeUnused: true,
          detailedInfo: true,
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools was called
      expect(styles.getDocumentStyles).toHaveBeenCalledWith(request.options);

      // Verify response transformation
      expect(response.success).toBe(true);
      expect(response.data).toEqual({ styles: mockStyles });
      expect(response.data.styles).toHaveLength(2);
      expect(response.data.styles[0].description).toBe("Heading style");
    });

    it("should handle empty styles list from word-tools", async () => {
      vi.mocked(styles.getDocumentStyles).mockResolvedValue([]);

      const request = {
        requestId: "integration-test-008",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(true);
      expect(response.data).toEqual({ styles: [] });
      expect(response.data.styles).toHaveLength(0);
    });
  });

  // ==========================================================================
  // GetVisibleContent Integration Tests
  // ==========================================================================
  describe("GetVisibleContentHandler Integration", () => {
    let handler: GetVisibleContentHandler;

    beforeEach(() => {
      handler = new GetVisibleContentHandler();
      vi.clearAllMocks();
    });

    it("should successfully retrieve visible content from word-tools", async () => {
      const mockContent = {
        text: "Visible content from document",
        elements: [
          {
            type: "text" as const,
            content: {
              id: "para-1",
              type: "Paragraph" as const,
              text: "Visible content from document",
            },
          },
        ],
        metadata: {
          isEmpty: false,
          characterCount: 28,
          paragraphCount: 1,
          tableCount: 0,
          imageCount: 0,
        },
      };

      vi.mocked(visibleContent.getVisibleContentForSocket).mockResolvedValue(mockContent);

      const request = {
        requestId: "integration-test-009",
        documentUri: "file:///test.docx",
        options: {
          includeText: true,
          includeImages: false,
          includeTables: false,
          includeContentControls: false,
          detailedMetadata: false,
          maxTextLength: 10000,
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools integration
      expect(visibleContent.getVisibleContentForSocket).toHaveBeenCalledWith(request.options);

      // Verify response
      expect(response.success).toBe(true);
      expect(response.data).toEqual(mockContent);
      expect(response.data.text).toBe(mockContent.text);
      expect(response.data.elements[0].type).toBe("text");
    });

    it("should propagate document not found errors from word-tools", async () => {
      vi.mocked(visibleContent.getVisibleContentForSocket).mockRejectedValue(
        new Error("Document not found")
      );

      const request = {
        requestId: "integration-test-010",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
    });
  });

  // ==========================================================================
  // GetDocumentStructure Integration Tests
  // ==========================================================================
  describe("GetDocumentStructureHandler Integration", () => {
    let handler: GetDocumentStructureHandler;

    beforeEach(() => {
      handler = new GetDocumentStructureHandler();
      vi.clearAllMocks();
    });

    it("should successfully retrieve document structure from word-tools", async () => {
      const mockStructure = {
        sectionCount: 1,
        paragraphCount: 100,
        tableCount: 5,
        imageCount: 3,
      };

      vi.mocked(documentStructure.getDocumentStructureStats).mockResolvedValue(mockStructure);

      const request = {
        requestId: "integration-test-011",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools integration
      expect(documentStructure.getDocumentStructureStats).toHaveBeenCalledWith();

      // Verify response structure
      expect(response.success).toBe(true);
      expect(response.data).toEqual(mockStructure);
      expect(response.data.paragraphCount).toBe(100);
      expect(response.data.tableCount).toBe(5);
      expect(response.data.imageCount).toBe(3);
    });

    it("should handle empty document structure from word-tools", async () => {
      const mockEmptyStructure = {
        sectionCount: 1,
        paragraphCount: 0,
        tableCount: 0,
        imageCount: 0,
      };

      vi.mocked(documentStructure.getDocumentStructureStats).mockResolvedValue(mockEmptyStructure);

      const request = {
        requestId: "integration-test-012",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(true);
      expect(response.data.paragraphCount).toBe(0);
      expect(response.data.tableCount).toBe(0);
      expect(response.data.imageCount).toBe(0);
    });
  });

  // ==========================================================================
  // GetDocumentStats Integration Tests
  // ==========================================================================
  describe("GetDocumentStatsHandler Integration", () => {
    let handler: GetDocumentStatsHandler;

    beforeEach(() => {
      handler = new GetDocumentStatsHandler();
      vi.clearAllMocks();
    });

    it("should successfully retrieve and map document stats from word-tools", async () => {
      const mockStats = {
        characterCount: 1500,
        characterCountNoSpaces: 1250,
        wordCount: 250,
        paragraphCount: 25,
        pageCount: 2,
        sectionCount: 1,
        tableCount: 3,
        imageCount: 2,
        inlinePictureCount: 2,
        contentControlCount: 0,
        listCount: 1,
        footnoteCount: 0,
        endnoteCount: 0,
        headingCounts: { 1: 5, 2: 3 },
        totalHeadingCount: 8,
      };

      vi.mocked(documentStats.getDocumentStats).mockResolvedValue(mockStats);

      const request = {
        requestId: "integration-test-013",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify word-tools integration
      expect(documentStats.getDocumentStats).toHaveBeenCalledWith();

      // Verify field mapping from word-tools to protocol
      expect(response.success).toBe(true);
      expect(response.data.characterCount).toBe(1250); // characterCountNoSpaces
      expect(response.data.characterCountWithSpaces).toBe(1500); // characterCount
      expect(response.data.wordCount).toBe(250);
      expect(response.data.paragraphCount).toBe(25);
      expect(response.data.pageCount).toBe(2);
    });

    it("should handle Office API errors from word-tools", async () => {
      vi.mocked(documentStats.getDocumentStats).mockRejectedValue(
        new Error("Failed to get document stats")
      );

      const request = {
        requestId: "integration-test-014",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error.code).toBe(ErrorCodes.OFFICE_API_ERROR);
      expect(response.error.message).toBe("Failed to get document stats");
    });
  });

  // ==========================================================================
  // Performance Tests
  // ==========================================================================
  describe("Integration Performance Tests", () => {
    it("should complete GetSelectedContent within reasonable time", async () => {
      const handler = new GetSelectedContentHandler();
      vi.clearAllMocks();

      const mockContent = {
        text: "Performance test content",
        elements: [],
        metadata: {
          isEmpty: false,
          characterCount: 24,
          paragraphCount: 1,
          tableCount: 0,
          imageCount: 0,
        },
      };

      vi.mocked(selectedContent.getSelectedContent).mockResolvedValue(mockContent);

      const request = {
        requestId: "perf-test-001",
        documentUri: "file:///test.docx",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      const startTime = performance.now();
      await handler.handle(request, callback);
      const endTime = performance.now();

      expect(response.success).toBe(true);
      expect(response.duration).toBeTypeOf("number");

      // Verify duration is reasonable (< 100ms for mocked function)
      expect(endTime - startTime).toBeLessThan(100);
    });

    it("should handle concurrent requests without interference", async () => {
      const handler1 = new GetSelectedContentHandler();
      const handler2 = new InsertTextHandler();
      vi.clearAllMocks();

      vi.mocked(selectedContent.getSelectedContent).mockResolvedValue({
        text: "Content 1",
        elements: [],
        metadata: {
          isEmpty: false,
          characterCount: 9,
          paragraphCount: 1,
          tableCount: 0,
          imageCount: 0,
        },
      });

      vi.mocked(insertText.insertText).mockResolvedValue({ inserted: true });

      const request1 = {
        requestId: "concurrent-001",
        documentUri: "file:///test.docx",
      };

      const request2 = {
        requestId: "concurrent-002",
        documentUri: "file:///test.docx",
        text: "Concurrent text",
        location: "Cursor" as const,
      };

      let response1: any, response2: any;
      const callback1 = (res: any) => {
        response1 = res;
      };
      const callback2 = (res: any) => {
        response2 = res;
      };

      // Execute concurrent requests
      await Promise.all([
        handler1.handle(request1, callback1),
        handler2.handle(request2, callback2),
      ]);

      // Verify both succeeded
      expect(response1.success).toBe(true);
      expect(response2.success).toBe(true);
      expect(response1.requestId).toBe("concurrent-001");
      expect(response2.requestId).toBe("concurrent-002");
    });
  });

  // ==========================================================================
  // ReplaceTextHandler Integration Tests
  // ==========================================================================
  describe("ReplaceTextHandler Integration", () => {
    let handler: ReplaceTextHandler;

    beforeEach(() => {
      handler = new ReplaceTextHandler();
      vi.clearAllMocks();
    });

    it("should successfully complete full flow: request -> handler -> word-tools -> response", async () => {
      const mockResult = {
        count: 3,
        success: true,
      };

      vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

      const request = {
        requestId: "replace-001",
        documentUri: "file:///test.docx",
        searchText: "old text",
        replaceText: "new text",
        options: {
          matchCase: false,
          matchWholeWord: false,
          replaceAll: true,
        },
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      // Verify full flow
      expect(replaceText.replaceText).toHaveBeenCalledWith({
        locator: {
          type: "search",
          searchText: "old text",
          searchOptions: {
            matchCase: false,
            matchWholeWord: false,
          },
        },
        newText: "new text",
        replaceAll: true,
      });

      expect(response.success).toBe(true);
      expect(response.data.replaceCount).toBe(3);
      expect(response.requestId).toBe("replace-001");
    });

    it("should handle word-tools errors with proper error mapping", async () => {
      vi.mocked(replaceText.replaceText).mockRejectedValue(
        new Error('未找到匹配的文本 "nonexistent"')
      );

      const request = {
        requestId: "replace-error-001",
        documentUri: "file:///test.docx",
        searchText: "nonexistent",
        replaceText: "replacement",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error).toBeDefined();
      expect(response.error.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    });

    it("should map DOCUMENT_NOT_FOUND errors correctly", async () => {
      vi.mocked(replaceText.replaceText).mockRejectedValue(new Error("Document not found"));

      const request = {
        requestId: "replace-doc-error",
        documentUri: "file:///test.docx",
        searchText: "test",
        replaceText: "replacement",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      expect(response.error?.code).toBe(ErrorCodes.DOCUMENT_NOT_FOUND);
    });

    it("should handle validation errors from schema", async () => {
      const request = {
        requestId: "replace-validation-error",
        documentUri: "file:///test.docx",
        // Missing searchText - should fail schema validation
        replaceText: "new text",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request as any, callback);

      expect(response.success).toBe(false);
      expect(response.error?.code).toBe(ErrorCodes.VALIDATION_ERROR);
    });

    it("should handle missing parameter errors", async () => {
      // Test case: word-tools returns success=false with error message
      // This should be mapped to OFFICE_API_ERROR by default
      // MISSING_PARAM (4001) is for schema validation errors (empty/missing fields)
      const mockResult = {
        count: 0,
        success: false,
        error: "Parameter validation failed",
      };

      vi.mocked(replaceText.replaceText).mockResolvedValue(mockResult);

      const request = {
        requestId: "replace-missing-param",
        documentUri: "file:///test.docx",
        searchText: "test",
        replaceText: "new text",
      };

      let response: any;
      const callback = (res: any) => {
        response = res;
      };

      await handler.handle(request, callback);

      expect(response.success).toBe(false);
      // word-tools errors without specific mapping default to OFFICE_API_ERROR
      expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
    });
  });
});
