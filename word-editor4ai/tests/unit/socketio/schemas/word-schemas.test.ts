/**
 * Word Socket.IO Schema Unit Tests
 *
 * 测试所有 Zod schemas 的验证逻辑
 */

import { describe, it, expect } from "vitest";
import {
  GetSelectedContentRequestSchema,
  InsertTextRequestSchema,
  ReplaceSelectionRequestSchema,
  GetStylesRequestSchema,
  GetVisibleContentRequestSchema,
  GetDocumentStructureRequestSchema,
  GetDocumentStatsRequestSchema,
  BaseRequestSchema,
  GetContentOptionsSchema,
  GetStylesOptionsSchema,
  TextFormatSchema,
  ReplaceContentSchema,
  ImageDataSchema,
  SelectTextRequestSchema,
  SelectTextSearchOptionsSchema,
} from "@/socketio/schemas/word-schemas";

describe("Word Socket.IO Schemas", () => {
  // ==========================================================================
  // BaseRequestSchema
  // ==========================================================================
  describe("BaseRequestSchema", () => {
    it("should validate valid base request", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = BaseRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate base request with timestamp", () => {
      const requestWithTimestamp = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: Date.now(),
      };

      const result = BaseRequestSchema.safeParse(requestWithTimestamp);
      expect(result.success).toBe(true);
    });

    it("should fail when requestId is missing", () => {
      const invalidRequest = {
        documentUri: "file:///test.docx",
      };

      const result = BaseRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
      if (!result.success) {
        expect(result.error.issues).toHaveLength(1);
        expect(result.error.issues[0].path).toContain("requestId");
      }
    });

    it("should fail when documentUri is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
      };

      const result = BaseRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is invalid URL", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "not-a-valid-uri",
      };

      const result = BaseRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when timestamp is not positive", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: -1,
      };

      const result = BaseRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // GetSelectedContentRequestSchema
  // ==========================================================================
  describe("GetSelectedContentRequestSchema", () => {
    it("should validate valid request without options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = GetSelectedContentRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {
          includeText: true,
          includeImages: false,
          includeTables: true,
          maxTextLength: 1000,
        },
      };

      const result = GetSelectedContentRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should apply default values to options", () => {
      const requestWithDefaults = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {},
      };

      const result = GetSelectedContentRequestSchema.safeParse(requestWithDefaults);
      expect(result.success).toBe(true);
      if (result.success) {
        expect(result.data.options?.includeText).toBe(true);
        expect(result.data.options?.includeImages).toBe(true);
        expect(result.data.options?.includeTables).toBe(true);
      }
    });

    it("should fail when options.maxTextLength is not positive", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {
          maxTextLength: -1,
        },
      };

      const result = GetSelectedContentRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when requestId is missing", () => {
      const invalidRequest = {
        documentUri: "file:///test.docx",
      };

      const result = GetSelectedContentRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // InsertTextRequestSchema
  // ==========================================================================
  describe("InsertTextRequestSchema", () => {
    it("should validate valid request with text only", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "Hello World",
      };

      const result = InsertTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
      if (result.success) {
        expect(result.data.location).toBe("Cursor"); // Default value
      }
    });

    it("should validate valid request with location", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "Test text",
        location: "Start",
      };

      const result = InsertTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with format", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "Formatted text",
        format: {
          bold: true,
          italic: false,
          fontSize: 14,
          fontName: "Arial",
          color: "#FF0000",
        },
      };

      const result = InsertTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when text is empty", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "",
      };

      const result = InsertTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when location is invalid enum value", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "Test",
        location: "InvalidLocation",
      };

      const result = InsertTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when color format is invalid", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        text: "Test",
        format: {
          color: "invalid-color",
        },
      };

      const result = InsertTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // ReplaceSelectionRequestSchema
  // ==========================================================================
  describe("ReplaceSelectionRequestSchema", () => {
    it("should validate valid request with text content", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        content: {
          text: "New content",
        },
      };

      const result = ReplaceSelectionRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with images", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        content: {
          images: [
            {
              base64:
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
              width: 100,
              height: 100,
            },
          ],
        },
      };

      const result = ReplaceSelectionRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with format", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        content: {
          text: "Formatted replacement",
          format: {
            bold: true,
            color: "#00FF00",
          },
        },
      };

      const result = ReplaceSelectionRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when content is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = ReplaceSelectionRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when image base64 is empty", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        content: {
          images: [
            {
              base64: "",
            },
          ],
        },
      };

      const result = ReplaceSelectionRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when image width is not positive", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        content: {
          images: [
            {
              base64: "valid-base64-string",
              width: -1,
            },
          ],
        },
      };

      const result = ReplaceSelectionRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // GetStylesRequestSchema
  // ==========================================================================
  describe("GetStylesRequestSchema", () => {
    it("should validate valid request without options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = GetStylesRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {
          includeBuiltIn: false,
          includeCustom: true,
          includeUnused: true,
          detailedInfo: true,
        },
      };

      const result = GetStylesRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should apply default values to options", () => {
      const requestWithDefaults = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {},
      };

      const result = GetStylesRequestSchema.safeParse(requestWithDefaults);
      expect(result.success).toBe(true);
      if (result.success) {
        expect(result.data.options?.includeBuiltIn).toBe(true);
        expect(result.data.options?.includeCustom).toBe(true);
        expect(result.data.options?.includeUnused).toBe(false);
        expect(result.data.options?.detailedInfo).toBe(false);
      }
    });

    it("should fail when requestId is missing", () => {
      const invalidRequest = {
        documentUri: "file:///test.docx",
      };

      const result = GetStylesRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
      };

      const result = GetStylesRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // GetVisibleContentRequestSchema
  // ==========================================================================
  describe("GetVisibleContentRequestSchema", () => {
    it("should validate valid request without options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = GetVisibleContentRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {
          includeText: true,
          includeImages: false,
          includeTables: false,
          maxTextLength: 5000,
        },
      };

      const result = GetVisibleContentRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should apply default values to options", () => {
      const requestWithDefaults = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {},
      };

      const result = GetVisibleContentRequestSchema.safeParse(requestWithDefaults);
      expect(result.success).toBe(true);
      if (result.success) {
        expect(result.data.options?.includeText).toBe(true);
        expect(result.data.options?.includeImages).toBe(true);
        expect(result.data.options?.includeTables).toBe(true);
      }
    });

    it("should fail when options.maxTextLength is not positive", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        options: {
          maxTextLength: 0,
        },
      };

      const result = GetVisibleContentRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is invalid", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "invalid-uri",
      };

      const result = GetVisibleContentRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // GetDocumentStructureRequestSchema
  // ==========================================================================
  describe("GetDocumentStructureRequestSchema", () => {
    it("should validate valid request", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = GetDocumentStructureRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with timestamp", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: Date.now(),
      };

      const result = GetDocumentStructureRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when requestId is missing", () => {
      const invalidRequest = {
        documentUri: "file:///test.docx",
      };

      const result = GetDocumentStructureRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
      };

      const result = GetDocumentStructureRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is invalid", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "not-a-url",
      };

      const result = GetDocumentStructureRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when timestamp is negative", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: -100,
      };

      const result = GetDocumentStructureRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // GetDocumentStatsRequestSchema
  // ==========================================================================
  describe("GetDocumentStatsRequestSchema", () => {
    it("should validate valid request", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = GetDocumentStatsRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with timestamp", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: Date.now(),
      };

      const result = GetDocumentStatsRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when requestId is empty string", () => {
      const invalidRequest = {
        requestId: "",
        documentUri: "file:///test.docx",
      };

      const result = GetDocumentStatsRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is not a valid URL", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "invalid-uri-format",
      };

      const result = GetDocumentStatsRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when timestamp is not an integer", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: 123.45,
      };

      const result = GetDocumentStatsRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });

  // ==========================================================================
  // Helper Schemas
  // ==========================================================================
  describe("Helper Schemas", () => {
    describe("TextFormatSchema", () => {
      it("should validate valid format with all fields", () => {
        const validFormat = {
          bold: true,
          italic: false,
          fontSize: 14,
          fontName: "Arial",
          color: "#FF0000",
          underline: "single",
        };

        const result = TextFormatSchema.safeParse(validFormat);
        expect(result.success).toBe(true);
      });

      it("should validate empty format object", () => {
        const result = TextFormatSchema.safeParse({});
        expect(result.success).toBe(true);
      });

      it("should fail when color is not hex format", () => {
        const invalidFormat = {
          color: "red",
        };

        const result = TextFormatSchema.safeParse(invalidFormat);
        expect(result.success).toBe(false);
      });

      it("should fail when fontSize is not positive", () => {
        const invalidFormat = {
          fontSize: 0,
        };

        const result = TextFormatSchema.safeParse(invalidFormat);
        expect(result.success).toBe(false);
      });

      it("should fail when color has invalid hex format", () => {
        const invalidFormat = {
          color: "#FFF", // Invalid, should be 6 digits
        };

        const result = TextFormatSchema.safeParse(invalidFormat);
        expect(result.success).toBe(false);
      });
    });

    describe("ImageDataSchema", () => {
      it("should validate valid image with all fields", () => {
        const validImage = {
          base64:
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
          width: 100,
          height: 100,
          altText: "Test image",
        };

        const result = ImageDataSchema.safeParse(validImage);
        expect(result.success).toBe(true);
      });

      it("should validate valid image with only base64", () => {
        const validImage = {
          base64: "valid-base64-string",
        };

        const result = ImageDataSchema.safeParse(validImage);
        expect(result.success).toBe(true);
      });

      it("should fail when base64 is missing", () => {
        const invalidImage = {
          width: 100,
          height: 100,
        };

        const result = ImageDataSchema.safeParse(invalidImage);
        expect(result.success).toBe(false);
      });

      it("should fail when base64 is empty", () => {
        const invalidImage = {
          base64: "",
        };

        const result = ImageDataSchema.safeParse(invalidImage);
        expect(result.success).toBe(false);
      });

      it("should fail when width is not positive", () => {
        const invalidImage = {
          base64: "valid-base64",
          width: 0,
        };

        const result = ImageDataSchema.safeParse(invalidImage);
        expect(result.success).toBe(false);
      });
    });

    describe("ReplaceContentSchema", () => {
      it("should validate content with text only", () => {
        const validContent = {
          text: "Replacement text",
        };

        const result = ReplaceContentSchema.safeParse(validContent);
        expect(result.success).toBe(true);
      });

      it("should validate content with images and format", () => {
        const validContent = {
          text: "Text",
          images: [
            {
              base64: "valid-base64",
            },
          ],
          format: {
            bold: true,
          },
        };

        const result = ReplaceContentSchema.safeParse(validContent);
        expect(result.success).toBe(true);
      });

      it("should validate empty content object", () => {
        const result = ReplaceContentSchema.safeParse({});
        expect(result.success).toBe(true);
      });

      it("should validate content with only format", () => {
        const validContent = {
          format: {
            italic: true,
            color: "#00FF00",
          },
        };

        const result = ReplaceContentSchema.safeParse(validContent);
        expect(result.success).toBe(true);
      });
    });

    describe("GetContentOptionsSchema", () => {
      it("should apply default values", () => {
        const result = GetContentOptionsSchema.safeParse({});
        expect(result.success).toBe(true);
        if (result.success) {
          expect(result.data.includeText).toBe(true);
          expect(result.data.includeImages).toBe(true);
          expect(result.data.includeTables).toBe(true);
          expect(result.data.includeContentControls).toBe(true);
          expect(result.data.detailedMetadata).toBe(false);
        }
      });

      it("should validate custom options", () => {
        const options = {
          includeText: false,
          includeImages: false,
          includeTables: false,
          includeContentControls: false,
          detailedMetadata: true,
          maxTextLength: 5000,
        };

        const result = GetContentOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });

      it("should fail when maxTextLength is not positive", () => {
        const invalidOptions = {
          maxTextLength: -1,
        };

        const result = GetContentOptionsSchema.safeParse(invalidOptions);
        expect(result.success).toBe(false);
      });

      it("should fail when maxTextLength is zero", () => {
        const invalidOptions = {
          maxTextLength: 0,
        };

        const result = GetContentOptionsSchema.safeParse(invalidOptions);
        expect(result.success).toBe(false);
      });
    });

    describe("GetStylesOptionsSchema", () => {
      it("should apply default values", () => {
        const result = GetStylesOptionsSchema.safeParse({});
        expect(result.success).toBe(true);
        if (result.success) {
          expect(result.data.includeBuiltIn).toBe(true);
          expect(result.data.includeCustom).toBe(true);
          expect(result.data.includeUnused).toBe(false);
          expect(result.data.detailedInfo).toBe(false);
        }
      });

      it("should validate custom options", () => {
        const options = {
          includeBuiltIn: false,
          includeCustom: false,
          includeUnused: true,
          detailedInfo: true,
        };

        const result = GetStylesOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });

      it("should validate partial options with defaults", () => {
        const options = {
          includeBuiltIn: false,
        };

        const result = GetStylesOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
        if (result.success) {
          expect(result.data.includeBuiltIn).toBe(false);
          expect(result.data.includeCustom).toBe(true); // Default
          expect(result.data.includeUnused).toBe(false); // Default
          expect(result.data.detailedInfo).toBe(false); // Default
        }
      });

      it("should validate all options false", () => {
        const options = {
          includeBuiltIn: false,
          includeCustom: false,
          includeUnused: false,
          detailedInfo: false,
        };

        const result = GetStylesOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });
    });

    describe("SelectTextSearchOptionsSchema", () => {
      it("should validate empty search options", () => {
        const result = SelectTextSearchOptionsSchema.safeParse({});
        expect(result.success).toBe(true);
      });

      it("should validate matchCase option", () => {
        const options = {
          matchCase: true,
        };

        const result = SelectTextSearchOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
        if (result.success) {
          expect(result.data.matchCase).toBe(true);
        }
      });

      it("should validate matchWholeWord option", () => {
        const options = {
          matchWholeWord: true,
        };

        const result = SelectTextSearchOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });

      it("should validate matchWildcards option", () => {
        const options = {
          matchWildcards: true,
        };

        const result = SelectTextSearchOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });

      it("should validate all search options", () => {
        const options = {
          matchCase: true,
          matchWholeWord: true,
          matchWildcards: true,
        };

        const result = SelectTextSearchOptionsSchema.safeParse(options);
        expect(result.success).toBe(true);
      });
    });
  });

  // ==========================================================================
  // SelectTextRequestSchema
  // ==========================================================================
  describe("SelectTextRequestSchema", () => {
    it("should validate valid request with required fields only", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with search options", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "Test",
        searchOptions: {
          matchCase: true,
          matchWholeWord: false,
          matchWildcards: false,
        },
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with selection mode", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
        selectionMode: "start",
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with selectIndex", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
        selectIndex: 3,
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should validate valid request with all fields", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        timestamp: Date.now(),
        searchText: "Test",
        searchOptions: {
          matchCase: true,
          matchWholeWord: true,
        },
        selectionMode: "select",
        selectIndex: 2,
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when searchText is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
      if (!result.success) {
        expect(result.error.issues.some((issue) => issue.path.includes("searchText"))).toBe(true);
      }
    });

    it("should fail when searchText is empty string", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when searchText exceeds 255 characters", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "a".repeat(256),
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should accept searchText with exactly 255 characters", () => {
      const validRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "a".repeat(255),
      };

      const result = SelectTextRequestSchema.safeParse(validRequest);
      expect(result.success).toBe(true);
    });

    it("should fail when selectionMode is invalid enum value", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
        selectionMode: "invalid-mode",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when selectIndex is not positive", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
        selectIndex: 0,
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when selectIndex is negative", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "file:///test.docx",
        searchText: "test",
        selectIndex: -1,
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should validate all selection modes", () => {
      const modes = ["select", "start", "end"];

      modes.forEach((mode) => {
        const validRequest = {
          requestId: "req-123",
          documentUri: "file:///test.docx",
          searchText: "test",
          selectionMode: mode,
        };

        const result = SelectTextRequestSchema.safeParse(validRequest);
        expect(result.success).toBe(true);
      });
    });

    it("should fail when requestId is missing", () => {
      const invalidRequest = {
        documentUri: "file:///test.docx",
        searchText: "test",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is missing", () => {
      const invalidRequest = {
        requestId: "req-123",
        searchText: "test",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });

    it("should fail when documentUri is invalid URL", () => {
      const invalidRequest = {
        requestId: "req-123",
        documentUri: "not-a-valid-uri",
        searchText: "test",
      };

      const result = SelectTextRequestSchema.safeParse(invalidRequest);
      expect(result.success).toBe(false);
    });
  });
});
