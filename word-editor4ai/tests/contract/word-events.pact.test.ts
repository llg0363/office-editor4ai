/**
 * 文件名: word-events.pact.test.ts
 * 作者: JQQ
 * 创建日期: 2025/1/9
 * 最后修改日期: 2025/1/9
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @pact-foundation/pact, vitest
 * 描述: Word Socket.IO 事件契约测试 | Word Socket.IO event contract tests
 */

import { describe, it, expect } from 'vitest';
import { MatchersV3 } from '@pact-foundation/pact';
import { wordPact, matchers, ErrorCodeMatchers } from './pact-setup';

describe('Word Socket.IO Contract Tests', () => {
  // ==========================================================================
  // word:get:selectedContent 契约测试
  // word:get:selectedContent contract tests
  // ==========================================================================
  describe('word:get:selectedContent', () => {
    it('should receive content info response for successful request', async () => {
      await wordPact
        .addInteraction()
        .given('document has selected content')
        .uponReceiving('a get selected content request')
        .withRequest('POST', '/word/get/selectedContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              options: MatchersV3.like({
                includeText: true,
                includeImages: true,
                includeTables: true,
                includeContentControls: false,
                detailedMetadata: false,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                id: MatchersV3.string(),
                type: MatchersV3.string(),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(),
                paragraphCount: MatchersV3.integer(),
                tableCount: MatchersV3.integer(),
                imageCount: MatchersV3.integer(),
              }),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/selectedContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440000',
                documentUri: 'file:///test.docx',
                options: {
                  includeText: true,
                  includeImages: true,
                  includeTables: true,
                  includeContentControls: false,
                  detailedMetadata: false,
                },
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.text).toBeDefined();
          expect(data.data.elements).toBeDefined();
          expect(data.data.metadata).toBeDefined();
        });
    });

    it('should receive content info response without options', async () => {
      await wordPact
        .addInteraction()
        .given('document has selected content with default options')
        .uponReceiving('a get selected content request without options')
        .withRequest('POST', '/word/get/selectedContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                id: MatchersV3.string(),
                type: MatchersV3.string(),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(),
                paragraphCount: MatchersV3.integer(),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/selectedContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440001',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
        });
    });

    it('should handle empty selection error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has no selection')
        .uponReceiving('a get selected content request with empty selection')
        .withRequest('POST', '/word/get/selectedContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.SELECTION_EMPTY,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/selectedContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440002',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.SELECTION_EMPTY);
        });
    });
  });

  // ==========================================================================
  // word:insert:text 契约测试
  // word:insert:text contract tests
  // ==========================================================================
  describe('word:insert:text', () => {
    it('should receive success response for text insertion at cursor', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready for text insertion')
        .uponReceiving('an insert text request at cursor position')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('Hello World'),
              location: MatchersV3.regex(/^(Cursor|Start|End)$/, 'Cursor'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              inserted: true,
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440003',
              documentUri: 'file:///test.docx',
              text: 'Hello World',
              location: 'Cursor',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.inserted).toBe(true);
        });
    });

    it('should receive success response for text insertion at start', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready for text insertion at start')
        .uponReceiving('an insert text request at document start')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('Start text'),
              location: 'Start',
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              inserted: true,
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440004',
              documentUri: 'file:///test.docx',
              text: 'Start text',
              location: 'Start',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.inserted).toBe(true);
        });
    });

    it('should receive success response for text insertion at end', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready for text insertion at end')
        .uponReceiving('an insert text request at document end')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('End text'),
              location: 'End',
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              inserted: true,
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440005',
              documentUri: 'file:///test.docx',
              text: 'End text',
              location: 'End',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.inserted).toBe(true);
        });
    });

    it('should receive success response for text insertion with formatting', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready for formatted text insertion')
        .uponReceiving('an insert text request with formatting options')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('Formatted text'),
              location: 'Cursor',
              format: MatchersV3.like({
                bold: true,
                italic: false,
                fontSize: 14,
                fontName: 'Arial',
                color: '#FF0000',
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              inserted: true,
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440006',
              documentUri: 'file:///test.docx',
              text: 'Formatted text',
              location: 'Cursor',
              format: {
                bold: true,
                italic: false,
                fontSize: 14,
                fontName: 'Arial',
                color: '#FF0000',
              },
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.inserted).toBe(true);
        });
    });

    it('should handle validation error for empty text', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready but text is invalid')
        .uponReceiving('an insert text request with empty text')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: '',
              location: 'Cursor',
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.VALIDATION_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440007',
              documentUri: 'file:///test.docx',
              text: '',
              location: 'Cursor',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.VALIDATION_ERROR);
        });
    });

    it('should handle Office API error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has Office API error')
        .uponReceiving('an insert text request that causes Office API error')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('Test text'),
              location: 'Cursor',
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.OFFICE_API_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/insert/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440008',
              documentUri: 'file:///test.docx',
              text: 'Test text',
              location: 'Cursor',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.OFFICE_API_ERROR);
        });
    });
  });

  // ==========================================================================
  // word:replace:selection 契约测试
  // word:replace:selection contract tests
  // ==========================================================================
  describe('word:replace:selection', () => {
    it('should receive success response for replacing selection with text', async () => {
      await wordPact
        .addInteraction()
        .given('document has selection')
        .uponReceiving('a replace selection request with text')
        .withRequest('POST', '/word/replace/selection', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              content: {
                text: MatchersV3.string('New replacement text'),
              },
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              replaced: true,
              characterCount: MatchersV3.like(20),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/replace/selection`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440200',
                documentUri: 'file:///test.docx',
                content: {
                  text: 'New replacement text',
                },
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.replaced).toBe(true);
          expect(data.data.characterCount).toBeGreaterThan(0);
        });
    });

    it('should receive success response for replacing selection with formatted text', async () => {
      await wordPact
        .addInteraction()
        .given('document has selection')
        .uponReceiving('a replace selection request with formatted text')
        .withRequest('POST', '/word/replace/selection', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              content: {
                text: MatchersV3.string('Formatted replacement'),
                format: MatchersV3.like({
                  bold: true,
                  italic: false,
                  fontSize: 14,
                  fontName: 'Arial',
                  color: '#FF0000',
                }),
              },
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              replaced: true,
              characterCount: MatchersV3.like(21),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/replace/selection`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440201',
                documentUri: 'file:///test.docx',
                content: {
                  text: 'Formatted replacement',
                  format: {
                    bold: true,
                    italic: false,
                    fontSize: 14,
                    fontName: 'Arial',
                    color: '#FF0000',
                  },
                },
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.replaced).toBe(true);
        });
    });

    it('should handle empty selection error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has no selection')
        .uponReceiving('a replace selection request with empty selection')
        .withRequest('POST', '/word/replace/selection', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              content: {
                text: MatchersV3.string('Test text'),
              },
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.SELECTION_EMPTY,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/replace/selection`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440202',
                documentUri: 'file:///test.docx',
                content: {
                  text: 'Test text',
                },
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.SELECTION_EMPTY);
        });
    });
  });

  // ==========================================================================
  // word:get:styles 契约测试
  // word:get:styles contract tests
  // ==========================================================================
  describe('word:get:styles', () => {
    it('should receive styles response with default options', async () => {
      await wordPact
        .addInteraction()
        .given('document has styles')
        .uponReceiving('a get styles request with default options')
        .withRequest('POST', '/word/get/styles', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              styles: MatchersV3.eachLike({
                name: MatchersV3.string(),
                type: MatchersV3.string(),
                builtIn: MatchersV3.boolean(),
                inUse: MatchersV3.boolean(),
              }),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/get/styles`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440300',
              documentUri: 'file:///test.docx',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.styles).toBeDefined();
          expect(Array.isArray(data.data.styles)).toBe(true);
        });
    });

    it('should receive styles response with custom options', async () => {
      await wordPact
        .addInteraction()
        .given('document has styles')
        .uponReceiving('a get styles request with custom options')
        .withRequest('POST', '/word/get/styles', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              options: MatchersV3.like({
                includeBuiltIn: false,
                includeCustom: true,
                includeUnused: true,
                detailedInfo: false,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              styles: MatchersV3.eachLike({
                name: MatchersV3.string(),
                type: MatchersV3.string(),
                builtIn: MatchersV3.boolean(),
                inUse: MatchersV3.boolean(),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/get/styles`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440301',
              documentUri: 'file:///test.docx',
              options: {
                includeBuiltIn: false,
                includeCustom: true,
                includeUnused: true,
                detailedInfo: false,
              },
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.styles).toBeDefined();
        });
    });

    it('should receive styles response with detailed info', async () => {
      await wordPact
        .addInteraction()
        .given('document has styles with detailed information')
        .uponReceiving('a get styles request with detailed info option')
        .withRequest('POST', '/word/get/styles', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              options: MatchersV3.like({
                detailedInfo: true,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              styles: MatchersV3.eachLike({
                name: MatchersV3.string(),
                type: MatchersV3.string(),
                builtIn: MatchersV3.boolean(),
                inUse: MatchersV3.boolean(),
                description: MatchersV3.string(),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/get/styles`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440302',
              documentUri: 'file:///test.docx',
              options: {
                detailedInfo: true,
              },
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.styles[0]).toHaveProperty('description');
        });
    });

    it('should handle Office API error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has Office API error')
        .uponReceiving('a get styles request that causes Office API error')
        .withRequest('POST', '/word/get/styles', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.OFFICE_API_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/get/styles`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440303',
              documentUri: 'file:///test.docx',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.OFFICE_API_ERROR);
        });
    });
  });

  // ==========================================================================
  // word:get:visibleContent 契约测试
  // word:get:visibleContent contract tests
  // ==========================================================================
  describe('word:get:visibleContent', () => {
    it('should receive visible content response with default options', async () => {
      await wordPact
        .addInteraction()
        .given('document has visible content')
        .uponReceiving('a get visible content request with default options')
        .withRequest('POST', '/word/get/visibleContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                type: MatchersV3.string(),
                content: MatchersV3.like({
                  id: MatchersV3.string(),
                  type: MatchersV3.string(),
                }),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(),
                paragraphCount: MatchersV3.integer(),
                tableCount: MatchersV3.integer(),
                imageCount: MatchersV3.integer(),
              }),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/visibleContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440400',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.text).toBeDefined();
          expect(data.data.elements).toBeDefined();
          expect(data.data.metadata).toBeDefined();
        });
    });

    it('should receive visible content response with custom options', async () => {
      await wordPact
        .addInteraction()
        .given('document has visible content')
        .uponReceiving('a get visible content request with custom options')
        .withRequest('POST', '/word/get/visibleContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              options: MatchersV3.like({
                includeText: true,
                includeImages: false,
                includeTables: false,
                maxTextLength: 1000,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                type: MatchersV3.string(),
                content: MatchersV3.like({
                  id: MatchersV3.string(),
                  type: MatchersV3.string(),
                }),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(),
                paragraphCount: MatchersV3.integer(),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/visibleContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440401',
                documentUri: 'file:///test.docx',
                options: {
                  includeText: true,
                  includeImages: false,
                  includeTables: false,
                  maxTextLength: 1000,
                },
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.text).toBeDefined();
        });
    });

    it('should handle empty visible content', async () => {
      await wordPact
        .addInteraction()
        .given('document has no visible content')
        .uponReceiving('a get visible content request for empty document')
        .withRequest('POST', '/word/get/visibleContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(''),
              elements: MatchersV3.eachLike({
                type: MatchersV3.string(),
                content: MatchersV3.like({
                  id: MatchersV3.string(),
                  type: MatchersV3.string(),
                }),
              }),
              metadata: MatchersV3.like({
                isEmpty: true,
                characterCount: 0,
                paragraphCount: 0,
                tableCount: 0,
                imageCount: 0,
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/visibleContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440402',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.metadata?.isEmpty).toBe(true);
          expect(data.data.elements).toBeDefined();
        });
    });

    it('should include content with multiple element types', async () => {
      await wordPact
        .addInteraction()
        .given('document has mixed content types')
        .uponReceiving('a get visible content request for document with multiple element types')
        .withRequest('POST', '/word/get/visibleContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                type: MatchersV3.string(),
                content: MatchersV3.like({
                  id: MatchersV3.string(),
                  type: MatchersV3.string(),
                }),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(1),
                paragraphCount: MatchersV3.integer(1),
                tableCount: MatchersV3.integer(1),
                imageCount: MatchersV3.integer(1),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/visibleContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440403',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.elements).toBeDefined();
          expect(data.data.metadata?.paragraphCount).toBeGreaterThan(0);
          expect(data.data.metadata?.tableCount).toBeGreaterThan(0);
          expect(data.data.metadata?.imageCount).toBeGreaterThan(0);
        });
    });

    it('should handle document not found error response', async () => {
      await wordPact
        .addInteraction()
        .given('document not found')
        .uponReceiving('a get visible content request for non-existent document')
        .withRequest('POST', '/word/get/visibleContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.DOCUMENT_NOT_FOUND,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/visibleContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440404',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.DOCUMENT_NOT_FOUND);
        });
    });
  });

  // ==========================================================================
  // word:get:documentStructure 契约测试
  // word:get:documentStructure contract tests
  // ==========================================================================
  describe('word:get:documentStructure', () => {
    it('should receive document structure response for successful request', async () => {
      await wordPact
        .addInteraction()
        .given('document has structure')
        .uponReceiving('a get document structure request')
        .withRequest('POST', '/word/get/documentStructure', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              sectionCount: MatchersV3.integer(),
              paragraphCount: MatchersV3.integer(),
              tableCount: MatchersV3.integer(),
              imageCount: MatchersV3.integer(),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStructure`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440500',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.sectionCount).toBeDefined();
          expect(data.data.paragraphCount).toBeDefined();
          expect(data.data.tableCount).toBeDefined();
          expect(data.data.imageCount).toBeDefined();
        });
    });

    it('should handle document with no content', async () => {
      await wordPact
        .addInteraction()
        .given('document has no content')
        .uponReceiving('a get document structure request for empty document')
        .withRequest('POST', '/word/get/documentStructure', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              sectionCount: 1,
              paragraphCount: 0,
              tableCount: 0,
              imageCount: 0,
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStructure`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440501',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.paragraphCount).toBe(0);
          expect(data.data.tableCount).toBe(0);
          expect(data.data.imageCount).toBe(0);
        });
    });

    it('should handle Office API error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has Office API error')
        .uponReceiving('a get document structure request that causes Office API error')
        .withRequest('POST', '/word/get/documentStructure', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.OFFICE_API_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStructure`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440502',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.OFFICE_API_ERROR);
        });
    });

    it('should handle document not found error response', async () => {
      await wordPact
        .addInteraction()
        .given('document not found')
        .uponReceiving('a get document structure request for non-existent document')
        .withRequest('POST', '/word/get/documentStructure', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.DOCUMENT_NOT_FOUND,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStructure`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440503',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.DOCUMENT_NOT_FOUND);
        });
    });
  });

  // ==========================================================================
  // word:get:documentStats 契约测试
  // word:get:documentStats contract tests
  // ==========================================================================
  describe('word:get:documentStats', () => {
    it('should receive document stats response for successful request', async () => {
      await wordPact
        .addInteraction()
        .given('document has content')
        .uponReceiving('a get document stats request')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              characterCount: MatchersV3.integer(),
              characterCountWithSpaces: MatchersV3.integer(),
              wordCount: MatchersV3.integer(),
              paragraphCount: MatchersV3.integer(),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440100',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data).toBeDefined();
          expect(data.data.characterCount).toBeDefined();
          expect(data.data.characterCountWithSpaces).toBeDefined();
          expect(data.data.wordCount).toBeDefined();
          expect(data.data.paragraphCount).toBeDefined();
        });
    });

    it('should receive document stats response with timestamp', async () => {
      await wordPact
        .addInteraction()
        .given('document has content with timestamp')
        .uponReceiving('a get document stats request with timestamp')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              timestamp: MatchersV3.integer(),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              characterCount: MatchersV3.integer(),
              characterCountWithSpaces: MatchersV3.integer(),
              wordCount: MatchersV3.integer(),
              paragraphCount: MatchersV3.integer(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440101',
                documentUri: 'file:///test.docx',
                timestamp: Date.now(),
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
        });
    });

    it('should receive document stats response including pageCount', async () => {
      await wordPact
        .addInteraction()
        .given('document has multiple pages')
        .uponReceiving('a get document stats request for multi-page document')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              characterCount: MatchersV3.like(1500),
              characterCountWithSpaces: MatchersV3.like(1250),
              wordCount: MatchersV3.like(250),
              paragraphCount: MatchersV3.like(25),
              pageCount: MatchersV3.like(2),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440102',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.pageCount).toBeDefined();
          expect(data.data.pageCount).toBeGreaterThan(0);
        });
    });

    it('should handle validation error for missing documentUri', async () => {
      await wordPact
        .addInteraction()
        .given('request has missing documentUri')
        .uponReceiving('a get document stats request without documentUri')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              // Missing documentUri
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.VALIDATION_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440103',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.VALIDATION_ERROR);
        });
    });

    it('should handle validation error for invalid documentUri format', async () => {
      await wordPact
        .addInteraction()
        .given('request has invalid documentUri format')
        .uponReceiving('a get document stats request with invalid documentUri')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: 'not-a-valid-uri',
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.VALIDATION_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440104',
                documentUri: 'not-a-valid-uri',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error.code).toBe(ErrorCodeMatchers.VALIDATION_ERROR);
        });
    });

    it('should handle Office API error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has Office API error')
        .uponReceiving('a get document stats request that causes Office API error')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.OFFICE_API_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440105',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.OFFICE_API_ERROR);
        });
    });

    it('should handle document not found error response', async () => {
      await wordPact
        .addInteraction()
        .given('document not found')
        .uponReceiving('a get document stats request for non-existent document')
        .withRequest('POST', '/word/get/documentStats', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.DOCUMENT_NOT_FOUND,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/documentStats`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440106',
                documentUri: 'file:///test.docx',
              }),
            }
          );

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.DOCUMENT_NOT_FOUND);
        });
    });
  });

  // ==========================================================================
  // word:replace:text 契约测试
  // word:replace:text contract tests
  // ==========================================================================
  describe('word:replace:text', () => {
    it('should receive replace count in response for successful request', async () => {
      await wordPact
        .addInteraction()
        .given('document has text to replace')
        .uponReceiving('a replace text request')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              searchText: MatchersV3.string('old text'),
              replaceText: MatchersV3.string('new text'),
              options: MatchersV3.like({
                matchCase: false,
                matchWholeWord: false,
                replaceAll: true,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              replaceCount: MatchersV3.integer(3),
            },
            timestamp: MatchersV3.integer(),
            duration: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440200',
              documentUri: 'file:///test.docx',
              searchText: 'old text',
              replaceText: 'new text',
              options: {
                matchCase: false,
                matchWholeWord: false,
                replaceAll: true,
              },
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.replaceCount).toBe(3);
        });
    });

    it('should support case-sensitive replacement', async () => {
      await wordPact
        .addInteraction()
        .given('document has text with case-sensitive match')
        .uponReceiving('a replace text request with matchCase option')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              searchText: MatchersV3.string('Test'),
              replaceText: MatchersV3.string('Replacement'),
              options: MatchersV3.like({
                matchCase: true,
                matchWholeWord: false,
                replaceAll: false,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              replaceCount: MatchersV3.integer(1),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440201',
              documentUri: 'file:///test.docx',
              searchText: 'Test',
              replaceText: 'Replacement',
              options: {
                matchCase: true,
                matchWholeWord: false,
                replaceAll: false,
              },
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.replaceCount).toBeDefined();
        });
    });

    it('should handle validation error for missing searchText', async () => {
      await wordPact
        .addInteraction()
        .given('request has missing required fields')
        .uponReceiving('a replace text request without searchText')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              // Missing searchText - should fail validation
              replaceText: MatchersV3.string('new text'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.MISSING_PARAM,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440202',
              documentUri: 'file:///test.docx',
              replaceText: 'new text',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error.code).toBe(ErrorCodeMatchers.MISSING_PARAM);
        });
    });

    it('should handle empty searchText validation error', async () => {
      await wordPact
        .addInteraction()
        .given('request has empty searchText')
        .uponReceiving('a replace text request with empty searchText')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              searchText: MatchersV3.string(''),
              replaceText: MatchersV3.string('new text'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.VALIDATION_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440203',
              documentUri: 'file:///test.docx',
              searchText: '',
              replaceText: 'new text',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error.code).toBe(ErrorCodeMatchers.VALIDATION_ERROR);
        });
    });

    it('should handle Office API error when no matches found', async () => {
      await wordPact
        .addInteraction()
        .given('document has no matching text')
        .uponReceiving('a replace text request with no matches')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              searchText: MatchersV3.string('nonexistent'),
              replaceText: MatchersV3.string('replacement'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.OFFICE_API_ERROR,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440204',
              documentUri: 'file:///test.docx',
              searchText: 'nonexistent',
              replaceText: 'replacement',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.OFFICE_API_ERROR);
        });
    });

    it('should handle DOCUMENT_NOT_FOUND error', async () => {
      await wordPact
        .addInteraction()
        .given('document is not found')
        .uponReceiving('a replace text request for non-existent document')
        .withRequest('POST', '/word/replace/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              searchText: MatchersV3.string('test'),
              replaceText: MatchersV3.string('replacement'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: ErrorCodeMatchers.DOCUMENT_NOT_FOUND,
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(`${mockServer.url}/word/replace/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requestId: '550e8400-e29b-41d4-a716-446655440205',
              documentUri: 'file:///test.docx',
              searchText: 'test',
              replaceText: 'replacement',
            }),
          });

          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error).toBeDefined();
          expect(data.error.code).toBe(ErrorCodeMatchers.DOCUMENT_NOT_FOUND);
        });
    });
  });
});
