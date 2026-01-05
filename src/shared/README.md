# Shared Socket.IO Types

TypeScript type definitions for Socket.IO communication between **office4ai Workspace** and **Office Add-In clients**.

## 📁 Files

- **`socketio-types.ts`** - Main type definitions (800+ lines)
  - Base request/response types
  - Word events (13 events)
  - PowerPoint events (10 events)
  - Excel events (4 events)
  - Client event types

- **`error-codes.ts`** - Error code constants
  - General errors (1xxx)
  - Authentication errors (2xxx)
  - Office API errors (3xxx)
  - Validation errors (4xxx)

- **`protocol.ts`** - Protocol utility functions
  - `createSuccessResponse()` - Create success response
  - `createErrorResponse()` - Create error response
  - `validateRequest()` - Validate request fields
  - `generateRequestId()` - Generate unique request ID

## 📦 Installation

```bash
# Already included in office-editor4ai project
npm install socket.io-client
```

## 🚀 Usage

### Import Types

```typescript
// Import all types
import * as Shared from '@/shared';

// Or import specific types
import {
  BaseRequest,
  BaseResponse,
  WordEvents,
  PptEvents,
  ExcelEvents,
  ClientEvents,
} from '@/shared';
```

### Word Add-In Example

```typescript
import { io } from 'socket.io-client';
import { WordEvents, createHandshakeData } from '@/shared';

// Create Socket.IO client
const socket = io('http://127.0.0.1:3000/word', {
  auth: createHandshakeData('word-client-001', 'file:///path/to.docx'),
  reconnection: true,
});

// Handle server command: Get selected content
socket.on('word:get:selectedContent', async (request, callback) => {
  try {
    // Call Word API to get selected content
    const content = await Word.run(async (context) => {
      return context.document.getSelection();
    });

    // Send success response
    callback({
      requestId: request.requestId,
      success: true,
      data: { text: content.text },
      timestamp: Date.now(),
    });
  } catch (error) {
    // Send error response
    callback({
      requestId: request.requestId,
      success: false,
      error: {
        code: '3000',
        message: error.message,
      },
      timestamp: Date.now(),
    });
  }
});

// Report selection change event
socket.emit('word:event:selectionChanged', {
  eventType: 'selectionChanged',
  clientId: 'word-client-001',
  documentUri: 'file:///path/to.docx',
  data: {
    text: 'selected content',
    length: 100,
  },
  timestamp: Date.now(),
});
```

### Using Protocol Utilities

```typescript
import {
  createSuccessResponse,
  createErrorResponse,
  generateRequestId,
  validateRequest,
} from '@/shared';

// Generate unique request ID
const requestId = generateRequestId('word');

// Validate request
const isValid = validateRequest({
  requestId,
  documentUri: 'file:///test.docx',
});

// Create success response
const response = createSuccessResponse(requestId, {
  inserted: true,
  position: 100,
});

// Create error response
const errorResponse = createErrorResponse(
  requestId,
  '3000',
  'Failed to insert text'
);
```

## 📚 Type Definitions

### Base Types

```typescript
interface BaseRequest {
  requestId: string;
  documentUri: string;
  timestamp?: number;
}

interface BaseResponse<T = unknown> {
  requestId: string;
  success: boolean;
  data?: T;
  error?: ErrorResponse;
  timestamp: number;
  duration?: number;
}

interface ErrorResponse {
  code: string;
  message: string;
  details?: unknown;
}
```

### Word Events

```typescript
namespace WordEvents {
  // Content retrieval
  interface GetSelectedContentRequest extends BaseRequest {
    options?: GetContentOptions;
  }

  // Text operations
  interface InsertTextRequest extends BaseRequest {
    text: string;
    location?: 'Cursor' | 'Start' | 'End';
    format?: TextFormat;
  }

  interface ReplaceSelectionRequest extends BaseRequest {
    content: ReplaceContent;
  }

  // Multimedia
  interface InsertImageRequest extends BaseRequest {
    image: ImageData;
    location?: InsertLocation;
  }

  // ... and more
}
```

### PowerPoint Events

```typescript
namespace PptEvents {
  // Slide operations
  interface DeleteSlideRequest extends BaseRequest {
    slideIndex: number;
  }

  interface MoveSlideRequest extends BaseRequest {
    fromIndex: number;
    toIndex: number;
  }

  // ... and more
}
```

### Excel Events

```typescript
namespace ExcelEvents {
  // Cell operations
  interface SetCellValueRequest extends BaseRequest {
    address: string;
    value: unknown;
    worksheetName?: string;
  }

  // ... and more
}
```

## 🔗 Synchronization with Python

These TypeScript types are synchronized with Python Pydantic models in:
```
office4ai/environment/workspace/dtos/
├── common.py     → socketio-types.ts (Base types)
├── word.py        → socketio-types.ts (Word events)
├── ppt.py         → socketio-types.ts (PPT events)
└── excel.py       → socketio-types.ts (Excel events)
```

**Naming Convention**:
- Python: `WordGetSelectedContentRequest`
- TypeScript: `WordEvents.GetSelectedContentRequest`

## 🧪 Type Safety

All types are fully typed with JSDoc comments for IntelliSense support:

```typescript
const request: WordEvents.InsertTextRequest = {
  requestId: 'req-123',
  documentUri: 'file:///test.docx',
  text: 'Hello World',
  location: 'Cursor', // ✅ Autocompletion
  format: {
    bold: true,
    fontSize: 14, // ✅ Type-checked
  },
};
```

## 📖 Event Naming Convention

**Format**: `<platform>:<action>[:<resource>]`

**Examples**:
- `word:get:selectedContent` ✅
- `word:insert:text` ✅
- `ppt:delete:slide` ✅
- `excel:set:cellValue` ✅

**Invalid**:
- `getWordSelection` ❌
- `wordTextInsert` ❌
- `WORD_INSERT_TEXT` ❌

## 🔒 Error Handling

All errors follow standard format:

```typescript
{
  requestId: 'req-123',
  success: false,
  error: {
    code: '3000',      // Error code
    message: '...',    // Human-readable message
    details?: {...}     // Additional details
  },
  timestamp: 1234567890,
}
```

**Error Codes**:
- `1xxx`: General errors
- `2xxx`: Authentication errors
- `3xxx`: Office API errors
- `4xxx`: Validation errors

## 🎯 Best Practices

1. **Always use types** - Don't use `any`
2. **Validate requests** - Use `validateRequest()` before processing
3. **Handle errors** - Always wrap in try-catch and send error responses
4. **Use request IDs** - Match responses to requests
5. **Log events** - Log all events for debugging
6. **Document code** - Use JSDoc comments

## 📝 Example: Complete Handler

```typescript
import { Socket } from 'socket.io-client';
import {
  WordEvents,
  createSuccessResponse,
  createErrorResponse,
  validateRequest,
} from '@/shared';

export class WordSocketClient {
  private socket: Socket;

  constructor(serverUrl: string) {
    this.socket = io(`${serverUrl}/word`);
    this.setupEventHandlers();
  }

  private setupEventHandlers() {
    // Get selected content
    this.socket.on('word:get:selectedContent', async (request, callback) => {
      try {
        // Validate request
        if (validateRequest(request) !== true) {
          throw new Error('Invalid request');
        }

        // Execute Word operation
        const result = await this.getSelectedContent();

        // Send success response
        callback(createSuccessResponse(request.requestId, result));
      } catch (error) {
        // Send error response
        callback(createErrorResponse(
          request.requestId,
          '3000',
          error.message
        ));
      }
    });
  }

  private async getSelectedContent() {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();
      return {
        text: selection.text,
        isEmpty: selection.text.length === 0,
      };
    });
  }
}
```

## 🤝 Contributing

When adding new events:

1. Update TypeScript types in `socketio-types.ts`
2. Update Python Pydantic models in `office4ai/environment/workspace/dtos/`
3. Keep naming consistent
4. Add JSDoc comments
5. Update this README

## 📄 License

Part of the office4ai project.
