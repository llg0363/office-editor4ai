/**
 * Comment event handlers unit tests
 *
 * 测试批注相关的 5 个事件处理器。
 */

import { describe, it, expect, vi, beforeEach } from "vitest";
import {
  GetCommentsHandler,
  InsertCommentHandler,
  DeleteCommentHandler,
  ReplyCommentHandler,
  ResolveCommentHandler,
} from "@/socketio/handlers/word-handlers";
import * as comments from "@/word-tools/comments";
import { ErrorCodes } from "@office4ai/shared";

// Mock word-tools comment functions
vi.mock("@/word-tools/comments", () => ({
  getComments: vi.fn(),
  insertComment: vi.fn(),
  deleteComment: vi.fn(),
  replyComment: vi.fn(),
  resolveComment: vi.fn(),
  findDuplicateReferences: vi.fn(),
}));

// Mock Word.run globally
global.Word = {
  run: vi.fn((callback) => {
    const mockContext = {
      document: {
        getSelection: vi.fn(() => ({
          load: vi.fn(),
          insertComment: vi.fn(),
        })),
        body: {
          getComments: vi.fn(() => ({
            items: [],
            load: vi.fn(),
          })),
        },
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    return Promise.resolve(callback(mockContext));
  }),
} as any;

const baseRequest = {
  requestId: "req-comment-test",
  documentUri: "file:///test.docx",
};

describe("GetCommentsHandler", () => {
  let handler: GetCommentsHandler;

  beforeEach(() => {
    handler = new GetCommentsHandler();
    vi.clearAllMocks();
  });

  it("should handle get comments request", async () => {
    const mockComments = [
      {
        id: "comment-1",
        content: "Test comment",
        resolved: false,
        authorName: "Author",
        authorEmail: "author@test.com",
        creationDate: new Date("2025-01-01T00:00:00Z"),
        associatedText: "some text",
        replies: [
          {
            id: "reply-1",
            content: "Test reply",
            authorName: "Replier",
            authorEmail: "replier@test.com",
            creationDate: new Date("2025-01-02T00:00:00Z"),
          },
        ],
      },
    ];

    vi.mocked(comments.getComments).mockResolvedValue(mockComments);

    const request = { ...baseRequest, options: { includeReplies: true } };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.getComments).toHaveBeenCalledWith(request.options);
    expect(response.success).toBe(true);
    expect(response.data.comments).toHaveLength(1);
    expect(response.data.comments[0].id).toBe("comment-1");
    expect(response.data.comments[0].creationDate).toBe("2025-01-01T00:00:00.000Z");
    expect(response.data.comments[0].replies).toHaveLength(1);
    expect(response.data.comments[0].replies[0].creationDate).toBe("2025-01-02T00:00:00.000Z");
  });

  it("should return empty comments array", async () => {
    vi.mocked(comments.getComments).mockResolvedValue([]);

    let response: any;
    await handler.handle(baseRequest, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(true);
    expect(response.data.comments).toHaveLength(0);
  });

  it("should handle errors gracefully", async () => {
    vi.mocked(comments.getComments).mockRejectedValue(new Error("Office API error"));

    let response: any;
    await handler.handle(baseRequest, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
    expect(response.error.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });

  it("should handle validation errors", async () => {
    const invalidRequest = { requestId: "", documentUri: "" };

    let response: any;
    await handler.handle(invalidRequest as any, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });
});

describe("InsertCommentHandler", () => {
  let handler: InsertCommentHandler;

  beforeEach(() => {
    handler = new InsertCommentHandler();
    vi.clearAllMocks();
  });

  it("should handle insert comment request", async () => {
    vi.mocked(comments.insertComment).mockResolvedValue({ commentId: "new-comment-1" });

    const request = { ...baseRequest, text: "My comment" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.insertComment).toHaveBeenCalledWith({ text: "My comment" });
    expect(response.success).toBe(true);
    expect(response.data.commentId).toBe("new-comment-1");
  });

  it("should handle errors gracefully", async () => {
    vi.mocked(comments.insertComment).mockRejectedValue(new Error("Selection empty"));

    const request = { ...baseRequest, text: "My comment" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });

  it("should reject empty text", async () => {
    const request = { ...baseRequest, text: "" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });

  it("should pass target to insertComment for searchText mode", async () => {
    vi.mocked(comments.insertComment).mockResolvedValue({ commentId: "search-comment-1" });

    const request = {
      ...baseRequest,
      text: "Review this",
      target: {
        type: "searchText" as const,
        searchText: "hello world",
        searchOptions: { matchCase: true },
      },
    };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.insertComment).toHaveBeenCalledWith({
      text: "Review this",
      target: {
        type: "searchText",
        searchText: "hello world",
        searchOptions: { matchCase: true },
      },
    });
    expect(response.success).toBe(true);
    expect(response.data.commentId).toBe("search-comment-1");
  });

  it("should pass target to insertComment for selection mode", async () => {
    vi.mocked(comments.insertComment).mockResolvedValue({ commentId: "sel-comment-1" });

    const request = {
      ...baseRequest,
      text: "Review",
      target: { type: "selection" as const },
    };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.insertComment).toHaveBeenCalledWith({
      text: "Review",
      target: { type: "selection" },
    });
    expect(response.success).toBe(true);
  });

  it("should work without target (backward compatible)", async () => {
    vi.mocked(comments.insertComment).mockResolvedValue({ commentId: "compat-1" });

    const request = { ...baseRequest, text: "No target" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.insertComment).toHaveBeenCalledWith({
      text: "No target",
      target: undefined,
    });
    expect(response.success).toBe(true);
  });
});

describe("DeleteCommentHandler", () => {
  let handler: DeleteCommentHandler;

  beforeEach(() => {
    handler = new DeleteCommentHandler();
    vi.clearAllMocks();
  });

  it("should handle delete comment request", async () => {
    vi.mocked(comments.deleteComment).mockResolvedValue({ deleted: true });

    const request = { ...baseRequest, commentId: "comment-1" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.deleteComment).toHaveBeenCalledWith({ commentId: "comment-1" });
    expect(response.success).toBe(true);
    expect(response.data.deleted).toBe(true);
  });

  it("should handle comment not found", async () => {
    vi.mocked(comments.deleteComment).mockRejectedValue(
      new Error("Comment not found: comment-999")
    );

    const request = { ...baseRequest, commentId: "comment-999" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
    expect(response.error.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });

  it("should reject empty commentId", async () => {
    const request = { ...baseRequest, commentId: "" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });
});

describe("ReplyCommentHandler", () => {
  let handler: ReplyCommentHandler;

  beforeEach(() => {
    handler = new ReplyCommentHandler();
    vi.clearAllMocks();
  });

  it("should handle reply comment request", async () => {
    vi.mocked(comments.replyComment).mockResolvedValue({ replyId: "reply-1" });

    const request = { ...baseRequest, commentId: "comment-1", text: "My reply" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.replyComment).toHaveBeenCalledWith({
      commentId: "comment-1",
      text: "My reply",
    });
    expect(response.success).toBe(true);
    expect(response.data.replyId).toBe("reply-1");
  });

  it("should handle comment not found", async () => {
    vi.mocked(comments.replyComment).mockRejectedValue(
      new Error("Comment not found: comment-999")
    );

    const request = { ...baseRequest, commentId: "comment-999", text: "reply" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });

  it("should reject empty text", async () => {
    const request = { ...baseRequest, commentId: "comment-1", text: "" };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
  });
});

describe("ResolveCommentHandler", () => {
  let handler: ResolveCommentHandler;

  beforeEach(() => {
    handler = new ResolveCommentHandler();
    vi.clearAllMocks();
  });

  it("should handle resolve comment request", async () => {
    vi.mocked(comments.resolveComment).mockResolvedValue({ resolved: true });

    const request = { ...baseRequest, commentId: "comment-1", resolved: true };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(comments.resolveComment).toHaveBeenCalledWith({
      commentId: "comment-1",
      resolved: true,
    });
    expect(response.success).toBe(true);
    expect(response.data.resolved).toBe(true);
  });

  it("should handle unresolve comment request", async () => {
    vi.mocked(comments.resolveComment).mockResolvedValue({ resolved: false });

    const request = { ...baseRequest, commentId: "comment-1", resolved: false };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(true);
    expect(response.data.resolved).toBe(false);
  });

  it("should handle comment not found", async () => {
    vi.mocked(comments.resolveComment).mockRejectedValue(
      new Error("Comment not found: comment-999")
    );

    const request = { ...baseRequest, commentId: "comment-999", resolved: true };

    let response: any;
    await handler.handle(request, (res: any) => {
      response = res;
    });

    expect(response.success).toBe(false);
    expect(response.error.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});
