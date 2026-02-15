/**
 * slideAdd.test.ts
 *
 * Unit tests for the addSlide tool
 */

import { describe, it, expect, beforeEach } from "vitest";
import { addSlide } from "../../../src/ppt-tools";

type MockSlide = {
  id: string;
  moveTo: (index: number) => void;
  load: () => void;
  delete: () => void;
};

type MockLayout = {
  id: string;
  name: string;
  load: () => void;
};

type MockMaster = {
  layouts: {
    items: MockLayout[];
    load: () => void;
  };
  load: () => void;
};

type MockData = {
  context: {
    presentation: {
      slides: {
        items: MockSlide[];
        add: (options?: { layout?: MockLayout }) => void;
        load: () => void;
      };
      slideMasters: {
        items: MockMaster[];
        load: () => void;
      };
    };
    sync: () => Promise<void>;
  };
  run: (callback: (context: MockData["context"]) => Promise<void>) => Promise<void>;
};

let slideIdCounter = 0;

const createMockSlide = (id: string): MockSlide => ({
  id,
  moveTo: function () {},
  load: function () {},
  delete: function () {},
});

const createMockData = (): MockData => {
  const slides: MockSlide[] = [
    createMockSlide("slide-1"),
    createMockSlide("slide-2"),
    createMockSlide("slide-3"),
  ];

  const layouts: MockLayout[] = [
    { id: "layout-1", name: "Title Slide", load() {} },
    { id: "layout-2", name: "Title and Content", load() {} },
    { id: "layout-3", name: "Blank", load() {} },
  ];

  const masters: MockMaster[] = [
    {
      layouts: { items: layouts, load() {} },
      load() {},
    },
  ];

  slideIdCounter = 0;

  const mockData: MockData = {
    context: {
      presentation: {
        slides: {
          items: slides,
          add: function (_options?: { layout?: MockLayout }) {
            slideIdCounter++;
            const newSlide = createMockSlide(`new-slide-${slideIdCounter}`);
            // Track moveTo calls for assertions
            newSlide.moveTo = function (targetIndex: number) {
              // Simulate moving: remove from end, insert at targetIndex
              const idx = slides.indexOf(newSlide);
              if (idx >= 0) {
                slides.splice(idx, 1);
                slides.splice(targetIndex, 0, newSlide);
              }
            };
            slides.push(newSlide);
          },
          load: function () {},
        },
        slideMasters: {
          items: masters,
          load: function () {},
        },
      },
      sync: async function () {},
    },
    run: async function (callback) {
      await callback(this.context);
    },
  };

  return mockData;
};

describe("slideAdd", () => {
  let mockData: MockData;

  beforeEach(() => {
    mockData = createMockData();
    // @ts-expect-error - Mock PowerPoint global
    global.PowerPoint = mockData;
  });

  describe("addSlide", () => {
    it("should add a slide to the end with no options", async () => {
      const result = await addSlide();

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(3); // 0-based, was 3 slides -> new one at index 3
      expect(result.slideId).toBe("new-slide-1");
      expect(mockData.context.presentation.slides.items).toHaveLength(4);
    });

    it("should add a slide at a specific insertIndex", async () => {
      const result = await addSlide({ insertIndex: 0 });

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(0);
      expect(result.slideId).toBe("new-slide-1");
      // The new slide should have been moved to position 0
      expect(mockData.context.presentation.slides.items[0].id).toBe("new-slide-1");
    });

    it("should add a slide at the end when insertIndex equals total slides", async () => {
      const result = await addSlide({ insertIndex: 3 });

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(3);
      expect(mockData.context.presentation.slides.items).toHaveLength(4);
    });

    it("should add a slide with a named layout", async () => {
      const result = await addSlide({ layout: "Blank" });

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(3);
      expect(result.slideId).toBe("new-slide-1");
    });

    it("should fail when layout name does not exist", async () => {
      const result = await addSlide({ layout: "NonExistent Layout" });

      expect(result.success).toBe(false);
      expect(result.message).toContain("未找到名为");
      expect(result.message).toContain("NonExistent Layout");
    });

    it("should fail when insertIndex is negative", async () => {
      const result = await addSlide({ insertIndex: -1 });

      expect(result.success).toBe(false);
      expect(result.message).toContain("非负整数");
    });

    it("should fail when insertIndex is not an integer", async () => {
      const result = await addSlide({ insertIndex: 1.5 });

      expect(result.success).toBe(false);
      expect(result.message).toContain("非负整数");
    });

    it("should fail when insertIndex exceeds total slides", async () => {
      const result = await addSlide({ insertIndex: 10 });

      expect(result.success).toBe(false);
      expect(result.message).toContain("超出范围");
    });

    it("should add a slide with both layout and insertIndex", async () => {
      const result = await addSlide({ layout: "Title Slide", insertIndex: 1 });

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(1);
      expect(result.slideId).toBe("new-slide-1");
    });
  });
});
