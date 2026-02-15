/**
 * slideGoto.test.ts
 *
 * Unit tests for the gotoSlide tool
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { gotoSlide } from "../../../src/ppt-tools";

type MockSlide = {
  id: string;
  load: () => void;
};

type MockData = {
  context: {
    presentation: {
      slides: {
        items: MockSlide[];
        load: () => void;
      };
      setSelectedSlides: (ids: string[]) => void;
    };
    sync: () => Promise<void>;
  };
  run: (callback: (context: MockData["context"]) => Promise<void>) => Promise<void>;
};

const createMockSlide = (id: string): MockSlide => ({
  id,
  load: function () {},
});

const createMockData = (): MockData => {
  const slides: MockSlide[] = [
    createMockSlide("slide-1"),
    createMockSlide("slide-2"),
    createMockSlide("slide-3"),
    createMockSlide("slide-4"),
    createMockSlide("slide-5"),
  ];

  const mockData: MockData = {
    context: {
      presentation: {
        slides: {
          items: slides,
          load: function () {},
        },
        setSelectedSlides: vi.fn(),
      },
      sync: async function () {},
    },
    run: async function (callback) {
      await callback(this.context);
    },
  };

  return mockData;
};

describe("slideGoto", () => {
  let mockData: MockData;

  beforeEach(() => {
    mockData = createMockData();
    // @ts-expect-error - Mock PowerPoint global
    global.PowerPoint = mockData;
  });

  describe("gotoSlide", () => {
    it("should navigate to the first slide (index 0)", async () => {
      const result = await gotoSlide(0);

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(0);
      expect(mockData.context.presentation.setSelectedSlides).toHaveBeenCalledWith(["slide-1"]);
    });

    it("should navigate to a middle slide", async () => {
      const result = await gotoSlide(2);

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(2);
      expect(mockData.context.presentation.setSelectedSlides).toHaveBeenCalledWith(["slide-3"]);
    });

    it("should navigate to the last slide", async () => {
      const result = await gotoSlide(4);

      expect(result.success).toBe(true);
      expect(result.slideIndex).toBe(4);
      expect(mockData.context.presentation.setSelectedSlides).toHaveBeenCalledWith(["slide-5"]);
    });

    it("should fail with a negative index", async () => {
      const result = await gotoSlide(-1);

      expect(result.success).toBe(false);
      expect(result.message).toContain("非负整数");
    });

    it("should fail with a non-integer index", async () => {
      const result = await gotoSlide(1.5);

      expect(result.success).toBe(false);
      expect(result.message).toContain("非负整数");
    });

    it("should fail when index exceeds total slides", async () => {
      const result = await gotoSlide(10);

      expect(result.success).toBe(false);
      expect(result.message).toContain("超出范围");
    });

    it("should fail when index equals total slides (off by one)", async () => {
      const result = await gotoSlide(5);

      expect(result.success).toBe(false);
      expect(result.message).toContain("超出范围");
    });

    it("should handle setSelectedSlides error", async () => {
      mockData.context.presentation.setSelectedSlides = () => {
        throw new Error("setSelectedSlides not supported");
      };
      // @ts-expect-error - Mock PowerPoint global
      global.PowerPoint = mockData;

      const result = await gotoSlide(0);

      expect(result.success).toBe(false);
      expect(result.message).toContain("setSelectedSlides not supported");
    });
  });
});
