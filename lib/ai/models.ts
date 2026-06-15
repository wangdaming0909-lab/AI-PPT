export type ModelMode = "stable" | "experimental";
export type InterfaceMode = "openai-json" | "openai-stream-adapter";

export type ModelProfile = {
  model: string;
  label: string;
  mode: ModelMode;
  supportsJsonObject: boolean;
  supportsSystemPrompt: boolean;
  requiresStreaming: boolean;
  interfaceMode: InterfaceMode;
};

type ModelOption = {
  value: string;
  label: string;
};

type ModelOptionGroup = {
  label: string;
  options: ModelOption[];
};

export const modelOptionGroups: ModelOptionGroup[] = [
  {
    label: "Qwen",
    options: [
      { value: "qwen-plus", label: "Qwen Plus" },
      { value: "qwen-max", label: "Qwen Max" },
      { value: "qwen-vl-plus-2025-05-07", label: "Qwen VL Plus" }
    ]
  },
  {
    label: "GPT",
    options: [
      { value: "gpt-4.1", label: "GPT-4.1" },
      { value: "gpt-4.1-mini", label: "GPT-4.1 Mini" },
      { value: "gpt-5.4", label: "GPT-5.4" },
      { value: "gpt-5.5", label: "GPT-5.5" }
    ]
  },
  {
    label: "Gemini",
    options: [
      { value: "gemini-2.5-pro", label: "Gemini 2.5 Pro" },
      { value: "gemini-2.5-flash", label: "Gemini 2.5 Flash" }
    ]
  },
  {
    label: "Volcengine",
    options: [
      { value: "doubao-seed-1-6-250615", label: "Doubao Seed 1.6" },
      { value: "doubao-1-5-pro-32k-250115", label: "Doubao 1.5 Pro 32K" }
    ]
  },
  {
    label: "Other",
    options: [
      { value: "moonshot-v1-8k", label: "Kimi 8K" },
      { value: "moonshot-v1-32k", label: "Kimi 32K" },
      { value: "mock", label: "Mock" }
    ]
  }
];

function isExperimentalPattern(model: string) {
  return /^(qwen-vl-|qvq-)/i.test(model) || /thinking/i.test(model);
}

export function getModelProfile(model: string): ModelProfile {
  if (model === "mock") {
    return {
      model,
      label: "Mock",
      mode: "stable",
      supportsJsonObject: true,
      supportsSystemPrompt: true,
      requiresStreaming: false,
      interfaceMode: "openai-json"
    };
  }

  if (isExperimentalPattern(model)) {
    return {
      model,
      label: model,
      mode: "experimental",
      supportsJsonObject: false,
      supportsSystemPrompt: false,
      requiresStreaming: true,
      interfaceMode: "openai-stream-adapter"
    };
  }

  return {
    model,
    label: model,
    mode: "stable",
    supportsJsonObject: true,
    supportsSystemPrompt: true,
    requiresStreaming: false,
    interfaceMode: "openai-json"
  };
}
