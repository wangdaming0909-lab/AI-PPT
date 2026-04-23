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
    label: "Stable",
    options: [
      { value: "qwen-plus", label: "Qwen Plus" },
      { value: "qwen-max", label: "Qwen Max" },
      { value: "moonshot-v1-8k", label: "Kimi 8K" },
      { value: "moonshot-v1-32k", label: "Kimi 32K" },
      { value: "mock", label: "Mock" }
    ]
  },
  {
    label: "Experimental",
    options: [{ value: "qwen-vl-plus-2025-05-07", label: "Qwen VL Plus" }]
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
