"use client";

import { ChangeEvent, FormEvent, useState } from "react";
import { modelOptionGroups } from "../lib/ai/models";
import type { GenerateResponse, GenerationLogEntry, UploadDocumentResponse } from "../lib/types";

type FormState = {
  subject: "chinese" | "math" | "english" | "physics" | "chemistry" | "biology" | "politics" | "history" | "geography";
  englishLessonType: "vocabulary" | "extensive_reading" | "intensive_reading";
  provider: "qwen" | "gpt" | "gemini" | "volcengine" | "kimi";
  layoutModel: string;
  baseUrl: string;
  apiKey: string;
  layoutMode: "layout_only";
  designProfile: "classroom" | "faithful";
  preserveMode: "strict";
  preserveReadingOrder: true;
  enforceGlobalBodyFont: true;
  bodyFontPt: 12 | 24;
  mergePreference: "balanced_visual_scaling";
  outputEditability: "text_and_simple_table";
};

const defaultFormState: FormState = {
  subject: "chemistry",
  englishLessonType: "vocabulary",
  provider: "qwen",
  layoutModel: "qwen-plus",
  baseUrl: "https://dashscope.aliyuncs.com/compatible-mode/v1",
  apiKey: "",
  layoutMode: "layout_only",
  designProfile: "classroom",
  preserveMode: "strict",
  preserveReadingOrder: true,
  enforceGlobalBodyFont: true,
  bodyFontPt: 24,
  mergePreference: "balanced_visual_scaling",
  outputEditability: "text_and_simple_table"
};

export default function HomePage() {
  const [formState, setFormState] = useState<FormState>(defaultFormState);
  const [uploadResult, setUploadResult] = useState<UploadDocumentResponse | null>(null);
  const [response, setResponse] = useState<GenerateResponse | null>(null);
  const [logs, setLogs] = useState<GenerationLogEntry[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const updateProvider = (provider: FormState["provider"]) => {
    setFormState((current) => ({
      ...current,
      provider,
      layoutModel:
        provider === "qwen"
          ? "qwen-plus"
          : provider === "gpt"
            ? "gpt-4.1"
            : provider === "gemini"
              ? "gemini-2.5-pro"
            : provider === "volcengine"
              ? "doubao-seed-1-6-250615"
              : "moonshot-v1-8k",
      baseUrl:
        provider === "qwen"
          ? "https://dashscope.aliyuncs.com/compatible-mode/v1"
          : provider === "gpt"
            ? "https://api.openai.com/v1"
            : provider === "gemini"
              ? "https://generativelanguage.googleapis.com/v1beta/openai"
            : provider === "volcengine"
              ? "https://api.vectorengine.cn/v1"
              : "https://api.moonshot.cn/v1"
    }));
  };

  const handleFileUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }

    setBusy(true);
    setError(null);
    setResponse(null);
    setLogs([]);

    try {
      const formData = new FormData();
      formData.append("file", file);
      const result = await fetch("/api/upload/document", {
        method: "POST",
        body: formData
      });
      const data = (await result.json()) as UploadDocumentResponse & { error?: string };
      if (!result.ok) {
        throw new Error(data.error ?? "上传失败");
      }
      setUploadResult(data);
    } catch (uploadError) {
      setError(uploadError instanceof Error ? uploadError.message : "上传失败");
    } finally {
      setBusy(false);
    }
  };

  const runGeneration = async (event: FormEvent) => {
    event.preventDefault();
    if (!uploadResult?.fileId) {
      setError("请先上传文档。");
      return;
    }

    setBusy(true);
    setError(null);
    setResponse(null);
    setLogs([]);

    try {
      const result = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          fileId: uploadResult.fileId,
          subject: formState.subject,
          englishLessonType: formState.subject === "english" ? formState.englishLessonType : undefined,
          layoutModel: formState.layoutModel,
          layoutMode: formState.layoutMode,
          designProfile: formState.designProfile,
          preserveMode: formState.preserveMode,
          preserveReadingOrder: formState.preserveReadingOrder,
          enforceGlobalBodyFont: formState.enforceGlobalBodyFont,
          bodyFontPt: formState.bodyFontPt,
          mergePreference: formState.mergePreference,
          outputEditability: formState.outputEditability,
          providerCredentials: {
            provider: formState.provider,
            baseUrl: formState.baseUrl,
            apiKey: formState.apiKey || undefined
          }
        })
      });
      const data = (await result.json()) as GenerateResponse & { error?: string };
      if (!result.ok) {
        throw new Error(data.error ?? "生成失败");
      }
      setResponse(data);
      setLogs(data.logs ?? []);
    } catch (generateError) {
      setError(generateError instanceof Error ? generateError.message : "生成失败");
    } finally {
      setBusy(false);
    }
  };

  return (
    <main className="page-shell">
      <section className="hero">
        <h1>文档保真转可编辑 PPT</h1>
        <p>上传教案后，系统会尽量保留原始内容与阅读顺序，把正文和简单表格转成可编辑 PPT，并显示本次是否真的使用了大模型分页。</p>
      </section>

      <div className="workspace">
        <section className="panel">
          <div className="panel-inner">
            <div className="section-title">
              <h2>生成设置</h2>
              <span>先聚焦保真生成和分页诊断，方便你直接判断这次结果是不是模型分页。</span>
            </div>

            <form onSubmit={runGeneration}>
              <div className="form-grid">
                <div className="field">
                  <label htmlFor="provider">Provider</label>
                  <select
                    id="provider"
                    value={formState.provider}
                    onChange={(event) => updateProvider(event.target.value as FormState["provider"])}
                    disabled={busy}
                  >
                    <option value="qwen">千问</option>
                    <option value="gpt">GPT</option>
                    <option value="gemini">Gemini</option>
                    <option value="volcengine">巨量引擎</option>
                    <option value="kimi">Kimi</option>
                  </select>
                </div>

                  <div className="field">
                    <label htmlFor="baseUrl">Base URL</label>
                    <input
                      id="baseUrl"
                      value={formState.baseUrl}
                      onChange={(event) => setFormState((current) => ({ ...current, baseUrl: event.target.value }))}
                      disabled={busy}
                    />
                  </div>

                  <div className="field">
                    <label htmlFor="apiKey">API Key</label>
                    <input
                      id="apiKey"
                      type="password"
                      value={formState.apiKey}
                      onChange={(event) => setFormState((current) => ({ ...current, apiKey: event.target.value }))}
                      disabled={busy}
                    />
                  </div>

                  <div className="field">
                  <label htmlFor="document">上传文档</label>
                  <input id="document" type="file" accept=".docx,.pdf,.html,.htm,.txt" onChange={handleFileUpload} disabled={busy} />
                </div>

                <div className="field">
                  <label htmlFor="subject">学科</label>
                  <select
                    id="subject"
                    value={formState.subject}
                    onChange={(event) =>
                      setFormState((current) => ({
                        ...current,
                        subject: event.target.value as FormState["subject"],
                        englishLessonType: event.target.value === "english" ? current.englishLessonType : "vocabulary"
                      }))
                    }
                    disabled={busy}
                  >
                    <option value="chinese">语文</option>
                    <option value="math">数学</option>
                    <option value="english">英语</option>
                    <option value="physics">物理</option>
                    <option value="chemistry">化学</option>
                    <option value="biology">生物</option>
                    <option value="politics">政治</option>
                    <option value="history">历史</option>
                    <option value="geography">地理</option>
                  </select>
                </div>

                {formState.subject === "english" ? (
                  <div className="field">
                    <label htmlFor="englishLessonType">英语课型</label>
                    <select
                      id="englishLessonType"
                      value={formState.englishLessonType}
                      onChange={(event) =>
                        setFormState((current) => ({
                          ...current,
                          englishLessonType: event.target.value as FormState["englishLessonType"]
                        }))
                      }
                      disabled={busy}
                    >
                      <option value="vocabulary">词汇</option>
                      <option value="extensive_reading">泛读</option>
                      <option value="intensive_reading">精读</option>
                    </select>
                  </div>
                ) : null}

                <div className="field">
                  <label htmlFor="layoutModel">布局模型</label>
                  <select
                    id="layoutModel"
                    value={formState.layoutModel}
                    onChange={(event) => setFormState((current) => ({ ...current, layoutModel: event.target.value }))}
                    disabled={busy}
                  >
                    {modelOptionGroups.map((group) => (
                      <optgroup key={group.label} label={group.label}>
                        {group.options.map((option) => (
                          <option key={option.value} value={option.value}>
                            {option.label}
                          </option>
                        ))}
                      </optgroup>
                    ))}
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="layoutMode">布局模式</label>
                  <select id="layoutMode" value={formState.layoutMode} disabled>
                    <option value="layout_only">layout_only</option>
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="preserveMode">保真模式</label>
                  <select id="preserveMode" value={formState.preserveMode} disabled>
                    <option value="strict">strict</option>
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="outputEditability">输出可编辑性</label>
                  <select id="outputEditability" value={formState.outputEditability} disabled>
                    <option value="text_and_simple_table">text_and_simple_table</option>
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="preserveReadingOrder">顺序保留</label>
                  <select id="preserveReadingOrder" value="true" disabled>
                    <option value="true">strict_reading_order</option>
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="bodyFontPt">正文字号</label>
                  <select
                    id="bodyFontPt"
                    value={formState.bodyFontPt}
                    onChange={(event) =>
                      setFormState((current) => ({
                        ...current,
                        bodyFontPt: Number(event.target.value) as FormState["bodyFontPt"]
                      }))
                    }
                    disabled={busy}
                  >
                    <option value="24">24pt</option>
                    <option value="12">12pt</option>
                  </select>
                </div>

                <div className="field">
                  <label htmlFor="mergePreference">合页策略</label>
                  <select id="mergePreference" value="balanced_visual_scaling" disabled>
                    <option value="balanced_visual_scaling">balanced_visual_scaling</option>
                  </select>
                </div>
              </div>

              <div className="hint-box">
                <strong>当前规则</strong>
                <div className="pill-row">
                  <span className="pill">内容不改写</span>
                  <span className="pill">阅读顺序优先</span>
                  <span className="pill">化学链路优先保可编辑</span>
                  <span className="pill">前端显示分页来源</span>
                </div>
              </div>

              {error ? <div className="status-error">{error}</div> : null}

              <div className="actions">
                <button className="primary-button" type="submit" disabled={busy || !uploadResult?.fileId}>
                  {busy ? "处理中..." : "生成 PPT"}
                </button>
                <button
                  className="secondary-button"
                  type="button"
                  disabled={busy}
                  onClick={() => {
                    setFormState(defaultFormState);
                    setUploadResult(null);
                    setResponse(null);
                    setLogs([]);
                    setError(null);
                  }}
                >
                  重置
                </button>
              </div>
            </form>
          </div>
        </section>

        <aside className="stack">
          <section className="panel">
            <div className="panel-inner">
              <div className="section-title">
                <h2>状态与结果</h2>
                <span>这里会显示上传状态、分页来源、下载入口和保真诊断。</span>
              </div>

              <div className="result-card">
                <h3>上传状态</h3>
                {uploadResult ? <p>已上传 `{uploadResult.fileName}`，识别类型为 `{uploadResult.sourceType}`。</p> : <p>还没有上传文档。</p>}
              </div>

              <div className="result-card">
                <h3>生成结果</h3>
                {response ? (
                  <>
                    <p>
                      已生成任务 `{response.taskId}`，共处理 {response.fidelityReport.totalBlocks} 个源块。
                    </p>
                    <p>
                      分页来源：{response.pagination.source === "ai" ? "大模型" : "确定性回退"}
                      {response.pagination.aiAccepted ? "，AI 结果已采纳" : "，当前未采纳 AI 结果"}
                    </p>
                    {response.pagination.fallbackReason ? <p>回退原因：`{response.pagination.fallbackReason}`</p> : null}
                    <div className="download-links">
                      <a className="download-link" href={response.artifactUrls.pptx} target="_blank" rel="noreferrer">
                        <span>PPT 下载</span>
                        <small>result.pptx</small>
                      </a>
                      <a className="download-link" href={response.artifactUrls.parseResult} target="_blank" rel="noreferrer">
                        <span>解析结果</span>
                        <small>parse-result.json</small>
                      </a>
                      <a className="download-link" href={response.artifactUrls.layoutPlan} target="_blank" rel="noreferrer">
                        <span>布局计划</span>
                        <small>layout-plan.json</small>
                      </a>
                      <a className="download-link" href={response.artifactUrls.fidelityReport} target="_blank" rel="noreferrer">
                        <span>保真报告</span>
                        <small>fidelity-report.json</small>
                      </a>
                      <a className="download-link" href={response.artifactUrls.teacherNotes} target="_blank" rel="noreferrer">
                        <span>教师备注</span>
                        <small>teacher-notes.json</small>
                      </a>
                      <a className="download-link" href={response.artifactUrls.logs} target="_blank" rel="noreferrer">
                        <span>日志</span>
                        <small>logs.ndjson</small>
                      </a>
                    </div>
                  </>
                ) : (
                  <p>生成后这里会显示 PPT、解析结果、布局计划和分页来源。</p>
                )}
              </div>

              <div className="result-card">
                <h3>保真检测</h3>
                {response ? (
                  <div>
                    <p>
                      当前分页判断：{response.pagination.source === "ai" ? "大模型分页" : "确定性分页"}
                      {response.pagination.fallbackReason ? `，原因：${response.pagination.fallbackReason}` : ""}
                    </p>
                    <p>
                      缺失块 {response.fidelityReport.missingBlockIds.length} 个，重复块 {response.fidelityReport.duplicateBlockIds.length} 个，阅读顺序{" "}
                      {response.fidelityReport.readingOrderPreserved ? "通过" : "异常"}，布局校验 {response.layoutValidation.valid ? "通过" : "失败"}。
                    </p>
                    <p>
                      合页尝试 {response.fidelityReport.mergeStats.attempted} 次，成功 {response.fidelityReport.mergeStats.succeeded} 次。
                    </p>
                    <p>
                      视觉最小尺寸拆页 {response.fidelityReport.mergeStats.splitDueToVisualMinSize} 次，真实溢出拆页{" "}
                      {response.fidelityReport.mergeStats.splitDueToTrueOverflow} 次，字号下限拆页 {response.fidelityReport.mergeStats.splitDueToFontFloor} 次。
                    </p>
                  </div>
                ) : (
                  <p>生成后会显示分页来源、保真状态和拆分页原因。</p>
                )}
              </div>
            </div>
          </section>

          <section className="panel">
            <div className="panel-inner">
              <div className="section-title">
                <h2>运行日志</h2>
                <span>用于查看解析、分页、布局和导出过程中的关键步骤。</span>
              </div>

              <div className="log-list">
                {logs.length ? (
                  logs.map((log) => (
                    <div key={log.id} className="log-item">
                      <div>
                        <strong>{log.stage}</strong>
                        <span className="log-meta">
                          [{log.level}] {new Date(log.ts).toLocaleString()}
                        </span>
                      </div>
                      <p>{log.message}</p>
                    </div>
                  ))
                ) : (
                  <div className="log-item">
                    <p>生成后日志会显示在这里。</p>
                  </div>
                )}
              </div>
            </div>
          </section>
        </aside>
      </div>
    </main>
  );
}
