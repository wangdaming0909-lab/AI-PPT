"use client";

import { ChangeEvent, FormEvent, useState } from "react";
import { modelOptionGroups } from "../lib/ai/models";
import type { GenerateResponse, GenerationLogEntry, UploadDocumentResponse } from "../lib/types";

type FormState = {
  layoutModel: string;
  layoutMode: "layout_only";
  preserveMode: "strict";
  preserveReadingOrder: true;
  enforceGlobalBodyFont: true;
  bodyFontPt: 12;
  mergePreference: "balanced_visual_scaling";
  outputEditability: "text_and_simple_table";
};

const defaultFormState: FormState = {
  layoutModel: "qwen-plus",
  layoutMode: "layout_only",
  preserveMode: "strict",
  preserveReadingOrder: true,
  enforceGlobalBodyFont: true,
  bodyFontPt: 12,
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
          layoutModel: formState.layoutModel,
          layoutMode: formState.layoutMode,
          preserveMode: formState.preserveMode,
          preserveReadingOrder: formState.preserveReadingOrder,
          enforceGlobalBodyFont: formState.enforceGlobalBodyFont,
          bodyFontPt: formState.bodyFontPt,
          mergePreference: formState.mergePreference,
          outputEditability: formState.outputEditability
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
        <p>
          上传 `docx / pdf / html / txt` 后，系统会尽量保持原始内容与阅读顺序，把文字和简单表格转成可编辑 PPT，
          复杂图表与版式区域优先保留为图片。大模型只负责分页与模板选择，不改写内容。
        </p>
      </section>

      <div className="workspace">
        <section className="panel">
          <div className="panel-inner">
            <div className="section-title">
              <h2>生成设置</h2>
              <span>保留接近 AI codex 的交互，但只保留保真转制所需的关键参数。</span>
            </div>

            <form onSubmit={runGeneration}>
              <div className="form-grid">
                <div className="field">
                  <label htmlFor="document">上传文档</label>
                  <input id="document" type="file" accept=".docx,.pdf,.html,.htm,.txt" onChange={handleFileUpload} disabled={busy} />
                </div>

                <div className="field">
                  <label htmlFor="layoutModel">布局模型</label>
                  <select
                    id="layoutModel"
                    value={formState.layoutModel}
                    onChange={(event) => setFormState((current) => ({ ...current, layoutModel: event.target.value }))}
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
                  <select id="bodyFontPt" value="12" disabled>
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
                <strong>当前首版规则</strong>
                <div className="pill-row">
                  <span className="pill">内容不改写</span>
                  <span className="pill">阅读顺序不重排</span>
                  <span className="pill">正文全局 12pt</span>
                  <span className="pill">图表优先承担缩放</span>
                  <span className="pill">只有真实放不下才拆页</span>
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
                <span>上传、生成、下载和保真诊断都在这里查看。</span>
              </div>

              <div className="result-card">
                <h3>上传状态</h3>
                {uploadResult ? (
                  <p>
                    已上传 `{uploadResult.fileName}`，识别类型为 `{uploadResult.sourceType}`。
                  </p>
                ) : (
                  <p>还没有上传文档。</p>
                )}
              </div>

              <div className="result-card">
                <h3>生成结果</h3>
                {response ? (
                  <>
                    <p>
                      已生成任务 `{response.taskId}`，共处理 {response.fidelityReport.totalBlocks} 个源块。
                    </p>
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
                  <p>生成后这里会显示 PPT、解析结果、布局计划和保真报告下载入口。</p>
                )}
              </div>

              <div className="result-card">
                <h3>保真检查</h3>
                {response ? (
                  <div>
                    <p>
                      缺失块 {response.fidelityReport.missingBlockIds.length} 个，重复块 {response.fidelityReport.duplicateBlockIds.length} 个，
                      顺序保真 {response.fidelityReport.readingOrderPreserved ? "通过" : "异常"}，
                      布局校验 {response.layoutValidation.valid ? "通过" : "失败"}。
                    </p>
                    <p>
                      正文字号 {response.fidelityReport.fontConsistencyPreserved ? "全局一致" : "存在异常"}，
                      合页尝试 {response.fidelityReport.mergeStats.attempted} 次，成功 {response.fidelityReport.mergeStats.succeeded} 次。
                    </p>
                    <p>
                      视觉最小尺寸拆页 {response.fidelityReport.mergeStats.splitDueToVisualMinSize} 次，
                      真实溢出拆页 {response.fidelityReport.mergeStats.splitDueToTrueOverflow} 次，
                      字号下限拆页 {response.fidelityReport.mergeStats.splitDueToFontFloor} 次。
                    </p>
                  </div>
                ) : (
                  <p>生成后会显示顺序保真、字号一致性、合页结果和拆页原因。</p>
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
