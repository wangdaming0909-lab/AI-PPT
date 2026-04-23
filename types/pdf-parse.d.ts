declare module "pdf-parse" {
  type PdfParseResult = {
    numpages: number;
    numrender: number;
    info?: Record<string, unknown>;
    metadata?: unknown;
    version?: string;
    text: string;
  };

  export default function pdf(dataBuffer: Buffer): Promise<PdfParseResult>;
}
