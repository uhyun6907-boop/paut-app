/**
 * 명세서 탭: OneDrive 거래명세서를 읽어 보여 주기만 한다.
 */
import type { AppConfig } from "../domain/types";
import type { GraphClient } from "../sync/graph";
import { fileOf } from "./engine";
import { unzipXlsx, workbookSheets } from "./ooxml";
import { cachedDownload } from "./readCache";
import { readStatement, type StatementView } from "./statementBook";

export interface StatementSheetView extends StatementView {
  fileName: string;
}

export async function readStatementWorkbook(client: GraphClient, config: AppConfig, force = false): Promise<StatementSheetView[]> {
  const files = [fileOf(config, "statement"), fileOf(config, "statementAj")].filter((file): file is NonNullable<typeof file> => !!file?.id);
  const out: StatementSheetView[] = [];
  for (const file of files) {
    const bytes = await cachedDownload(client, file.id, force);
    const zip = unzipXlsx(bytes);
    for (const sheet of workbookSheets(zip)) {
      if (sheet.name.trim().endsWith("RT")) continue;
      const view = readStatement(zip, sheet.name);
      if (!view.paut.length) continue;
      out.push({ ...view, fileName: file.name });
    }
  }
  return out;
}
