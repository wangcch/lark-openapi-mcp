import { McpTool } from '../../../../types';
import * as lark from '@larksuiteoapi/node-sdk';
import { z } from 'zod';

// Tool name type
export type sheetsBuiltinToolName =
  | 'sheets.builtin.readRange'
  | 'sheets.builtin.batchReadRanges'
  | 'sheets.builtin.writeRange'
  | 'sheets.builtin.batchWriteRanges'
  | 'sheets.builtin.prependData'
  | 'sheets.builtin.appendData';

/**
 * Read a single range of data from a spreadsheet
 * API: GET /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values/:range
 */
export const larkSheetsBuiltinReadRangeTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.readRange',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Read a single range-Read cell values from a specified range in a spreadsheet. The range format is `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`. Supports returning formulas, unmerged cells, datetime in numeric format, and user display name via query params.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
      range: z
        .string()
        .describe(
          'The read range. Format: `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`. You can get sheetId by calling the "Get a sheet" API.',
        ),
    }),
    params: z
      .object({
        valueRenderOption: z
          .enum(['ToString', 'Formula', 'FormattedValue', 'UnformattedValue'])
          .describe(
            'How to render the value. ToString: render as string (default). Formula: return formula if cell is formula. FormattedValue: computed and formatted value. UnformattedValue: computed but unformatted value.',
          )
          .optional(),
        dateTimeRenderOption: z
          .enum(['FormattedString'])
          .describe(
            'How to render datetime. FormattedString: render datetime as string in the date format of the cell.',
          )
          .optional(),
      })
      .optional(),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token, range } = params.path || {};

      const queryParts: string[] = [];
      if (params.params?.valueRenderOption) {
        queryParts.push(`valueRenderOption=${params.params.valueRenderOption}`);
      }
      if (params.params?.dateTimeRenderOption) {
        queryParts.push(`dateTimeRenderOption=${params.params.dateTimeRenderOption}`);
      }
      const queryString = queryParts.length > 0 ? `?${queryParts.join('&')}` : '';

      const requestOptions: any = {
        method: 'GET',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values/${range}${queryString}`,
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

/**
 * Batch read multiple ranges of data from a spreadsheet
 * API: GET /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_batch_get
 */
export const larkSheetsBuiltinBatchReadRangesTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.batchReadRanges',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Batch read ranges-Read cell values from multiple specified ranges in a spreadsheet in a single request. Each range format is `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    params: z.object({
      ranges: z
        .array(z.string())
        .describe(
          'Array of ranges to read. Each range format: `<sheetId>!<startCell>:<endCell>`, e.g., ["sjd4we!A1:C5", "sjd4we!E1:G5"].',
        ),
      valueRenderOption: z
        .enum(['ToString', 'Formula', 'FormattedValue', 'UnformattedValue'])
        .describe(
          'How to render the value. ToString: render as string (default). Formula: return formula. FormattedValue: computed and formatted value. UnformattedValue: computed but unformatted value.',
        )
        .optional(),
      dateTimeRenderOption: z
        .enum(['FormattedString'])
        .describe('How to render datetime. FormattedString: render datetime as string.')
        .optional(),
    }),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};
      const { ranges, valueRenderOption, dateTimeRenderOption } = params.params || {};

      const queryParts: string[] = [];
      if (ranges && ranges.length > 0) {
        for (const r of ranges) {
          queryParts.push(`ranges=${encodeURIComponent(r)}`);
        }
      }
      if (valueRenderOption) {
        queryParts.push(`valueRenderOption=${valueRenderOption}`);
      }
      if (dateTimeRenderOption) {
        queryParts.push(`dateTimeRenderOption=${dateTimeRenderOption}`);
      }
      const queryString = queryParts.length > 0 ? `?${queryParts.join('&')}` : '';

      const requestOptions: any = {
        method: 'GET',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values_batch_get${queryString}`,
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

/**
 * Write data to a single range in a spreadsheet
 * API: PUT /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values
 */
export const larkSheetsBuiltinWriteRangeTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.writeRange',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Write to a single range-Write values to a specified range in a spreadsheet. Supports writing strings, numbers, booleans, formulas, URLs, emails, and @user mentions. The range format is `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe('The range to write. Format: `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`.'),
        values: z
          .array(z.array(z.any()))
          .describe(
            'A 2D array of values to write. Each inner array represents a row. Supports types: string, number, boolean, null (clear cell), formula string starting with "=".',
          ),
      }),
    }),
    params: z
      .object({
        valueInputOption: z
          .enum(['USER_ENTERED', 'RAW'])
          .describe(
            'How to interpret input values. USER_ENTERED: parse as if user typed (formulas calculated, dates formatted). RAW: store as plain text (default).',
          )
          .optional(),
      })
      .optional(),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};

      const queryParts: string[] = [];
      if (params.params?.valueInputOption) {
        queryParts.push(`valueInputOption=${params.params.valueInputOption}`);
      }
      const queryString = queryParts.length > 0 ? `?${queryParts.join('&')}` : '';

      const requestOptions: any = {
        method: 'PUT',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values${queryString}`,
        data: {
          valueRange: params.data?.valueRange,
        },
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

/**
 * Batch write data to multiple ranges in a spreadsheet
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_batch_update
 */
export const larkSheetsBuiltinBatchWriteRangesTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.batchWriteRanges',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Batch write to ranges-Write values to multiple specified ranges in a spreadsheet in a single request. Each range format is `<sheetId>!<startCell>:<endCell>`.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRanges: z
        .array(
          z.object({
            range: z.string().describe('The range to write. Format: `<sheetId>!<startCell>:<endCell>`.'),
            values: z
              .array(z.array(z.any()))
              .describe('A 2D array of values to write. Each inner array represents a row.'),
          }),
        )
        .describe('Array of valueRange objects, each specifying a range and values.'),
    }),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};

      const requestOptions: any = {
        method: 'POST',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values_batch_update`,
        data: {
          valueRanges: params.data?.valueRanges,
        },
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

/**
 * Prepend data before existing data in a spreadsheet range
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_prepend
 */
export const larkSheetsBuiltinPrependDataTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.prependData',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Prepend data-Insert data before existing data in a specified range. Existing data in the range will be shifted down. The range format is `<sheetId>!<startCell>:<endCell>`.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe('The range to prepend. Format: `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`.'),
        values: z
          .array(z.array(z.any()))
          .describe('A 2D array of values to prepend. Each inner array represents a row.'),
      }),
    }),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};

      const requestOptions: any = {
        method: 'POST',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values_prepend`,
        data: {
          valueRange: params.data?.valueRange,
        },
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

/**
 * Append data after existing data in a spreadsheet range
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_append
 */
export const larkSheetsBuiltinAppendDataTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.appendData',
  accessTokens: ['tenant', 'user'],
  description:
    '[Feishu/Lark]-Docs-Sheets-Data-Append data-Append data after existing data in a specified range. The system auto-detects the last row with data in the range and appends below it. The range format is `<sheetId>!<startCell>:<endCell>`.',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          'Spreadsheet token. You can get it from the spreadsheet URL: https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe('The range to append. Format: `<sheetId>!<startCell>:<endCell>`, e.g., `sjd4we!A1:C5`.'),
        values: z
          .array(z.array(z.any()))
          .describe('A 2D array of values to append. Each inner array represents a row.'),
      }),
    }),
    params: z
      .object({
        insertDataOption: z
          .enum(['OVERWRITE', 'INSERT_ROWS'])
          .describe(
            'How to insert data. OVERWRITE: directly overwrite existing data after the detected range (default). INSERT_ROWS: insert new empty rows then fill data.',
          )
          .optional(),
      })
      .optional(),
    useUAT: z.boolean().describe('Use user access token, otherwise use tenant access token').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};

      const queryParts: string[] = [];
      if (params.params?.insertDataOption) {
        queryParts.push(`insertDataOption=${params.params.insertDataOption}`);
      }
      const queryString = queryParts.length > 0 ? `?${queryParts.join('&')}` : '';

      const requestOptions: any = {
        method: 'POST',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values_append${queryString}`,
        data: {
          valueRange: params.data?.valueRange,
        },
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.request(requestOptions, lark.withUserAccessToken(userAccessToken))
          : await client.request(requestOptions);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response?.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || (error as any)?.message || error),
          },
        ],
      };
    }
  },
};

export const sheetsBuiltinTools: McpTool[] = [
  larkSheetsBuiltinReadRangeTool,
  larkSheetsBuiltinBatchReadRangesTool,
  larkSheetsBuiltinWriteRangeTool,
  larkSheetsBuiltinBatchWriteRangesTool,
  larkSheetsBuiltinPrependDataTool,
  larkSheetsBuiltinAppendDataTool,
];
