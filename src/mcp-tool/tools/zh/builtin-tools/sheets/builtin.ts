import { McpTool } from '../../../../types';
import * as lark from '@larksuiteoapi/node-sdk';
import { z } from 'zod';

// 工具名称类型
export type sheetsBuiltinToolName =
  | 'sheets.builtin.readRange'
  | 'sheets.builtin.batchReadRanges'
  | 'sheets.builtin.writeRange'
  | 'sheets.builtin.batchWriteRanges'
  | 'sheets.builtin.prependData'
  | 'sheets.builtin.appendData';

/**
 * 读取电子表格单个范围的数据
 * API: GET /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values/:range
 */
export const larkSheetsBuiltinReadRangeTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.readRange',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-读取单个范围-读取电子表格中指定范围的单元格数据。范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`，如 `sjd4we!A1:C5`。支持通过查询参数返回公式、未合并单元格、数值格式的日期时间等。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
      range: z
        .string()
        .describe(
          '读取范围。格式为 `<sheetId>!<起始单元格>:<结束单元格>`，如 `sjd4we!A1:C5`。sheetId 可通过"获取工作表"接口获取。',
        ),
    }),
    params: z
      .object({
        valueRenderOption: z
          .enum(['ToString', 'Formula', 'FormattedValue', 'UnformattedValue'])
          .describe(
            '值的渲染方式。ToString：渲染为字符串（默认）。Formula：如果单元格是公式则返回公式。FormattedValue：计算并格式化后的值。UnformattedValue：计算但未格式化的值。',
          )
          .optional(),
        dateTimeRenderOption: z
          .enum(['FormattedString'])
          .describe('日期时间的渲染方式。FormattedString：按单元格日期格式渲染为字符串。')
          .optional(),
      })
      .optional(),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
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
 * 批量读取电子表格多个范围的数据
 * API: GET /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_batch_get
 */
export const larkSheetsBuiltinBatchReadRangesTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.batchReadRanges',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-批量读取范围-在一次请求中读取电子表格中多个指定范围的单元格数据。每个范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    params: z.object({
      ranges: z
        .array(z.string())
        .describe(
          '需要读取的范围数组。每个范围格式：`<sheetId>!<起始单元格>:<结束单元格>`，如 ["sjd4we!A1:C5", "sjd4we!E1:G5"]。',
        ),
      valueRenderOption: z
        .enum(['ToString', 'Formula', 'FormattedValue', 'UnformattedValue'])
        .describe(
          '值的渲染方式。ToString：渲染为字符串（默认）。Formula：返回公式。FormattedValue：计算并格式化后的值。UnformattedValue：计算但未格式化的值。',
        )
        .optional(),
      dateTimeRenderOption: z
        .enum(['FormattedString'])
        .describe('日期时间的渲染方式。FormattedString：渲染为日期字符串。')
        .optional(),
    }),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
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
 * 向电子表格单个范围写入数据
 * API: PUT /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values
 */
export const larkSheetsBuiltinWriteRangeTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.writeRange',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-写入单个范围-向电子表格中指定范围写入数据。支持写入字符串、数字、布尔值、公式、URL、邮箱和 @用户 等类型。范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe(
            '写入范围。格式为 `<sheetId>!<起始单元格>:<结束单元格>`，如 `sjd4we!A1:C5`。',
          ),
        values: z
          .array(z.array(z.any()))
          .describe(
            '写入的二维数组数据。每个内层数组代表一行数据。支持类型：字符串、数字、布尔值、null（清除单元格）、以 "=" 开头的公式字符串。',
          ),
      }),
    }),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const { spreadsheet_token } = params.path || {};

      const requestOptions: any = {
        method: 'PUT',
        url: `/open-apis/sheets/v2/spreadsheets/${spreadsheet_token}/values`,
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
 * 批量向电子表格多个范围写入数据
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_batch_update
 */
export const larkSheetsBuiltinBatchWriteRangesTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.batchWriteRanges',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-批量写入范围-在一次请求中向电子表格中多个指定范围写入数据。每个范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRanges: z
        .array(
          z.object({
            range: z
              .string()
              .describe('写入范围。格式为 `<sheetId>!<起始单元格>:<结束单元格>`。'),
            values: z
              .array(z.array(z.any()))
              .describe('写入的二维数组数据。每个内层数组代表一行数据。'),
          }),
        )
        .describe('valueRange 对象数组，每个对象指定一个范围和要写入的数据。'),
    }),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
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
 * 在电子表格范围中前插数据
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_prepend
 */
export const larkSheetsBuiltinPrependDataTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.prependData',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-前插数据-在指定范围的现有数据前插入数据。范围中已有的数据将向下移动。范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe(
            '前插范围。格式为 `<sheetId>!<起始单元格>:<结束单元格>`，如 `sjd4we!A1:C5`。',
          ),
        values: z
          .array(z.array(z.any()))
          .describe(
            '要前插的二维数组数据。每个内层数组代表一行数据。',
          ),
      }),
    }),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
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
 * 在电子表格范围中追加数据
 * API: POST /open-apis/sheets/v2/spreadsheets/:spreadsheetToken/values_append
 */
export const larkSheetsBuiltinAppendDataTool: McpTool = {
  project: 'sheets',
  name: 'sheets.builtin.appendData',
  accessTokens: ['tenant', 'user'],
  description:
    '[飞书/Lark]-云文档-电子表格-数据-追加数据-在指定范围的现有数据后追加数据。系统会自动检测范围内最后一行有数据的位置，并在其下方追加。范围格式为 `<sheetId>!<起始单元格>:<结束单元格>`。',
  schema: {
    path: z.object({
      spreadsheet_token: z
        .string()
        .describe(
          '电子表格的 token。可以从电子表格 URL 中获取：https://sample.feishu.cn/sheets/<spreadsheet_token>',
        ),
    }),
    data: z.object({
      valueRange: z.object({
        range: z
          .string()
          .describe(
            '追加范围。格式为 `<sheetId>!<起始单元格>:<结束单元格>`，如 `sjd4we!A1:C5`。',
          ),
        values: z
          .array(z.array(z.any()))
          .describe(
            '要追加的二维数组数据。每个内层数组代表一行数据。',
          ),
      }),
    }),
    params: z
      .object({
        insertDataOption: z
          .enum(['OVERWRITE', 'INSERT_ROWS'])
          .describe(
            '数据插入方式。OVERWRITE：直接覆盖检测范围后的已有数据（默认）。INSERT_ROWS：先插入新的空行再填充数据。',
          )
          .optional(),
      })
      .optional(),
    useUAT: z
      .boolean()
      .describe('是否使用用户身份请求，false 则使用应用身份请求')
      .optional(),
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
