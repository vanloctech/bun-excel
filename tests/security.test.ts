import { describe, expect, test } from 'bun:test';
import { readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { unzipSync, zipSync } from 'fflate';
import { ExcelTemplate, readExcel, readExcelStream, writeExcel } from '../src';

const CMD_START_REGEX = /^=CMD/m;
const XML_ATTR_INJECTION_MARKER = 'attacker=';
const MALICIOUS_ZIP_ENTRY_REGEX = /Malicious zip entry detected/;

function readZipTextEntry(
  zip: Record<string, Uint8Array>,
  path: string,
  decoder: TextDecoder,
): string {
  const entry = zip[path];
  if (!entry) {
    throw new Error(`Missing ZIP entry: ${path}`);
  }
  return decoder.decode(entry);
}

describe('Security - Path Validation', () => {
  test('rejects path with null bytes', async () => {
    await expect(
      writeExcel('test\x00.xlsx', {
        worksheets: [{ name: 'S', rows: [] }],
      }),
    ).rejects.toThrow();
  });

  test('rejects path with null bytes on read', async () => {
    await expect(readExcel('test\x00.xlsx')).rejects.toThrow();
  });

  test('rejects empty path', async () => {
    await expect(
      writeExcel('', {
        worksheets: [{ name: 'S', rows: [] }],
      }),
    ).rejects.toThrow();
  });
});

describe('Security - Input Validation', () => {
  test('handles very long string values', async () => {
    const longStr = 'A'.repeat(50000);
    const path = './tests/.tmp/long-string.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Long',
          rows: [{ cells: [{ value: longStr }] }],
        },
      ],
    });

    const wb = await readExcel(path);
    expect(wb.worksheets[0].rows[0].cells[0].value).toBe(longStr);
  });

  test('handles null and undefined cell values', async () => {
    const path = './tests/.tmp/nulls.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Nulls',
          rows: [
            {
              cells: [
                { value: null },
                { value: undefined },
                { value: '' },
                { value: 0 },
              ],
            },
          ],
        },
      ],
    });

    const file = Bun.file(path);
    expect(file.size).toBeGreaterThan(0);
  });

  test('handles worksheet with no columns config', async () => {
    const path = './tests/.tmp/no-cols.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'NoCols',
          rows: [{ cells: [{ value: 'test' }] }],
        },
      ],
    });

    const wb = await readExcel(path);
    expect(wb.worksheets[0].rows[0].cells[0].value).toBe('test');
  });
});

describe('Edge Cases', () => {
  test('handles empty cells in sparse rows', async () => {
    const path = './tests/.tmp/sparse.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Sparse',
          rows: [
            {
              cells: [
                { value: 'A' },
                { value: null },
                { value: null },
                { value: 'D' },
              ],
            },
          ],
        },
      ],
    });

    const wb = await readExcel(path);
    const cells = wb.worksheets[0].rows[0].cells;
    expect(cells[0].value).toBe('A');
    expect(cells[3].value).toBe('D');
  });

  test('handles many sheets', async () => {
    const path = './tests/.tmp/many-sheets.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const worksheets = Array.from({ length: 10 }, (_, i) => ({
      name: `Sheet${i + 1}`,
      rows: [{ cells: [{ value: `Data from sheet ${i + 1}` }] }],
    }));

    await writeExcel(path, { worksheets });

    const wb = await readExcel(path);
    expect(wb.worksheets).toHaveLength(10);
    expect(wb.worksheets[9].name).toBe('Sheet10');
  });

  test('handles mixed value types in a row', async () => {
    const path = './tests/.tmp/mixed-types.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Mixed',
          rows: [
            {
              cells: [
                { value: 'text' },
                { value: 42 },
                { value: 3.14 },
                { value: true },
                { value: false },
                { value: null },
              ],
            },
          ],
        },
      ],
    });

    const wb = await readExcel(path);
    const cells = wb.worksheets[0].rows[0].cells;
    expect(cells[0].value).toBe('text');
    expect(cells[1].value).toBe(42);
    expect(cells[2].value).toBe(3.14);
    expect(cells[3].value).toBe(true);
    expect(cells[4].value).toBe(false);
  });

  test('handles all border styles', async () => {
    const path = './tests/.tmp/borders.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Borders',
          rows: [
            {
              cells: [
                {
                  value: 'Bordered',
                  style: {
                    border: {
                      top: { style: 'thin', color: '000000' },
                      bottom: { style: 'medium', color: 'FF0000' },
                      left: { style: 'thick', color: '00FF00' },
                      right: { style: 'dashed', color: '0000FF' },
                    },
                  },
                },
              ],
            },
          ],
        },
      ],
    });

    const wb = await readExcel(path);
    const cell = wb.worksheets[0].rows[0].cells[0];
    expect(cell.style?.border?.top?.style).toBe('thin');
    expect(cell.style?.border?.bottom?.style).toBe('medium');
  });
});

describe('Security - CSV Formula Injection', () => {
  test('neutralizes values starting with = by prefixing with quote', async () => {
    const path = './tests/.tmp/formula-inject.csv';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const { writeCSV } = await import('../src');
    await writeCSV(path, [['=CMD("calc")', 'safe']]);

    const content = await Bun.file(path).text();
    expect(content).toContain("'=CMD");
    expect(content).not.toMatch(CMD_START_REGEX);
  });

  test('neutralizes values starting with +, -, @', async () => {
    const path = './tests/.tmp/formula-inject2.csv';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const { writeCSV } = await import('../src');
    await writeCSV(path, [['+cmd|echo', '-1+1', '@SUM(A1)']]);

    const content = await Bun.file(path).text();
    expect(content).toContain("'+cmd");
    expect(content).toContain("'-1+1");
    expect(content).toContain("'@SUM");
  });

  test('CSV stream writer also neutralizes formula triggers', async () => {
    const path = './tests/.tmp/formula-inject-stream.csv';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const { createCSVStream } = await import('../src');
    const stream = createCSVStream(path);
    stream.writeRow(['=HYPERLINK("http://evil.com")']);
    await stream.end();

    const content = await Bun.file(path).text();
    expect(content).toContain("'=HYPERLINK");
  });
});

describe('Security - Stream Field Length', () => {
  test('readCSVStream rejects oversized fields', async () => {
    const path = './tests/.tmp/huge-field-stream.csv';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    // Create a CSV with a field > 1MB
    const hugeField = 'X'.repeat(1_100_000);
    await Bun.write(path, `a,${hugeField}\n`);

    const { readCSVStream } = await import('../src');
    const consume = async () => {
      for await (const _row of readCSVStream(path)) {
        // consume
      }
    };

    await expect(consume()).rejects.toThrow('maximum length');
  });
});

describe('Security - Numeric Attribute Sanitization', () => {
  test('writeExcel sanitizes numeric runtime values before writing XML attributes', async () => {
    const path = './tests/.tmp/runtime-attr-sanitize.xlsx';
    const attacker = '1" attacker="1';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Sanitized',
          freezePane: {
            row: attacker as unknown as number,
            col: attacker as unknown as number,
          },
          defaultRowHeight: attacker as unknown as number,
          defaultColWidth: attacker as unknown as number,
          columns: [{ width: attacker as unknown as number }],
          rows: [
            {
              height: attacker as unknown as number,
              cells: [
                {
                  value: 'safe',
                  style: {
                    font: {
                      size: attacker as unknown as number,
                    },
                  },
                },
              ],
            },
          ],
        },
      ],
    });

    const zip = unzipSync(new Uint8Array(await Bun.file(path).arrayBuffer()));
    const decoder = new TextDecoder('utf-8');
    const sheetXml = readZipTextEntry(zip, 'xl/worksheets/sheet1.xml', decoder);
    const stylesXml = readZipTextEntry(zip, 'xl/styles.xml', decoder);

    expect(sheetXml).not.toContain(XML_ATTR_INJECTION_MARKER);
    expect(stylesXml).not.toContain(XML_ATTR_INJECTION_MARKER);

    const wb = await readExcel(path);
    expect(wb.worksheets[0].rows[0].cells[0].value).toBe('safe');
  });

  test('streaming writers sanitize numeric runtime values before writing XML attributes', async () => {
    const attacker = '1" attacker="1';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const { createChunkedExcelStream, createExcelStream } = await import(
      '../src'
    );

    const cases = [
      {
        path: './tests/.tmp/runtime-attr-stream.xlsx',
        writer: createExcelStream('./tests/.tmp/runtime-attr-stream.xlsx', {
          freezePane: {
            row: attacker as unknown as number,
            col: attacker as unknown as number,
          },
          defaultRowHeight: attacker as unknown as number,
          columns: [{ width: attacker as unknown as number }],
        }),
      },
      {
        path: './tests/.tmp/runtime-attr-chunked.xlsx',
        writer: createChunkedExcelStream(
          './tests/.tmp/runtime-attr-chunked.xlsx',
          {
            freezePane: {
              row: attacker as unknown as number,
              col: attacker as unknown as number,
            },
            defaultRowHeight: attacker as unknown as number,
            columns: [{ width: attacker as unknown as number }],
          },
        ),
      },
    ];

    for (const entry of cases) {
      entry.writer.writeRow({
        height: attacker as unknown as number,
        cells: [
          {
            value: 'safe',
            style: {
              font: {
                size: attacker as unknown as number,
              },
            },
          },
        ],
      });
      await entry.writer.end();

      const zip = unzipSync(
        new Uint8Array(await Bun.file(entry.path).arrayBuffer()),
      );
      const decoder = new TextDecoder('utf-8');
      const sheetXml = readZipTextEntry(
        zip,
        'xl/worksheets/sheet1.xml',
        decoder,
      );
      const stylesXml = readZipTextEntry(zip, 'xl/styles.xml', decoder);

      expect(sheetXml).not.toContain(XML_ATTR_INJECTION_MARKER);
      expect(stylesXml).not.toContain(XML_ATTR_INJECTION_MARKER);

      const wb = await readExcel(entry.path);
      expect(wb.worksheets[0].rows[0].cells[0].value).toBe('safe');
    }
  });

  test('writeExcel rejects invalid runtime image coordinates', async () => {
    const path = './tests/.tmp/runtime-image-coords.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await expect(
      writeExcel(path, {
        worksheets: [
          {
            name: 'Images',
            rows: [],
            images: [
              {
                format: 'png',
                data: new Uint8Array([1, 2, 3]),
                range: {
                  startRow: '0</xdr:row><attack/>' as unknown as number,
                  startCol: 0,
                  endRow: 0,
                  endCol: 0,
                },
              },
            ],
          },
        ],
      }),
    ).rejects.toThrow('Invalid image startRow');
  });
});

describe('Security - Streaming XLSX Cleanup', () => {
  test('readExcelStream cleans up temp worksheet files when unzip fails', async () => {
    const path = './tests/.tmp/read-stream-cleanup.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    const encoder = new TextEncoder();
    const sheetXml = encoder.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"/></sheetData></worksheet>',
    );
    const zipBytes = zipSync({
      'xl/worksheets/sheet1.xml': sheetXml,
      '../evil.xml': encoder.encode('boom'),
    });
    await Bun.write(path, zipBytes);

    const before = readdirSync(tmpdir()).filter((name) =>
      name.startsWith('bun-excel-stream-'),
    ).length;

    const iterator = readExcelStream(path);
    await expect(iterator.next()).rejects.toThrow(MALICIOUS_ZIP_ENTRY_REGEX);

    const after = readdirSync(tmpdir()).filter((name) =>
      name.startsWith('bun-excel-stream-'),
    ).length;

    expect(after).toBe(before);
  });
});

describe('Security - Template Mode Bounds', () => {
  test('template mode rejects defined names outside Excel worksheet bounds', () => {
    const template = new ExcelTemplate({
      worksheets: [{ name: 'Sheet1', rows: [] }],
      definedNames: [
        {
          name: 'HugeRange',
          refersTo: '=Sheet1!A1048577',
        },
      ],
    });

    expect(() => template.setDefinedName('HugeRange', 'value')).toThrow(
      'outside Excel worksheet bounds',
    );
  });

  test('template mode ignores prototype-polluting patch keys', () => {
    const template = new ExcelTemplate({
      worksheets: [{ name: 'Sheet1', rows: [] }],
    });
    const pollutedInput = JSON.parse(
      '{"value":"safe","__proto__":{"polluted":"yes"}}',
    ) as Record<string, unknown>;

    template.setCell('Sheet1', 'A1', pollutedInput as never);

    expect(template.workbook.worksheets[0].rows[0].cells[0].value).toBe('safe');
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });
});

describe('Security - XML Entity Decoding', () => {
  test('readExcel does not double-unescape ampersand-escaped entities', async () => {
    const path = './tests/.tmp/double-unescape.xlsx';

    const { mkdirSync } = await import('node:fs');
    mkdirSync('./tests/.tmp', { recursive: true });

    await writeExcel(path, {
      worksheets: [
        {
          name: 'Sheet1',
          rows: [{ cells: [{ value: '&quot;' }] }],
        },
      ],
    });

    const workbook = await readExcel(path);
    expect(workbook.worksheets[0].rows[0].cells[0].value).toBe('&quot;');
  });
});

test('malformed ZIP64 missing size fields rejects without hanging (CVE-2026-45820)', async () => {
  // Isolate synchronous extraction so a regression cannot block the test runner.
  const child = Bun.spawn(
    [
      process.execPath,
      '-e',
      `
    import { zipSync, unzipSync } from 'fflate';
    const zip = Buffer.from(zipSync({ 'test.txt': new Uint8Array([65]) }));
    const eocd = zip.length - 22;
    const directory = zip.readUInt32LE(eocd + 16);
    zip.writeUInt32LE(0xffffffff, directory + 20);
    const zip64 = Buffer.alloc(76);
    zip64.writeUInt32LE(0x06064b50, 0);
    zip64.writeBigUInt64LE(44n, 4);
    zip64.writeUInt16LE(45, 12);
    zip64.writeUInt16LE(45, 14);
    zip64.writeBigUInt64LE(1n, 24);
    zip64.writeBigUInt64LE(1n, 32);
    zip64.writeBigUInt64LE(BigInt(eocd - directory), 40);
    zip64.writeBigUInt64LE(BigInt(directory), 48);
    zip64.writeUInt32LE(0x07064b50, 56);
    zip64.writeBigUInt64LE(BigInt(eocd), 64);
    zip64.writeUInt32LE(1, 72);
    const malformed = Buffer.concat([zip.subarray(0, eocd), zip64, zip.subarray(eocd)]);
    try {
      unzipSync(malformed);
      process.exit(1);
    } catch (error) {
      if (error.code !== 13) throw error;
      console.log('invalid ZIP64 rejected');
    }
  `,
    ],
    { stdout: 'pipe', stderr: 'pipe' },
  );
  const deadline = setTimeout(() => child.kill('SIGKILL'), 3000);
  try {
    const [status, stdout, stderr] = await Promise.all([
      child.exited,
      new Response(child.stdout).text(),
      new Response(child.stderr).text(),
    ]);
    expect({ status, stderr }).toEqual({ status: 0, stderr: '' });
    expect(stdout.trim()).toBe('invalid ZIP64 rejected');
  } finally {
    clearTimeout(deadline);
  }
});

describe('Security - Hardening regressions', () => {
  const dir = './tests/.tmp/hardening';
  const { mkdirSync } = require('node:fs') as typeof import('node:fs');
  mkdirSync(dir, { recursive: true });
  const encoder = new TextEncoder();

  function writeRawXlsx(
    path: string,
    sheetXml: string,
    extra: Record<string, string> = {},
  ): Promise<number> {
    const files: Record<string, Uint8Array> = {
      'xl/workbook.xml': encoder.encode(
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>',
      ),
      'xl/_rels/workbook.xml.rels': encoder.encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
      ),
      'xl/worksheets/sheet1.xml': encoder.encode(
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${sheetXml}</worksheet>`,
      ),
    };
    for (const [name, data] of Object.entries(extra))
      files[name] = encoder.encode(data);
    return Bun.write(path, zipSync(files, { level: 9 }));
  }

  test('escapes hyperlink targets in worksheet relationships', async () => {
    const path = `${dir}/hyperlink.xlsx`;
    const injected =
      'https://a.test/?x=1&y=2" TargetMode="External"/><Relationship Id="rId9" Target="file:///x';
    await writeExcel(path, {
      worksheets: [
        {
          name: 'Sheet1',
          rows: [
            { cells: [{ value: 'link', hyperlink: { target: injected } }] },
          ],
        },
      ],
    });
    const zip = unzipSync(await Bun.file(path).bytes());
    const rels = readZipTextEntry(
      zip,
      'xl/worksheets/_rels/sheet1.xml.rels',
      new TextDecoder(),
    );
    expect(rels).not.toContain('Id="rId9"');
    const workbook = await readExcel(path);
    expect(workbook.worksheets[0].rows[0].cells[0].hyperlink?.target).toBe(
      injected,
    );
  });

  test('strips XML-invalid control characters and skips non-finite numbers', async () => {
    const path = `${dir}/controls.xlsx`;
    await writeExcel(path, {
      worksheets: [
        {
          name: 'Sheet1',
          rows: [
            {
              cells: [
                { value: 'a\u0001b\u0008c\uFFFE' },
                { value: Number.NaN },
                { value: Number.POSITIVE_INFINITY },
                { value: new Date(Number.NaN) },
                { value: 7 },
              ],
            },
          ],
        },
      ],
    });
    const cells = (await readExcel(path)).worksheets[0].rows[0].cells;
    expect(cells.map((cell) => cell.value)).toEqual([
      'abc',
      null,
      null,
      null,
      7,
    ]);
  });

  test('rejects unsupported runtime image formats', async () => {
    await expect(
      writeExcel(`${dir}/image.xlsx`, {
        worksheets: [
          {
            name: 'Sheet1',
            rows: [],
            images: [
              {
                data: new Uint8Array([1]),
                format: 'png/../../x"' as 'png',
                range: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
              },
            ],
          },
        ],
      }),
    ).rejects.toThrow('Unsupported image format');
  });

  test('CSV writer keeps real negative numbers numeric', async () => {
    const { writeCSV } = await import('../src');
    const path = `${dir}/numbers.csv`;
    await writeCSV(path, [[-5, '-5']]);
    expect((await Bun.file(path).text()).trim()).toBe("-5,'-5");
  });

  test('sparse cell references cannot expand into unbounded filler cells', async () => {
    const path = `${dir}/sparse.xlsx`;
    let rows = '';
    for (let i = 1; i <= 2_000; i++)
      rows += `<row r="${i}"><c r="XFD${i}"><v>1</v></c></row>`;
    await writeRawXlsx(path, `<sheetData>${rows}</sheetData>`);
    await expect(readExcel(path)).rejects.toThrow('too many empty cells');

    let duplicates = '';
    for (let i = 0; i < 5_000; i++)
      duplicates += '<row r="1"><c r="XFD1"><v>1</v></c></row>';
    await writeRawXlsx(path, `<sheetData>${duplicates}</sheetData>`);
    await expect(
      (async () => {
        for await (const _row of readExcelStream(path)) {
          // drain
        }
      })(),
    ).rejects.toThrow('too many empty cells');
  });

  test('column ranges and comment references stay inside worksheet bounds', async () => {
    const path = `${dir}/bounds.xlsx`;
    await writeRawXlsx(
      path,
      '<cols><col min="-100000000" max="2" width="9"/></cols><sheetData/>',
    );
    const columns = (await readExcel(path)).worksheets[0].columns;
    expect(columns?.length).toBe(2);

    await writeRawXlsx(path, '<sheetData/>', {
      'xl/worksheets/_rels/sheet1.xml.rels':
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>',
      'xl/comments1.xml':
        '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>a</author></authors><commentList><comment ref="A10000000" authorId="0"><text><t>x</t></text></comment></commentList></comments>',
    });
    await expect(readExcel(path)).rejects.toThrow(
      'outside Excel worksheet bounds',
    );
  });

  test('XML node limit is enforced before building the tree', async () => {
    const path = `${dir}/nodes.xlsx`;
    await writeRawXlsx(path, `<sheetData/>${'<a/>'.repeat(600_000)}`);
    await expect(readExcel(path)).rejects.toThrow('maximum node count');
  });

  test('literal < in CDATA and comments does not count toward the node limit', async () => {
    const path = `${dir}/cdata.xlsx`;
    const text = '<'.repeat(600_000);
    await writeRawXlsx(
      path,
      `<!--${text}--><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[${text}]]></t></is></c></row></sheetData>`,
    );
    const workbook = await readExcel(path);
    expect(workbook.worksheets[0].rows[0].cells[0].value).toBe(text);
  });

  test('oversized number formats are not analysed per cell', async () => {
    const path = `${dir}/numfmt.xlsx`;
    let cells = '';
    for (let i = 1; i <= 200; i++) cells += `<c r="A${i}" s="1"><v>1</v></c>`;
    await writeRawXlsx(
      path,
      `<sheetData><row r="1">${cells}</row></sheetData>`,
      {
        'xl/styles.xml': `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="200" formatCode="${'['.repeat(40_000)}"/></numFmts><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="200" applyNumberFormat="1"/></cellXfs></styleSheet>`,
      },
    );
    const started = performance.now();
    await readExcel(path);
    expect(performance.now() - started).toBeLessThan(2_000);
  });

  test('CSV rows are limited in field count', async () => {
    const { readCSVStream } = await import('../src');
    const path = `${dir}/fields.csv`;
    await Bun.write(path, ','.repeat(70_000));
    await expect(
      (async () => {
        for await (const _row of readCSVStream(path)) {
          // drain
        }
      })(),
    ).rejects.toThrow('maximum field count');
  });

  test('Content-Disposition encodes non-ASCII and unsafe filenames', async () => {
    const { buildContentDisposition } = await import(
      '../src/excel/export-engine'
    );
    expect(buildContentDisposition('report.xlsx')).toBe(
      'attachment; filename="report.xlsx"',
    );
    const vietnamese = buildContentDisposition('Đơn hàng.xlsx');
    expect(vietnamese).toContain(
      "filename*=UTF-8''%C4%90%C6%A1n%20h%C3%A0ng.xlsx",
    );
    expect(
      () => new Headers({ 'content-disposition': vietnamese }),
    ).not.toThrow();
    expect(buildContentDisposition('evil\\"\r\n.xlsx')).toStartWith(
      'attachment; filename="evil__.xlsx"',
    );
  });

  test('rejects worksheet names Excel cannot open', async () => {
    const invalid = [
      '',
      'x'.repeat(32),
      'Bad[1]',
      'a:b',
      'a*b',
      'a?b',
      'a/b',
      'a\\b',
      "'quoted",
      'tab\tname',
      'History',
    ];
    for (const name of invalid) {
      await expect(
        writeExcel(`${dir}/sheet-name.xlsx`, {
          worksheets: [{ name, rows: [] }],
        }),
      ).rejects.toThrow('Worksheet name');
    }
    await expect(
      writeExcel(`${dir}/sheet-name.xlsx`, {
        worksheets: [
          { name: 'Data', rows: [] },
          { name: 'DATA', rows: [] },
        ],
      }),
    ).rejects.toThrow('Duplicate worksheet name');

    const ok = 'Đơn hàng & 📦 (2026)'.padEnd(31, '.').slice(0, 31);
    await writeExcel(`${dir}/sheet-name.xlsx`, {
      worksheets: [{ name: ok, rows: [] }],
    });
    expect((await readExcel(`${dir}/sheet-name.xlsx`)).worksheets[0].name).toBe(
      ok,
    );

    const { createChunkedExcelStream, createMultiSheetExcelStream } =
      await import('../src');
    expect(() =>
      createChunkedExcelStream(`${dir}/stream.xlsx`, { sheetName: 'a/b' }),
    ).toThrow('Worksheet name');
    const multi = createMultiSheetExcelStream(`${dir}/multi.xlsx`);
    try {
      multi.addSheet('Orders');
      expect(() => multi.addSheet('a?b')).toThrow('Worksheet name');
      expect(() => multi.addSheet('ORDERS')).toThrow(
        'Duplicate worksheet name',
      );
    } finally {
      await multi.cancel();
    }
  });

  test('CSV quotes alternate delimiters so a second field cannot become a formula', async () => {
    const { writeCSV } = await import('../src');
    const path = `${dir}/alt-delimiters.csv`;
    await writeCSV(path, [["x;=cmd|' /C calc'!A0", 'a\t=1+1', 'p|q', 'plain']]);
    expect((await Bun.file(path).text()).trim()).toBe(
      `"x;=cmd|' /C calc'!A0","a\t=1+1","p|q",plain`,
    );
  });
});
