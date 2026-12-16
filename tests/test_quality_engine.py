from io import BytesIO

import pandas as pd
import pytest
from openpyxl import load_workbook

import quality_engine
from quality_engine import (
    analyze_csv,
    analyze_frames,
    excel_sheet_names,
    export_report,
    read_csv_preview,
    read_excel,
    suggest_data_sheets,
    suggest_header_rows,
)


def find_rule(result, part):
    rows = result['rules'][result['rules']['Rule'].str.contains(part, regex=False)]
    assert len(rows) == 1, rows
    return rows.iloc[0]


def test_blanks_duplicates_types_spaces_and_email_rule():
    df = pd.DataFrame({
        'ID': [1, 2, 2, 4, 4],
        'email': ['ok@example.com', 'broken', 'broken', '', '  '],
        'value': [2, 'oops', 'oops', 5, 5],
        'name': [' Alex ', 'Bob', 'Bob', 'Kim', 'Kim'],
    })
    result = analyze_frames({'People': df}, keys={'People': ['ID']})
    assert result['score'] is not None and 0 <= result['score'] < 100
    assert int(result['sheets'].loc[0, 'Duplicate rows']) == 1
    assert int(find_rule(result, 'email: nonblank')['Failures']) == 2
    assert int(find_rule(result, 'email: basic email format')['Failures']) == 2
    assert int(find_rule(result, 'value: dominant data type')['Failures']) == 2
    assert int(find_rule(result, 'name: no edge whitespace')['Failures']) == 1
    assert int(find_rule(result, 'Key (ID)')['Failures']) == 2
    assert '4' in result['issues'].loc[result['issues']['Dimension'] == 'Uniqueness', 'Example Excel rows'].str.cat(sep=',')


def test_equal_weighting_between_sheets_and_rules():
    # A: one rule only (one row), value present = 100; B one row blank = 0.
    # Unevaluated blank columns are excluded from type/whitespace rules.
    result = analyze_frames({'A': pd.DataFrame({'only': [1]}), 'B': pd.DataFrame({'only': ['']})})
    assert result['sheets']['Score (%)'].tolist() == [100.0, 0.0]
    assert result['score'] == 50.0


def test_empty_and_no_columns_are_not_scored():
    result = analyze_frames({'empty': pd.DataFrame({'x': []}), 'nothing': pd.DataFrame()})
    assert result['score'] is None
    assert all(result['sheets']['Status'] == 'Not evaluated')
    assert result['issues'].empty and result['rules'].empty
    assert list(result['issues'].columns)[0] == 'Sheet'


def test_placeholders_are_review_only_not_missing():
    result = analyze_frames({'A': pd.DataFrame({'a': ['N/A', 'unknown']})})
    assert int(result['columns'].iloc[0]['Placeholders']) == 2
    assert int(result['columns'].iloc[0]['Missing']) == 0
    assert 'Review' in result['issues']['Dimension'].tolist()
    assert result['score'] == 100


def test_composite_key_blank_and_duplicate():
    result = analyze_frames({'x': pd.DataFrame({'a': [1, 1, None, 2], 'b': ['A', 'A', 'Z', 'B']})}, keys={'x': ['a', 'b']})
    assert int(find_rule(result, 'Key (a, b)')['Failures']) == 2


def test_read_excel_and_export_including_untrusted_formula_like_text(tmp_path):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        pd.DataFrame({'email': ['a@b.org', '=HYPERLINK("http://attacker", "click")'],
                      'x': [1, None]}).to_excel(writer, sheet_name='D', index=False)
    frames = read_excel(buf.getvalue(), 'example.xlsx')
    assert list(frames) == ['D']
    result = analyze_frames(frames)
    out = export_report(result)
    wb = load_workbook(BytesIO(out), read_only=True)
    assert wb.sheetnames == ['Overview', 'Sheet scores', 'Issues', 'Column profiles', 'Rule results']
    # String output from an untrusted workbook is not interpreted as Excel formula.
    issues = wb['Issues']
    assert issues.max_row >= 2
    assert all(cell.data_type != 'f' for row in issues.iter_rows() for cell in row)


def test_excel_reads_selected_data_sheet_and_supports_header_after_preamble():
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        pd.DataFrame([['Dashboard title']], columns=['Title']).to_excel(
            writer, sheet_name='JETI Adoption Overview', index=False
        )
        pd.DataFrame([[f'c{i}' for i in range(151)]]).to_excel(
            writer, sheet_name='Dashboard layout', index=False, header=False
        )
        pd.DataFrame([
            ['Illustrative input data - not actual records'],
            ['Description of this sample table'],
            ['Sample user ID', 'Division', 'Count'],
            ['DEMO-1', 'Trade', None],
        ]).to_excel(writer, sheet_name='Sample Data', index=False, header=False)
        pd.DataFrame([['chart value']], columns=['Chart']).to_excel(
            writer, sheet_name='Chart Data', index=False
        )

    data = buf.getvalue()
    names = excel_sheet_names(data, 'example.xlsx')
    assert suggest_data_sheets(names) == ['Sample Data']
    headers = suggest_header_rows(data, 'example.xlsx', ['Sample Data'])
    assert headers == {'Sample Data': 3}

    frames = read_excel(data, 'example.xlsx', ['Sample Data'], headers)
    assert list(frames) == ['Sample Data']
    assert list(frames['Sample Data'].columns) == ['Sample user ID', 'Division', 'Count']
    assert frames['Sample Data'].to_dict(orient='records') == [
        {'Sample user ID': 'DEMO-1', 'Division': 'Trade', 'Count': ''}
    ]
    result = analyze_frames(frames, row_offsets={'Sample Data': headers['Sample Data'] - 1})
    example_rows = result['issues'].loc[
        result['issues']['Dimension'] == 'Completeness', 'Example Excel rows'
    ].str.cat(sep=',')
    assert '4' in example_rows


def test_read_csv_as_single_table_with_utf8_bom():
    frames = read_excel('\ufeffemail,value\nok@example.com,1\n,2\n'.encode('utf-8'), 'example.csv')
    assert list(frames) == ['CSV']
    assert frames['CSV'].to_dict(orient='list') == {
        'email': ['ok@example.com', ''],
        'value': [1, 2],
    }


def test_streaming_csv_checks_duplicates_and_keys_across_chunks(monkeypatch):
    monkeypatch.setattr(quality_engine, 'CSV_CHUNK_ROWS', 2)
    data = b'id,email,value\n1,ok@example.com,a\n2,bad,b\n1,ok@example.com,a\n'
    preview = read_csv_preview(data)
    result = analyze_csv(data, keys={'CSV': ['id']}, preview=preview)

    assert int(result['sheets'].loc[0, 'Rows']) == 3
    assert int(result['sheets'].loc[0, 'Duplicate rows']) == 1
    assert int(find_rule(result, 'Exact duplicate rows')['Failures']) == 1
    assert int(find_rule(result, 'Key (id)')['Failures']) == 1
    uniqueness_examples = result['issues'].loc[
        result['issues']['Dimension'] == 'Uniqueness', 'Example Excel rows'
    ].str.cat(sep=',')
    assert '4' in uniqueness_examples


def test_streaming_csv_matches_existing_checks_for_small_file():
    data = b'id,email,name\n1,ok@example.com, Alice \n2,bad,N/A\n1,not-an-email,   \n'
    keys = {'CSV': ['id']}
    streaming = analyze_csv(data, keys=keys, preview=read_csv_preview(data))
    existing = analyze_frames(read_excel(data, 'example.csv'), keys=keys)

    assert streaming['score'] == existing['score']
    for frame_name in ('sheets', 'rules', 'issues', 'columns'):
        pd.testing.assert_frame_equal(
            streaming[frame_name], existing[frame_name], check_dtype=False
        )


def test_streaming_csv_uses_its_own_row_limit(monkeypatch):
    monkeypatch.setattr(quality_engine, 'MAX_ROWS', 1)
    monkeypatch.setattr(quality_engine, 'MAX_CSV_ROWS', 2)
    result = analyze_csv(b'id\n1\n2\n')
    assert int(result['sheets'].loc[0, 'Rows']) == 2

    with pytest.raises(ValueError, match='2 data rows'):
        analyze_csv(b'id\n1\n2\n3\n')


def test_streaming_csv_cleans_up_temporary_fingerprints(monkeypatch, tmp_path):
    from pathlib import Path

    original_temporary_directory = quality_engine.tempfile.TemporaryDirectory
    created = []

    def temporary_directory(prefix):
        directory = original_temporary_directory(prefix=prefix, dir=tmp_path)
        created.append(directory.name)
        return directory

    monkeypatch.setattr(quality_engine.tempfile, 'TemporaryDirectory', temporary_directory)
    analyze_csv(b'id\n1\n2\n')

    assert len(created) == 1
    assert not Path(created[0]).exists()


def test_invalid_file_rejected():
    with pytest.raises(ValueError, match='CSV file or Excel workbook'):
        read_excel(b'hello', 'x.txt')
    with pytest.raises(ValueError, match='Could not read'):
        read_excel(b'not real xlsx', 'x.xlsx')
    with pytest.raises(ValueError, match='100 MB'):
        read_excel(b'a' * (100 * 1024 * 1024 + 1), 'x.xlsx')


def test_row_limit():
    result = pd.DataFrame({'a': [1] * 100001})
    with pytest.raises(ValueError, match='exceeds'):
        analyze_frames({'lots': result})


def test_real_synthetic_demo_workbook():
    from pathlib import Path
    p = Path(__file__).resolve().parent.parent / 'sample_data_quality.xlsx'
    result = analyze_frames(read_excel(p.read_bytes(), p.name))
    assert len(result['sheets']) == 2
    assert (result['sheets']['Duplicate rows'] >= 1).any()
    assert (result['issues']['Dimension'] == 'Validity').any()
    assert len(export_report(result)) > 1000
