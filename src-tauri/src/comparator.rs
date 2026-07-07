use std::collections::{HashMap, HashSet};
use std::fs;
use std::path::{Path, PathBuf};

use calamine::{open_workbook_auto, Data, Reader};
use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder, Workbook, XlsxError};
use serde::{Deserialize, Serialize};
use thiserror::Error;

const OUTPUT_FILE_NAME: &str = "业务单元数据比对结果.xlsx";

#[derive(Debug, Error)]
pub enum CompareError {
    #[error("填报数据源文件不存在：{0}")]
    FillFileMissing(String),
    #[error("系统数据源文件不存在：{0}")]
    SystemFileMissing(String),
    #[error("输出目录不存在且无法创建：{0}")]
    OutputDirCreate(String),
    #[error("无效的列字母：{0}")]
    InvalidColumn(String),
    #[error("Excel 读取失败：{0}")]
    ExcelRead(String),
    #[error("Excel 写入失败：{0}")]
    ExcelWrite(String),
    #[error("系统数据源未读取到任何有效数据")]
    EmptySystemData,
}

impl From<XlsxError> for CompareError {
    fn from(value: XlsxError) -> Self {
        Self::ExcelWrite(value.to_string())
    }
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CompareRequest {
    pub fill_file_path: String,
    pub system_file_path: String,
    pub fill_start_row: u32,
    pub system_start_row: u32,
    pub output_dir: String,
    pub columns: ColumnMapping,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnMapping {
    pub business_name_fill: String,
    pub business_name_system: String,
    pub parent_name_fill: String,
    pub parent_code_system: String,
    pub legal_entity_fill: String,
    pub legal_entity_system: String,
    pub form_fill: String,
    pub form_system: String,
    pub credit_code_fill: String,
    pub credit_code_system: String,
    pub system_code_col: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CompareSummary {
    pub total: usize,
    pub matched: usize,
    pub mismatched: usize,
    pub unmatchable: usize,
    pub output_file: String,
}

#[derive(Debug, Clone)]
struct FillRecord {
    row: u32,
    name: String,
    form: String,
    parent_name: String,
    legal_entity: String,
    credit_code: String,
}

#[derive(Debug, Clone)]
struct SystemRecord {
    code: String,
    name: String,
    parent_code: String,
    legal_entity: String,
    org_type: String,
    credit_code: String,
}

#[derive(Debug, Clone)]
struct ComparisonRow {
    system_code: String,
    fill_name: String,
    system_name: String,
    name_match: String,
    fill_parent_name: String,
    system_parent_name: String,
    system_parent_code: String,
    parent_name_match: String,
    fill_legal_entity: String,
    system_legal_entity: String,
    legal_entity_match: String,
    fill_form: String,
    system_org_type: String,
    form_match: String,
    fill_credit_code: String,
    system_credit_code: String,
    credit_code_match: String,
    overall_match: String,
}

#[derive(Debug, Clone)]
struct ColumnIndexes {
    business_name_fill: usize,
    business_name_system: usize,
    parent_name_fill: usize,
    parent_code_system: usize,
    legal_entity_fill: usize,
    legal_entity_system: usize,
    form_fill: usize,
    form_system: usize,
    credit_code_fill: usize,
    credit_code_system: usize,
    system_code_col: usize,
}

pub fn compare(request: CompareRequest) -> Result<CompareSummary, CompareError> {
    let fill_path = PathBuf::from(request.fill_file_path.trim());
    let system_path = PathBuf::from(request.system_file_path.trim());

    if !fill_path.exists() {
        return Err(CompareError::FillFileMissing(
            fill_path.display().to_string(),
        ));
    }
    if !system_path.exists() {
        return Err(CompareError::SystemFileMissing(
            system_path.display().to_string(),
        ));
    }

    let indexes = ColumnIndexes::try_from(&request.columns)?;
    let output_dir = resolve_output_dir(&request.output_dir, &fill_path)?;
    let output_file = output_dir.join(OUTPUT_FILE_NAME);

    let fill_data = read_fill_data(&fill_path, request.fill_start_row, &indexes)?;
    let system_data = read_system_data(&system_path, request.system_start_row, &indexes)?;

    if system_data.is_empty() {
        return Err(CompareError::EmptySystemData);
    }

    let code_to_name: HashMap<String, String> = system_data
        .iter()
        .filter(|record| !record.code.is_empty())
        .map(|record| (record.code.clone(), record.name.clone()))
        .collect();

    let fill_normalized_index: HashMap<String, FillRecord> = fill_data
        .iter()
        .filter_map(|record| {
            let key = normalize_name(&record.name);
            (!key.is_empty()).then(|| (key, record.clone()))
        })
        .collect();

    let mut matched_fill_rows = HashSet::new();
    let mut comparison_results = Vec::new();

    for system_record in &system_data {
        let system_name_normalized = normalize_name(&system_record.name);
        let fill_record = fill_normalized_index.get(&system_name_normalized);

        if let Some(record) = fill_record {
            matched_fill_rows.insert(record.row);
        }

        comparison_results.push(build_comparison_row(
            Some(system_record),
            fill_record,
            &code_to_name,
        ));
    }

    for fill_record in &fill_data {
        if matched_fill_rows.contains(&fill_record.row) {
            continue;
        }

        comparison_results.push(build_comparison_row(None, Some(fill_record), &code_to_name));
    }

    comparison_results.sort_by_key(|row| format!("{}{}", row.fill_name, row.system_name));

    write_output_xlsx(&comparison_results, &output_file)?;

    let matched = comparison_results
        .iter()
        .filter(|row| row.overall_match == "一致")
        .count();
    let mismatched = comparison_results
        .iter()
        .filter(|row| row.overall_match == "不一致")
        .count();
    let unmatchable = comparison_results
        .iter()
        .filter(|row| row.overall_match == "填报/系统无法匹配")
        .count();

    Ok(CompareSummary {
        total: system_data.len(),
        matched,
        mismatched,
        unmatchable,
        output_file: output_file.display().to_string(),
    })
}

fn resolve_output_dir(output_dir: &str, fill_path: &Path) -> Result<PathBuf, CompareError> {
    let output_dir = output_dir.trim();
    let path = if output_dir.is_empty() {
        fill_path
            .parent()
            .map(Path::to_path_buf)
            .unwrap_or_else(|| PathBuf::from("."))
    } else {
        PathBuf::from(output_dir)
    };

    fs::create_dir_all(&path)
        .map_err(|_| CompareError::OutputDirCreate(path.display().to_string()))?;
    Ok(path)
}

fn read_fill_data(
    file_path: &Path,
    start_row: u32,
    indexes: &ColumnIndexes,
) -> Result<Vec<FillRecord>, CompareError> {
    let rows = read_first_sheet(file_path)?;
    let start_index = start_row.saturating_sub(1) as usize;
    let mut result = Vec::new();

    for (zero_based_row, row) in rows.iter().enumerate().skip(start_index) {
        let record = FillRecord {
            row: (zero_based_row + 1) as u32,
            name: cell_to_string(row.get(indexes.business_name_fill)),
            form: cell_to_string(row.get(indexes.form_fill)),
            parent_name: cell_to_string(row.get(indexes.parent_name_fill)),
            legal_entity: cell_to_string(row.get(indexes.legal_entity_fill)),
            credit_code: cell_to_string(row.get(indexes.credit_code_fill)),
        };

        if !record.name.is_empty() {
            result.push(record);
        }
    }

    Ok(result)
}

fn read_system_data(
    file_path: &Path,
    start_row: u32,
    indexes: &ColumnIndexes,
) -> Result<Vec<SystemRecord>, CompareError> {
    let rows = read_first_sheet(file_path)?;
    let start_index = start_row.saturating_sub(1) as usize;
    let mut result = Vec::new();

    for row in rows.iter().skip(start_index) {
        let record = SystemRecord {
            code: cell_to_string(row.get(indexes.system_code_col)),
            name: cell_to_string(row.get(indexes.business_name_system)),
            parent_code: cell_to_string(row.get(indexes.parent_code_system)),
            legal_entity: cell_to_string(row.get(indexes.legal_entity_system)),
            org_type: cell_to_string(row.get(indexes.form_system)),
            credit_code: cell_to_string(row.get(indexes.credit_code_system)),
        };

        if !record.name.is_empty() {
            result.push(record);
        }
    }

    Ok(result)
}

fn read_first_sheet(file_path: &Path) -> Result<Vec<Vec<Data>>, CompareError> {
    let mut workbook = open_workbook_auto(file_path)
        .map_err(|error| CompareError::ExcelRead(error.to_string()))?;

    let range = workbook
        .worksheet_range_at(0)
        .ok_or_else(|| CompareError::ExcelRead("未找到工作表".to_string()))?
        .map_err(|error| CompareError::ExcelRead(error.to_string()))?;

    Ok(range.rows().map(|row| row.to_vec()).collect())
}

fn build_comparison_row(
    system_record: Option<&SystemRecord>,
    fill_record: Option<&FillRecord>,
    code_to_name: &HashMap<String, String>,
) -> ComparisonRow {
    let system_name = system_record
        .map(|record| record.name.as_str())
        .unwrap_or("");
    let system_code = system_record
        .map(|record| record.code.as_str())
        .unwrap_or("");

    let fill_name = fill_record.map(|record| record.name.as_str()).unwrap_or("");
    let fill_form = fill_record.map(|record| record.form.as_str()).unwrap_or("");
    let fill_parent_name = fill_record
        .map(|record| record.parent_name.as_str())
        .unwrap_or("");
    let fill_legal_entity = fill_record
        .map(|record| record.legal_entity.as_str())
        .unwrap_or("");
    let fill_credit_code = fill_record
        .map(|record| record.credit_code.as_str())
        .unwrap_or("");

    let fill_name_norm = normalize_name(fill_name);
    let system_name_norm = normalize_name(system_name);
    let name_match = if fill_record.is_none() {
        "缺失（仅系统）"
    } else if fill_name_norm == system_name_norm {
        "一致"
    } else {
        "不一致"
    };

    let system_parent_code = system_record
        .map(|record| record.parent_code.as_str())
        .unwrap_or("");
    let system_resolved_parent_name = resolve_parent_name(system_parent_code, code_to_name);
    let parent_name_match = name_field_match(
        fill_record.is_some(),
        fill_parent_name,
        &system_resolved_parent_name,
    );

    let system_legal_entity = system_record
        .map(|record| record.legal_entity.as_str())
        .unwrap_or("");
    let legal_entity_match = name_field_match(
        fill_record.is_some(),
        fill_legal_entity,
        system_legal_entity,
    );

    let system_org_type = system_record
        .map(|record| record.org_type.as_str())
        .unwrap_or("");
    let form_match = field_match(fill_record.is_some(), fill_form, system_org_type);

    let system_credit_code = system_record
        .map(|record| record.credit_code.as_str())
        .unwrap_or("");
    let credit_code_match =
        field_match(fill_record.is_some(), fill_credit_code, system_credit_code);

    let overall_match = if fill_record.is_none() || system_record.is_none() {
        "填报/系统无法匹配"
    } else {
        let has_discrepancy = [
            &parent_name_match,
            &legal_entity_match,
            &form_match,
            &credit_code_match,
        ]
        .iter()
        .any(|value| !matches!(value.as_str(), "一致" | "一致（均为空）"));

        if has_discrepancy {
            "不一致"
        } else {
            "一致"
        }
    };

    ComparisonRow {
        system_code: system_code.to_string(),
        fill_name: fill_name.to_string(),
        system_name: system_name.to_string(),
        name_match: name_match.to_string(),
        fill_parent_name: fill_parent_name.to_string(),
        system_parent_name: system_resolved_parent_name,
        system_parent_code: system_parent_code.to_string(),
        parent_name_match,
        fill_legal_entity: fill_legal_entity.to_string(),
        system_legal_entity: system_legal_entity.to_string(),
        legal_entity_match,
        fill_form: fill_form.to_string(),
        system_org_type: system_org_type.to_string(),
        form_match,
        fill_credit_code: fill_credit_code.to_string(),
        system_credit_code: system_credit_code.to_string(),
        credit_code_match,
        overall_match: overall_match.to_string(),
    }
}

fn field_match(has_fill_record: bool, fill_value: &str, system_value: &str) -> String {
    if !has_fill_record {
        return "缺失（仅系统）".to_string();
    }

    let fill_norm = normalize(fill_value);
    let system_norm = normalize(system_value);

    if fill_norm.is_empty() && system_norm.is_empty() {
        "一致（均为空）".to_string()
    } else if fill_norm == system_norm {
        "一致".to_string()
    } else {
        "不一致".to_string()
    }
}

fn name_field_match(has_fill_record: bool, fill_value: &str, system_value: &str) -> String {
    if !has_fill_record {
        return "缺失（仅系统）".to_string();
    }

    let fill_norm = normalize_name(fill_value);
    let system_norm = normalize_name(system_value);

    if fill_norm.is_empty() && system_norm.is_empty() {
        "一致（均为空）".to_string()
    } else if fill_norm == system_norm {
        "一致".to_string()
    } else {
        "不一致".to_string()
    }
}

fn resolve_parent_name(parent_code: &str, code_to_name: &HashMap<String, String>) -> String {
    if parent_code.is_empty() {
        return String::new();
    }

    code_to_name
        .get(parent_code)
        .cloned()
        .unwrap_or_else(|| format!("[未找到编码: {}]", parent_code))
}

fn normalize(text: &str) -> String {
    text.replace('（', "(")
        .replace('）', ")")
        .replace('，', ",")
        .replace('：', ":")
        .replace('；', ";")
        .trim()
        .to_string()
}

fn normalize_name(text: &str) -> String {
    let normalized = normalize(text);
    let chars: Vec<char> = normalized.chars().collect();
    let mut result = String::with_capacity(normalized.len());

    for (index, char) in chars.iter().enumerate() {
        if char.is_whitespace() && is_bracket_adjacent_whitespace(&chars, index, &result) {
            continue;
        }

        result.push(*char);
    }

    result
}

fn is_bracket_adjacent_whitespace(chars: &[char], index: usize, current_result: &str) -> bool {
    let previous = current_result
        .chars()
        .rev()
        .find(|char| !char.is_whitespace());
    let next = chars[index + 1..]
        .iter()
        .copied()
        .find(|char| !char.is_whitespace());

    matches!(previous, Some('(')) || matches!(next, Some('(') | Some(')'))
}

fn cell_to_string(value: Option<&Data>) -> String {
    let Some(value) = value else {
        return String::new();
    };

    let text = match value {
        Data::Empty => String::new(),
        Data::String(value) => value.clone(),
        Data::Float(value) => {
            if value.fract() == 0.0 {
                format!("{value:.0}")
            } else {
                value.to_string()
            }
        }
        Data::Int(value) => value.to_string(),
        Data::Bool(value) => value.to_string(),
        Data::Error(value) => format!("{value:?}"),
        Data::DateTime(value) => value.to_string(),
        Data::DateTimeIso(value) => value.clone(),
        Data::DurationIso(value) => value.clone(),
    };

    text.trim().to_string()
}

fn column_letter_to_zero_based(letter: &str) -> Result<usize, CompareError> {
    let normalized = letter.trim().to_ascii_uppercase();

    if normalized.is_empty() || !normalized.chars().all(|char| char.is_ascii_uppercase()) {
        return Err(CompareError::InvalidColumn(letter.to_string()));
    }

    let mut result = 0usize;
    for char in normalized.chars() {
        result = result * 26 + (char as usize - 'A' as usize + 1);
    }

    Ok(result - 1)
}

impl TryFrom<&ColumnMapping> for ColumnIndexes {
    type Error = CompareError;

    fn try_from(value: &ColumnMapping) -> Result<Self, Self::Error> {
        Ok(Self {
            business_name_fill: column_letter_to_zero_based(&value.business_name_fill)?,
            business_name_system: column_letter_to_zero_based(&value.business_name_system)?,
            parent_name_fill: column_letter_to_zero_based(&value.parent_name_fill)?,
            parent_code_system: column_letter_to_zero_based(&value.parent_code_system)?,
            legal_entity_fill: column_letter_to_zero_based(&value.legal_entity_fill)?,
            legal_entity_system: column_letter_to_zero_based(&value.legal_entity_system)?,
            form_fill: column_letter_to_zero_based(&value.form_fill)?,
            form_system: column_letter_to_zero_based(&value.form_system)?,
            credit_code_fill: column_letter_to_zero_based(&value.credit_code_fill)?,
            credit_code_system: column_letter_to_zero_based(&value.credit_code_system)?,
            system_code_col: column_letter_to_zero_based(&value.system_code_col)?,
        })
    }
}

fn write_output_xlsx(
    comparison_results: &[ComparisonRow],
    output_path: &Path,
) -> Result<(), CompareError> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("比对结果")?;

    let header_format = Format::new()
        .set_font_name("微软雅黑")
        .set_bold()
        .set_font_size(11)
        .set_font_color(Color::White)
        .set_background_color(Color::RGB(0x2F5496))
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter)
        .set_text_wrap()
        .set_border(FormatBorder::Thin);

    let normal_format = Format::new()
        .set_font_name("微软雅黑")
        .set_font_size(10)
        .set_align(FormatAlign::VerticalCenter)
        .set_text_wrap()
        .set_border(FormatBorder::Thin);

    let center_format = Format::new()
        .set_font_name("微软雅黑")
        .set_font_size(10)
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter)
        .set_text_wrap()
        .set_border(FormatBorder::Thin);

    let match_format = normal_format
        .clone()
        .set_background_color(Color::RGB(0xD6E4F0));
    let mismatch_format = normal_format
        .clone()
        .set_background_color(Color::RGB(0xFFF2CC));
    let unmatchable_format = normal_format
        .clone()
        .set_background_color(Color::RGB(0xFFD966));
    let match_center_format = center_format
        .clone()
        .set_background_color(Color::RGB(0xD6E4F0));
    let mismatch_center_format = center_format
        .clone()
        .set_background_color(Color::RGB(0xFFF2CC));
    let unmatchable_center_format = center_format
        .clone()
        .set_background_color(Color::RGB(0xFFD966));

    let headers = [
        "序号",
        "总体一致",
        "系统编码",
        "业务单元名称（填报）",
        "业务单元名称（系统）",
        "名称匹配",
        "上级业务单元名称（填报）",
        "上级业务单元名称（系统推算）",
        "上级业务单元编码（系统）",
        "上级业务单元名称匹配",
        "所属法人/分支机构名称（填报）",
        "所属法人/分支机构名称（系统）",
        "法人名称匹配",
        "业务单元形态（填报）",
        "业务单元形态（系统）",
        "形态匹配",
        "统一社会信用代码（填报）",
        "统一社会信用代码（系统）",
        "信用代码匹配",
    ];

    for (col_index, header) in headers.iter().enumerate() {
        worksheet.write_string_with_format(0, col_index as u16, *header, &header_format)?;
    }

    let center_cols: HashSet<usize> = [0, 1, 5, 9, 12, 15, 18].into_iter().collect();

    for (row_index, comparison) in comparison_results.iter().enumerate() {
        let row = (row_index + 1) as u32;
        let values = comparison.to_values(row_index + 1);

        for (col_index, value) in values.iter().enumerate() {
            let is_center = center_cols.contains(&col_index);
            let format = match (comparison.overall_match.as_str(), is_center) {
                ("一致", true) => &match_center_format,
                ("一致", false) => &match_format,
                ("不一致", true) => &mismatch_center_format,
                ("不一致", false) => &mismatch_format,
                ("填报/系统无法匹配", true) => &unmatchable_center_format,
                ("填报/系统无法匹配", false) => &unmatchable_format,
                (_, true) => &center_format,
                (_, false) => &normal_format,
            };

            worksheet.write_string_with_format(row, col_index as u16, value, format)?;
        }
    }

    let widths = [
        6.0, 14.0, 14.0, 28.0, 28.0, 10.0, 24.0, 24.0, 16.0, 14.0, 28.0, 28.0, 12.0, 14.0, 14.0,
        10.0, 36.0, 12.0, 12.0,
    ];

    for (col_index, width) in widths.iter().enumerate() {
        worksheet.set_column_width(col_index as u16, *width)?;
    }

    worksheet.set_freeze_panes(1, 0)?;
    if !comparison_results.is_empty() {
        worksheet.autofilter(
            0,
            0,
            comparison_results.len() as u32,
            headers.len() as u16 - 1,
        )?;
    }

    workbook.save(output_path)?;
    Ok(())
}

impl ComparisonRow {
    fn to_values(&self, sequence: usize) -> Vec<String> {
        vec![
            sequence.to_string(),
            self.overall_match.clone(),
            self.system_code.clone(),
            self.fill_name.clone(),
            self.system_name.clone(),
            self.name_match.clone(),
            self.fill_parent_name.clone(),
            self.system_parent_name.clone(),
            self.system_parent_code.clone(),
            self.parent_name_match.clone(),
            self.fill_legal_entity.clone(),
            self.system_legal_entity.clone(),
            self.legal_entity_match.clone(),
            self.fill_form.clone(),
            self.system_org_type.clone(),
            self.form_match.clone(),
            self.fill_credit_code.clone(),
            self.system_credit_code.clone(),
            self.credit_code_match.clone(),
        ]
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn converts_column_letters_to_zero_based_indexes() {
        assert_eq!(column_letter_to_zero_based("A").unwrap(), 0);
        assert_eq!(column_letter_to_zero_based("C").unwrap(), 2);
        assert_eq!(column_letter_to_zero_based("AC").unwrap(), 28);
    }

    #[test]
    fn normalizes_full_width_punctuation() {
        assert_eq!(normalize(" A（甲），B：C； "), "A(甲),B:C;");
    }

    #[test]
    fn normalizes_name_parentheses_and_adjacent_spaces() {
        assert_eq!(
            normalize_name("国药控股孝感有限公司（ 本部）"),
            normalize_name("国药控股孝感有限公司(本部)")
        );
        assert_eq!(
            name_field_match(
                true,
                "国药控股湖北有限公司 （ 合并）",
                "国药控股湖北有限公司(合并)"
            ),
            "一致"
        );
    }

    #[test]
    fn resolves_parent_name_from_system_code_map() {
        let map = HashMap::from([("001".to_string(), "总部".to_string())]);

        assert_eq!(resolve_parent_name("001", &map), "总部");
        assert_eq!(resolve_parent_name("404", &map), "[未找到编码: 404]");
        assert_eq!(resolve_parent_name("", &map), "");
    }

    #[test]
    fn marks_overall_mismatch_when_any_direct_field_differs() {
        let code_to_name = HashMap::from([("P001".to_string(), "上级".to_string())]);
        let system = SystemRecord {
            code: "S001".to_string(),
            name: "业务（A）".to_string(),
            parent_code: "P001".to_string(),
            legal_entity: "法人".to_string(),
            org_type: "公司".to_string(),
            credit_code: "123".to_string(),
        };
        let fill = FillRecord {
            row: 6,
            name: "业务(A)".to_string(),
            form: "分公司".to_string(),
            parent_name: "上级".to_string(),
            legal_entity: "法人".to_string(),
            credit_code: "123".to_string(),
        };

        let row = build_comparison_row(Some(&system), Some(&fill), &code_to_name);

        assert_eq!(row.name_match, "一致");
        assert_eq!(row.form_match, "不一致");
        assert_eq!(row.overall_match, "不一致");
    }
}
