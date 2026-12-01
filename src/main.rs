use chrono::{Datelike, NaiveDate};
use clap::Parser;
use csv::Reader;
use itertools::Itertools;
use rust_xlsxwriter::{Format, FormatAlign, Workbook};
use serde::de::Error as _;
use serde::{Deserialize, Deserializer};
use std::error::Error;
use std::path::{Path, PathBuf};
use std::process::ExitCode;

const MINUTES_PER_HOUR: u32 = 60;

const MONTHS: [&str; 12] = [
    "Janeiro",
    "Fevereiro",
    "Março",
    "Abril",
    "Maio",
    "Junho",
    "Julho",
    "Agosto",
    "Setembro",
    "Outubro",
    "Novembro",
    "Dezembro",
];

const REQUIRED_COLUMNS: [&str; 5] = [
    "Project Name",
    "Ticket No",
    "Summary",
    "Log Date & Time",
    "Hr. Spent",
];

#[derive(Parser)]
struct Cli {
    path: PathBuf,
}

#[derive(Deserialize)]
struct Worklog {
    #[serde(rename = "Project Name")]
    project: String,
    #[serde(rename = "Ticket No")]
    ticket: String,
    #[serde(rename = "Summary")]
    summary: String,
    #[serde(rename = "Log Date & Time", deserialize_with = "deserialize_date")]
    date: NaiveDate,
    #[serde(rename = "Hr. Spent", deserialize_with = "deserialize_minutes")]
    minutes: u32,
}

fn deserialize_date<'de, D: Deserializer<'de>>(deserializer: D) -> Result<NaiveDate, D::Error> {
    let value = String::deserialize(deserializer)?;
    let date = value.split(' ').next().unwrap_or_default();
    NaiveDate::parse_from_str(date, "%d-%b-%Y").map_err(|_| {
        D::Error::custom(format!(
            "data inválida {value:?} na coluna \"Log Date & Time\" (esperado algo como \"28-Aug-2026\")"
        ))
    })
}

fn deserialize_minutes<'de, D: Deserializer<'de>>(deserializer: D) -> Result<u32, D::Error> {
    let value = String::deserialize(deserializer)?;
    value
        .parse::<f64>()
        .ok()
        .filter(|hours| hours.is_finite() && *hours >= 0.0)
        .map(|hours| (hours * f64::from(MINUTES_PER_HOUR)).round() as u32)
        .ok_or_else(|| {
            D::Error::custom(format!(
                "horas inválidas {value:?} na coluna \"Hr. Spent\" (esperado algo como \"1.25\")"
            ))
        })
}

impl Worklog {
    fn task(&self) -> String {
        format!("{}: [{}] {}", self.project, self.ticket, self.summary)
    }
}

struct Day {
    date: NaiveDate,
    tasks: String,
    minutes: u32,
}

fn format_minutes(minutes: u32) -> String {
    format!(
        "{:02}:{:02}",
        minutes / MINUTES_PER_HOUR,
        minutes % MINUTES_PER_HOUR
    )
}

fn describe_csv_error(error: csv::Error) -> String {
    // Header is row 1, so data record N sits on row N + 1.
    let row = error.position().map(|position| position.record() + 1);
    let reason = match error.kind() {
        csv::ErrorKind::Deserialize { err, .. } => match err.kind() {
            csv::DeserializeErrorKind::Message(message) => message.clone(),
            kind => kind.to_string(),
        },
        csv::ErrorKind::UnequalLengths {
            expected_len, len, ..
        } => format!("tem {len} colunas, mas o cabeçalho tem {expected_len}"),
        csv::ErrorKind::Utf8 { .. } => "texto não está em UTF-8".to_string(),
        _ => error.to_string(),
    };
    match row {
        Some(row) => format!("linha {row}: {reason}"),
        None => reason,
    }
}

fn read_worklogs(path: &Path) -> Result<Vec<Worklog>, Box<dyn Error>> {
    let file =
        std::fs::File::open(path).map_err(|e| format!("não consegui abrir o arquivo: {e}"))?;
    let mut reader = Reader::from_reader(file);

    let headers = reader.headers().map_err(describe_csv_error)?;
    let missing = REQUIRED_COLUMNS
        .iter()
        .filter(|column| !headers.iter().contains(*column))
        .map(|column| format!("{column:?}"))
        .join(", ");
    if !missing.is_empty() {
        return Err(format!(
            "não parece ser o export detalhado de worklogs do Jira.\n  \
             Colunas faltando: {missing}\n  \
             Exporte a visão detalhada (uma linha por worklog), não a grade por dia."
        )
        .into());
    }

    let worklogs = reader
        .into_deserialize()
        .collect::<Result<Vec<Worklog>, _>>()
        .map_err(describe_csv_error)?;
    if worklogs.is_empty() {
        return Err("o CSV só tem cabeçalho, nenhum worklog".into());
    }
    Ok(worklogs)
}

fn summarize_by_day(worklogs: Vec<Worklog>) -> Vec<Day> {
    worklogs
        .into_iter()
        .sorted_by_key(|log| log.date)
        .group_by(|log| log.date)
        .into_iter()
        .map(|(date, group)| {
            let logs = group.collect::<Vec<_>>();
            Day {
                date,
                tasks: logs
                    .iter()
                    .unique_by(|log| &log.ticket)
                    .map(Worklog::task)
                    .join("\n"),
                minutes: logs.iter().map(|log| log.minutes).sum(),
            }
        })
        .collect()
}

fn monthly_totals(days: &[Day]) -> Vec<(String, u32)> {
    days.iter()
        .group_by(|day| (day.date.year(), day.date.month0()))
        .into_iter()
        .map(|((year, month), group)| {
            (
                format!("Total {} {year}:", MONTHS[month as usize]),
                group.map(|day| day.minutes).sum(),
            )
        })
        .collect()
}

fn write_spreadsheet(days: &[Day], path: &Path) -> Result<(), Box<dyn Error>> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    let date_format = Format::new()
        .set_align(FormatAlign::Center)
        .set_num_format("dd/mm/yyyy");
    let task_summary_format = Format::new().set_align(FormatAlign::Left).set_text_wrap();
    let hours_format = Format::new()
        .set_align(FormatAlign::Right)
        .set_num_format("@");
    let total_label_format = Format::new().set_align(FormatAlign::Right).set_bold();
    let total_hours_format = hours_format.clone().set_bold();

    for (row, day) in (0..).zip(days) {
        worksheet.write_with_format(row, 0, &day.date, &date_format)?;
        worksheet.write_with_format(row, 1, &day.tasks, &task_summary_format)?;
        worksheet.write_string_with_format(row, 2, &format_minutes(day.minutes), &hours_format)?;
    }

    for (row, (label, minutes)) in (days.len() as u32..).zip(monthly_totals(days)) {
        worksheet.merge_range(row, 0, row, 1, &label, &total_label_format)?;
        worksheet.write_string_with_format(
            row,
            2,
            &format_minutes(minutes),
            &total_hours_format,
        )?;
    }

    worksheet.set_column_width(1, 100)?;
    worksheet.set_column_width(2, 12)?;
    workbook
        .save(path)
        .map_err(|e| format!("não consegui salvar {}: {e}", path.display()))?;
    Ok(())
}

fn run(path: &Path) -> Result<(), Box<dyn Error>> {
    let worklogs = read_worklogs(path).map_err(|e| format!("{}: {e}", path.display()))?;
    write_spreadsheet(
        &summarize_by_day(worklogs),
        &path.with_file_name("results.xlsx"),
    )
}

fn main() -> ExitCode {
    match run(&Cli::parse().path) {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("Erro: {error}");
            ExitCode::FAILURE
        }
    }
}
