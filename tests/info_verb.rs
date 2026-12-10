//! The `info` verb at the answer seam: what it answers from an opened
//! package or VBA project, rendered as `render` renders it, without a
//! process. What `VbaProject::info` finds is `tests/info.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project, Reference};
use vbasplice::{JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

fn info(bytes: &[u8], paths: bool, mode: OutputMode) -> Rendered {
    render(answer::info(open(bytes).unwrap(), paths), mode)
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

/// A project with one registered reference and one VBA project reference,
/// so that both kinds of path are there to hide.
fn project() -> Project {
    Project::new()
        .name("Ledger")
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
        .references(vec![
            Reference::vba(),
            Reference::project(
                "Shared",
                r"*\CC:\Fixture\Projects\Shared.xlam",
                r"*\CShared.xlam",
                26,
                2,
            ),
        ])
        .srp_streams(&[40])
}

#[test]
fn info_under_json_gives_every_field_and_hides_reference_paths() {
    let rendered = info(
        &Package::new(project().build()).signed().build(),
        false,
        JSON,
    );

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "vba_project": {
                "name": "Ledger",
                "code_page": 1252,
                "assumed_code_page": null,
                "module_count": 2,
                "vba_project_version": 0x00B2,
                "srp_stream_count": 1,
                "p_code": true,
                "locked": false,
                "password": false,
                "signatures": {"original": true, "agile": false, "v3": false},
                "references": [
                    {"name": "VBA", "guid": "{000204EF-0000-0000-C000-000000000046}",
                     "version": "4.2", "path": null},
                    {"name": "Shared", "guid": null, "version": "1a.2", "path": null},
                ]
            }
        })
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn info_with_paths_gives_each_references_path() {
    let rendered = info(&project().build(), true, JSON);
    let references = &json(&rendered)["vba_project"]["references"];

    assert_eq!(references[0]["path"], r"C:\Fixture\Library\vba.dll");
    assert_eq!(references[1]["path"], r"C:\Fixture\Projects\Shared.xlam");
}

#[test]
fn a_vba_project_given_on_its_own_has_null_signatures() {
    let rendered = info(&project().build(), false, JSON);

    assert_eq!(
        json(&rendered)["vba_project"]["signatures"],
        serde_json::Value::Null
    );
}

#[test]
fn info_without_json_is_one_row_per_fact_and_one_per_reference() {
    let rendered = info(
        &Package::new(project().locked().build()).build(),
        false,
        TSV,
    );

    assert_eq!(
        text(&rendered),
        "name\tLedger\n\
         code page\t1252\n\
         modules\t2\n\
         _VBA_PROJECT version\t0x00B2\n\
         __SRP_* streams\t1\n\
         p-code\tyes\n\
         locked\tyes\n\
         password\tyes\n\
         signature\tno\n\
         agile signature\tno\n\
         V3 signature\tno\n\
         reference\tVBA {000204EF-0000-0000-C000-000000000046} 4.2\n\
         reference\tShared 1a.2\n"
    );
}

#[test]
fn reference_paths_appear_in_text_only_with_paths() {
    let bytes = project().build();

    for mode in [TSV, TABLE] {
        assert!(!text(&info(&bytes, false, mode)).contains("Fixture"));
        let shown = info(&bytes, true, mode);
        assert!(text(&shown).contains(
            r"VBA {000204EF-0000-0000-C000-000000000046} 4.2 C:\Fixture\Library\vba.dll"
        ));
        assert!(text(&shown).contains(r"Shared 1a.2 C:\Fixture\Projects\Shared.xlam"));
    }
}

#[test]
fn a_package_with_no_vba_project_answers_a_null_vba_project() {
    let bytes = Package::without_vba_project().build();

    assert_eq!(
        text(&info(&bytes, false, JSON)),
        "{\"ok\":true,\"schema_version\":1,\"vba_project\":null}\n"
    );
    let rendered = info(&bytes, false, TSV);
    assert_eq!(text(&rendered), "the package has no VBA project\n");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn info_reports_the_code_page_it_assumed_for_a_project_that_records_0() {
    let bytes = project().code_page(0).lcid(0x0419).build();

    let rendered = info(&bytes, false, JSON);

    assert_eq!(json(&rendered)["vba_project"]["code_page"], 0);
    assert_eq!(json(&rendered)["vba_project"]["assumed_code_page"], 1251);
    assert!(
        rendered.stderr.contains("reads it as 1251"),
        "{}",
        rendered.stderr
    );
    assert!(text(&info(&bytes, false, TSV)).contains("code page\t0, read as 1251\n"));
    assert_eq!(
        json(&info(&project().build(), false, JSON))["vba_project"]["assumed_code_page"],
        serde_json::Value::Null
    );
}
