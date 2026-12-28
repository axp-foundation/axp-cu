//! Edits real archives and checks that everything the edit does not name stays in the file.
//! Needs `python3` and a Unix shell, as the plugin itself does.
#![cfg(unix)]

use std::path::{Path, PathBuf};
use std::process::Command;

use axp_cu_core::{BoxFuture, CuError, CuPlugin, CuResult, ExecResult, ShellExecutor};
use axp_cu_plugin_office::OfficePlugin;
use serde_json::{Value, json};

struct Shell;

impl ShellExecutor for Shell {
    fn exec_shell(&self, command: &str) -> BoxFuture<'_, CuResult<ExecResult>> {
        let command = command.to_string();
        Box::pin(async move {
            let out = Command::new("sh")
                .args(["-c", &command])
                .output()
                .map_err(|e| CuError::Backend(e.to_string()))?;
            Ok(ExecResult {
                status: "ok".to_string(),
                returncode: out.status.code().unwrap_or(1),
                output: String::from_utf8_lossy(&out.stdout).into_owned(),
                error: String::from_utf8_lossy(&out.stderr).into_owned(),
            })
        })
    }
}

fn python(code: &str, args: &[&str]) -> String {
    let out = Command::new("python3")
        .args(["-c", code])
        .args(args)
        .output()
        .expect("run python3");
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );
    String::from_utf8(out.stdout).expect("utf-8")
}

fn archive(name: &str, parts: Value) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("axp_office_keep_{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("create dir");
    let path = dir.join(name);
    python(
        "import json,sys,zipfile\nwith zipfile.ZipFile(sys.argv[1],'w') as z:\n for k,v in json.loads(sys.argv[2]).items(): z.writestr(k,v)",
        &[path.to_str().expect("utf-8"), &parts.to_string()],
    );
    path
}

fn part(path: &Path, name: &str) -> String {
    python(
        "import sys,zipfile\nz=zipfile.ZipFile(sys.argv[1])\nprint(z.read(sys.argv[2]).decode() if sys.argv[2] in z.namelist() else '')",
        &[path.to_str().expect("utf-8"), name],
    )
}

async fn call(tool: &str, path: &Path, edits: Value) -> CuResult<Value> {
    OfficePlugin::new()
        .invoke(
            tool,
            json!({ "path": path.to_str(), "edits": edits, "reopen": false }),
            &Shell,
        )
        .await
}

#[tokio::test]
async fn word_edits_keep_pictures_links_and_notes() {
    let path = archive(
        "a.docx",
        json!({ "word/document.xml": r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hel</w:t></w:r><w:r><w:t>lo you</w:t><w:drawing/></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:hyperlink><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p><w:p><w:r><w:t>old</w:t></w:r><w:r><w:drawing/></w:r></w:p><w:sectPr/></w:body></w:document>"# }),
    );
    let edits = json!([
        { "op": "replace_text", "find": "Hello", "replace": "Bye\tto" },
        { "op": "set_paragraph", "paragraph_index": 1, "text": "new" }
    ]);
    call("office_edit_doc", &path, edits).await.expect("edit");
    let xml = part(&path, "word/document.xml");
    for kept in [
        r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#,
        "<w:footnoteReference",
        "<w:hyperlink><w:r><w:t>link</w:t></w:r></w:hyperlink>",
        "<w:t>Bye</w:t><w:tab /><w:t>to</w:t>",
        "<w:t>new</w:t>",
    ] {
        assert!(xml.contains(kept), "missing {kept} in {xml}");
    }
    assert_eq!(xml.matches("<w:drawing").count(), 2, "{xml}");

    let before = part(&path, "word/document.xml");
    let control = json!([{ "op": "replace_text", "find": "new", "replace": "a\u{1}" }]);
    assert!(matches!(
        call("office_edit_doc", &path, control).await,
        Err(CuError::InvalidInput(_))
    ));
    assert_eq!(part(&path, "word/document.xml"), before);
}

#[tokio::test]
async fn excel_edits_keep_shared_formulas_and_the_file_mode() {
    use std::os::unix::fs::PermissionsExt as _;

    let path = archive(
        "b.xlsx",
        json!({
            "[Content_Types].xml": r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/calcChain.xml" ContentType="c"/></Types>"#,
            "xl/workbook.xml": r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            "xl/_rels/workbook.xml.rels": r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="calcChain.xml"/></Relationships>"#,
            "xl/calcChain.xml": "<calcChain/>",
            "xl/worksheets/sheet1.xml": r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1</f></c></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row></sheetData></worksheet>"#
        }),
    );
    std::fs::set_permissions(&path, std::fs::Permissions::from_mode(0o664)).expect("chmod");
    let first = json!({ "A1": "x" });
    assert!(call("office_edit_cells", &path, first).await.is_err());
    assert!(part(&path, "xl/worksheets/sheet1.xml").contains(">B1</f>"));

    let both = json!({ "A1": "x", "A2": 2 });
    call("office_edit_cells", &path, both).await.expect("edit");
    assert_eq!(part(&path, "xl/calcChain.xml").trim(), "");
    assert!(!part(&path, "[Content_Types].xml").contains("calcChain"));
    assert!(!part(&path, "xl/_rels/workbook.xml.rels").contains("calcChain"));
    let mode = std::fs::metadata(&path)
        .expect("metadata")
        .permissions()
        .mode();
    assert_eq!(mode & 0o777, 0o664);
}

#[tokio::test]
async fn slides_are_numbered_as_shown() {
    let slide = |text: &str| {
        format!(
            r#"<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
        )
    };
    let path = archive(
        "c.pptx",
        json!({
            "ppt/presentation.xml": r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId r:id="r2"/><p:sldId r:id="r1"/></p:sldIdLst></p:presentation>"#,
            "ppt/_rels/presentation.xml.rels": r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Target="slides/slide1.xml"/><Relationship Id="r2" Target="slides/slide2.xml"/></Relationships>"#,
            "ppt/slides/slide1.xml": slide("shown second"),
            "ppt/slides/slide2.xml": slide("shown first"),
        }),
    );
    let edits = json!([{ "slide": 1, "shape_index": 0, "text": "changed" }]);
    call("office_edit_slides", &path, edits)
        .await
        .expect("edit");
    assert!(part(&path, "ppt/slides/slide2.xml").contains("changed"));
    assert!(part(&path, "ppt/slides/slide1.xml").contains("shown second"));
}
