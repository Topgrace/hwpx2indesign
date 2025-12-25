/**
 * HWPX to InDesign Converter
 * 
 * This script extracts HWPX (ZIP) and parses section XML to typeset in InDesign.
 */

#target indesign

function main() {
    var hwpxFile = File.openDialog("HWPX 파일을 선택하세요", "*.hwpx");
    if (!hwpxFile) return;

    // 1. Create temporary directory
    var tempFolder = new Folder(Folder.temp + "/hwpx_extract_" + (+new Date()));
    if (!tempFolder.exists) tempFolder.create();

    try {
        // 2. Extract HWPX using PowerShell (Windows only)
        // Copy HWPX to a temporary ZIP file to ensure Expand-Archive works correctly
        var zipFile = new File(tempFolder.fsName + "/temp_content.zip");
        hwpxFile.copy(zipFile);

        var zipPath = zipFile.fsName;
        var destPath = tempFolder.fsName;

        // PowerShell command to extract zip
        // Using -NoProfile and -WindowStyle Hidden for better reliability
        var psCommand = 'powershell.exe -NoProfile -NonInteractive -WindowStyle Hidden -Command "Expand-Archive -Path \'' + zipPath + '\' -DestinationPath \'' + destPath + '\' -Force"';

        // In VBS, we don't need to escape backslashes. We only need to escape double quotes by doubling them.
        var vbs = 'Set shell = CreateObject("WScript.Shell")\n' +
            'shell.Run "' + psCommand.replace(/"/g, '""') + '", 0, True';
        app.doScript(vbs, ScriptLanguage.VISUAL_BASIC);

        // 3. Locate Section XML (Try both Contents and contents)
        var sectionPath = tempFolder.fsName + "/Contents/section0.xml";
        var sectionFile = new File(sectionPath);

        if (!sectionFile.exists) {
            // Case-insensitive fallback
            sectionPath = tempFolder.fsName + "/contents/section0.xml";
            sectionFile = new File(sectionPath);
        }

        if (!sectionFile.exists) {
            // Diagnostic: List files in the temp folder to see what happened
            var files = tempFolder.getFiles();
            var fileList = [];
            for (var f = 0; f < files.length; f++) {
                fileList.push(files[f].name);
            }
            alert("섹션 파일을 찾을 수 없습니다.\n" +
                "기본 경로: Contents/section0.xml\n" +
                "추출된 폴더 내용: " + fileList.join(", ") + "\n\n" +
                "압축 해제가 실패했거나 파일 구조가 다를 수 있습니다.");
            return;
        }

        sectionFile.open("r");
        sectionFile.encoding = "UTF-8";
        var xmlString = sectionFile.read();
        sectionFile.close();

        // 4. Parse XML (E4X)
        // OWPML namespaces
        var hp = new Namespace("http://www.hancom.co.kr/hwpml/2011/paragraph");
        var hc = new Namespace("http://www.hancom.co.kr/hwpml/2011/core");

        var hwpxXml = new XML(xmlString);

        // 5. Typeset in InDesign
        var doc = app.documents.length > 0 ? app.activeDocument : app.documents.add();
        var textFrame = doc.pages[0].textFrames.add({
            geometricBounds: [20, 20, 277, 190]
        });
        var story = textFrame.parentStory;

        // Iterate paragraphs
        var paragraphs = hwpxXml.hp:: p;

        for (var i = 0; i < paragraphs.length(); i++) {
            var p = paragraphs[i];
            var runs = p.hp:: run;

            for (var j = 0; j < runs.length(); j++) {
                var run = runs[j];
                var texts = run.hp:: t;

                // Get Character Properties (Simplified)
                // In HWPX, charPr is a reference ID.
                // To get actual styles, we need to parse Contents/header.xml.
                // For V1, we'll look for inline bold/italic if available or just insert text.

                for (var k = 0; k < texts.length(); k++) {
                    var t = texts[k].toString();
                    if (t === "") continue;

                    var insertionPoint = story.insertionPoints[-1];
                    var newTextRange = insertionPoint.contents = t;

                    // placeholder: if we find certain attributes, apply styling
                    // var charPrId = run.@charPrID;
                }
            }
            story.insertionPoints[-1].contents = "\r";
        }

        alert("조판이 완료되었습니다.\n원본 파일: " + hwpxFile.name);

    } catch (e) {
        alert("오류 발생: " + e.message + " (Line: " + e.line + ")");
    } finally {
        // tempFolder.remove();
    }
}

main();
