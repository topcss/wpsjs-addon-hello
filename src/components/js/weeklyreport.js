// 周报格式定制化处理
function weeklyFormat() {
    var doc = window.Application.ActiveDocument;
    var count = doc.Paragraphs.Count;

    // --- 0. 全局初始化：全选并设置 Times New Roman ---
    // 注意：Word/WPS 中西文字体是分开设置的，这里先设西文
    var rangeAll = doc.Range();
    rangeAll.Font.NameFarEast = "方正仿宋_GBK"; // 默认中文字体预设
    rangeAll.Font.Name = "Times New Roman";

    // --- 1. 处理第一行：周报标题 ---
    if (count >= 1) {
        var firstPara = doc.Paragraphs.Item(1).Range;
        firstPara.Font.NameFarEast = "方正小标宋_GBK";
        firstPara.Font.Size = 22; // 二号
        firstPara.ParagraphFormat.Alignment = 1; // 居中
        firstPara.ParagraphFormat.FirstLineIndent = 0; // 取消首行缩进
    }

    // --- 2. 处理第二行：日期 ---
    if (count >= 2) {
        var secondPara = doc.Paragraphs.Item(2).Range;
        secondPara.Font.Size = 14; // 四号
        secondPara.ParagraphFormat.Alignment = 1; // 居中
        secondPara.ParagraphFormat.FirstLineIndent = 0;
    }

    // --- 3. 插入一个空行（在日期后） ---
    if (count >= 2) {
        var needInsert = true;
        // 如果文档原本就有 3 行或以上，检查第 3 行内容
        if (doc.Paragraphs.Count >= 3) {
            var thirdParaText = doc.Paragraphs.Item(3).Range.Text.trim();
            // 如果第 3 行 trim 之后是空的，说明已经是空行了
            if (thirdParaText === "") {
                needInsert = false;
            }
        }

        if (needInsert) {
            var secondParaEnd = doc.Paragraphs.Item(2).Range.End;
            doc.Range(secondParaEnd, secondParaEnd).InsertAfter("\n");
        }

        // 统一设置第 3 行（空行）的格式，确保高度一致
        var emptyPara = doc.Paragraphs.Item(3).Range;
        emptyPara.Font.NameFarEast = "方正仿宋_GBK";
        emptyPara.Font.Size = 10.5; // 五号
        emptyPara.ParagraphFormat.Alignment = 0; // 左对齐
        emptyPara.ParagraphFormat.FirstLineIndent = 0; // 空行通常不缩进
    }

    // --- 4 & 5. 遍历段落处理一级和二级标题 ---
    // 重新计算总行数（因为插入了空行）
    var newCount = doc.Paragraphs.Count;

    for (var i = 4; i <= newCount; i++) {
        var para = doc.Paragraphs.Item(i);
        var text = para.Range.Text.trim();

        // 4. 一级标题判定：以中文数字加顿号开头，如"一、"
        // 正则：^[一二三四五六七八九十]+、
        if (/^[一二三四五六七八九十]+、/.test(text)) {
            para.Range.Font.NameFarEast = "方正黑体_GBK";
            para.Range.Font.Bold = false;
            continue; // 处理完一级跳过后续逻辑
        }

        // 5. 二级标题判定：以括号和中文数字开头，如"（一）"
        // 逻辑：只处理到句号，后续内容保持原样
        if (/^（[一二三四五六七八九十]+）/.test(text)) {
            var fullRange = para.Range;
            var paraText = fullRange.Text;

            // 找到第一个句号的位置
            var periodPos = paraText.indexOf("。");

            if (periodPos !== -1) {
                // 创建一个只包含"（一）...。"的 Range
                var start = fullRange.Start;
                var end = start + periodPos + 1;
                var titlePart = doc.Range(start, end);

                titlePart.Font.NameFarEast = "方正楷体_GBK";
            } else {
                // 如果没找到句号，说明整行都是标题
                fullRange.Font.NameFarEast = "方正楷体_GBK";
            }
        }
    }

    console.log("周报格式处理完成！");
}


function adjustAllTables() {
    var doc = window.Application.ActiveDocument;
    var tables = doc.Tables;

    // 检查是否有表格
    if (tables.Count === 0) {
        console.log("文档中没有表格");
        return;
    }

    // 遍历所有表格
    for (var i = 1; i <= tables.Count; i++) {
        var table = tables.Item(i);

        // 统一设置表格边框样式
        table.Borders.InsideLineStyle = 1; // wdLineStyleSingle	1	单实线 https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wps/enum/WdLineStyle
        table.Borders.OutsideLineStyle = 1;

        // 第一步：根据内容调整表格
        table.AutoFitBehavior(1);

        // 第二步：根据窗口调整表格
        table.AutoFitBehavior(2);

        // 第三步：设置表头样式（仅第一行）
        if (table.Rows.Count >= 1) {
            var headerRow = table.Rows.First;
            headerRow.Range.Font.Bold = true; // 加粗
            headerRow.Range.ParagraphFormat.Alignment = 1; // 水平居中
            headerRow.Cells.VerticalAlignment = 1; // 垂直居中 
        }

        // 第四步：设置第一列所有单元格居中
        for (var r = 1; r <= table.Rows.Count; r++) {
            var firstColumnCell = table.Cell(r, 1);
            // 水平居中
            firstColumnCell.Range.ParagraphFormat.Alignment = 1;
            // 垂直居中
            firstColumnCell.VerticalAlignment = 1;
        }

        // 第五步：设置所有单元格单倍行距
        for (var row = 1; row <= table.Rows.Count; row++) {
            for (var col = 1; col <= table.Columns.Count; col++) {
                var cell = table.Cell(row, col);
                var paragraphs = cell.Range.Paragraphs;
                for (var p = 1; p <= paragraphs.Count; p++) {
                    paragraphs.Item(p).LineSpacingRule = 0;
                }
            }
        }
    }
    // 显示操作结果
    alert("已调整 " + tables.Count + " 个表格（先按内容再按窗口调整）");
}

 
function AdjustHeadingLevels() {
    var levelChange = 0; // 比如1，-2标识我的内容进行+1或者-2级。
    var doc = window.Application.ActiveDocument;
    var foundTemplateEnd = false;
    
    // 首先记录每个大纲级别的格式（从模板部分）
    var levelFormats = {};
    
    // 遍历所有段落记录格式模板
    for (var i = 1; i <= doc.Content.Paragraphs.Count; i++) {
        var paragraph = doc.Content.Paragraphs.Item(i);
        
        // 检查是否到达【模版结束】标记
        if (paragraph.Range.Text.trim() === "【模版结束】") {
            foundTemplateEnd = true;
            break;
        }
        
        // 只处理模板部分的内容
        if (!foundTemplateEnd) {
            var currentLevel = paragraph.Range.ParagraphFormat.OutlineLevel;
            // 记录每个级别的格式（只记录第一次出现的）
            if (!levelFormats[currentLevel]) {
                levelFormats[currentLevel] = {
                    paraFormat: paragraph.Range.ParagraphFormat,
                    font: paragraph.Range.Font
                };
            }
        }
    }
    
    // 重置标志
    foundTemplateEnd = false;
    
    // 遍历所有段落调整级别
    for (var i = 1; i <= doc.Content.Paragraphs.Count; i++) {
        var paragraph = doc.Content.Paragraphs.Item(i);
        
        // 检查是否到达【模版结束】标记
        if (paragraph.Range.Text.trim() === "【模版结束】") {
            foundTemplateEnd = true;
            continue;
        }
        
        // 只处理模板结束后的内容
        if (foundTemplateEnd) {
            var currentLevel = paragraph.Range.ParagraphFormat.OutlineLevel;
            
            // 跳过正文文本（OutlineLevel = 10）
            if (currentLevel < 10) {
                var newLevel = currentLevel + levelChange;
                
                // 确保级别在有效范围内（1-9）
                if (newLevel < 1) {
                    newLevel = 1;
                } else if (newLevel > 9) {
                    newLevel = 9;
                }
                
                // 删除原标题中的数字和空格（如"2. 标题名称" -> "标题名称"）
                var text = paragraph.Range.Text;
                var cleanedText = text.replace(/^\s*\d+(?:\.\d+)*[\s\.]+\s*/, '') ; // 删除开头的数字、点和空格
                
                // 如果文本有变化，则更新段落文本
                if (cleanedText !== text) {
                    paragraph.Range.Text = cleanedText;
                }
                
                // 应用新的级别
                paragraph.Range.ParagraphFormat.OutlineLevel = newLevel;
                
                // 应用对应级别的格式
                if (levelFormats[newLevel]) {
                    paragraph.Range.ParagraphFormat = levelFormats[newLevel].paraFormat;
                    paragraph.Range.Font = levelFormats[newLevel].font;
                }
            }
        }
    }
    
    alert("标题级别调整完成，共调整 " + Math.abs(levelChange) + " 级");
}


function removeNumberPrefixFromHeadings() {
    var doc = window.Application.ActiveDocument;
    
    // 遍历所有段落
    for (var i = 1; i <= doc.Content.Paragraphs.Count; i++) {
        var paragraph = doc.Content.Paragraphs.Item(i);
        var currentLevel = paragraph.Range.ParagraphFormat.OutlineLevel;
        
        // 只处理标题（OutlineLevel < 10）
        if (currentLevel < 10) {
            var originalRange = paragraph.Range;
            var text = originalRange.Text;
            
            // 查找需要删除的编号部分
            var match = text.match(/^\s*\d+(?:\.\d+)*[\s\.]*\s*/);
            
            if (match && match[0].length > 0) {
                var prefixLength = match[0].length;
                
                // 创建一个只包含编号部分的Range
                var prefixRange = doc.Range(originalRange.Start, originalRange.Start + prefixLength);
                
                // 删除编号部分，保留其余内容
                prefixRange.Delete();
                
                console.log("删除了段落 " + i + " 的编号: " + match[0]);
            }
        }
    }
    
    console.log("标题开头数字前缀清理完成，标题层级已保持！");
}

export default {
    // 周报格式定制化处理
    weeklyFormat,
    adjustAllTables,
    AdjustHeadingLevels,
    removeNumberPrefixFromHeadings,
}
