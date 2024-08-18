package com.example.resume_converter.documents;

import com.google.common.collect.Maps;
import com.google.gson.JsonArray;
import com.google.gson.JsonObject;
import lombok.NonNull;
import org.apache.poi.xwpf.extractor.XWPFWordExtractor;
import org.apache.poi.xwpf.usermodel.*;
import org.slf4j.helpers.MessageFormatter;
import org.springframework.util.CollectionUtils;

import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.stream.Collectors;
import java.util.stream.Stream;


public class WordDocument {
    public DocumentEntry loadDoc(XWPFDocument document) {
        DocumentEntry result = new DocumentEntry();
        XWPFWordExtractor extractor = new XWPFWordExtractor(document);
        StringBuilder docText = new StringBuilder();

        // 获取文档中的所有元素（段落、表格等）
        List<IBodyElement> bodyElements = document.getBodyElements();

        for (IBodyElement element : bodyElements) {
            if (element.getElementType() == BodyElementType.PARAGRAPH) {
                // 处理段落
                XWPFParagraph paragraph = (XWPFParagraph) element;
                docText.append(paragraph.getText()).append("\n");
                if (DocumentEntry.isVariable(paragraph.getText())) {
                    result.addVar(paragraph.getText());
                }
            } else if (element.getElementType() == BodyElementType.TABLE) {
                // 处理表格
                XWPFTable table = (XWPFTable) element;
                for (XWPFTableRow row : table.getRows()) {
                    for (XWPFTableCell cell : row.getTableCells()) {
                        var text = Optional.ofNullable(cell.getText()).map(String::trim).orElse("");
                        docText.append(text).append("\t"); // 用tab分隔单元格内容
                        if (DocumentEntry.isVariable(text)) {
                            result.addVar(text);
                        }
                    }
                    docText.append("\n"); // 每行结束后换行
                }
                docText.append("\n"); // 每个表格结束后再换行
            }
        }
        result.setText(docText.toString());
        return result;
    }

    /**
     * 复制单元格和样式
     *
     * @param sourceRow 被复制的行
     * @param targetRow 要复制的行
     */
    public void createCellsAndCopyStyles(@NonNull XWPFTableRow sourceRow, @NonNull XWPFTableRow targetRow) {
        targetRow.getCtRow().setTrPr(sourceRow.getCtRow().getTrPr());
        List<XWPFTableCell> tableCells = sourceRow.getTableCells();
        if (CollectionUtils.isEmpty(tableCells)) {
            return;
        }
        for (XWPFTableCell sourceCell : tableCells) {
            XWPFTableCell newCell = targetRow.addNewTableCell();
            newCell.getCTTc().setTcPr(sourceCell.getCTTc().getTcPr());
            List sourceParagraphs = sourceCell.getParagraphs();
            if (CollectionUtils.isEmpty(sourceParagraphs)) {
                continue;
            }
            XWPFParagraph sourceParagraph = (XWPFParagraph) sourceParagraphs.get(0);
            List targetParagraphs = newCell.getParagraphs();
            XWPFParagraph targetParagraph = CollectionUtils.isEmpty(targetParagraphs) ? newCell.addParagraph() : (XWPFParagraph) targetParagraphs.get(0);
            targetParagraph.getCTP().setPPr(sourceParagraph.getCTP().getPPr());
            XWPFRun targetRun = targetParagraph.getRuns().isEmpty()
                    ? targetParagraph.createRun() : targetParagraph.getRuns().get(0);
            List<XWPFRun> sourceRunList=sourceParagraph.getRuns();
            if (!CollectionUtils.isEmpty(sourceRunList)) {
                XWPFRun sourceRun=sourceRunList.get(0);
                //字体名称
                targetRun.setFontFamily(sourceRun.getFontFamily());
                //字体大小
                targetRun.setFontSize(sourceRun.getFontSize());
                //字体颜色
                targetRun.setColor(sourceRun.getColor());
                //字体加粗
                targetRun.setBold(sourceRun.isBold());
                //字体倾斜
                targetRun.setItalic(sourceRun.isItalic());
            }
        }
    }

    public Optional<XWPFCellEntry> findCellEntrty(@NonNull XWPFDocument document, @NonNull String varName){
        assert DocumentEntry.isVariable(varName): MessageFormatter.format("{}.findXWPFCellEntrty发现传入的{}非变量", this.getClass().getSimpleName(), varName).getMessage();
        XWPFCellEntry result=new XWPFCellEntry();
        for(XWPFTable table : document.getTables()){
            //遍历每一行
            for(int rowIndex=0; rowIndex<= table.getNumberOfRows()-1; rowIndex++){
                XWPFTableRow row = table.getRow(rowIndex);
                //找到单元格
                for(int cellIndex=0; cellIndex<= row.getTableCells().size()-1; cellIndex++){
                    XWPFTableCell cell=row.getTableCells().get(cellIndex);
                    if (cell.getText().trim().equals(varName)){
                        return Optional.of(result.setCell(cell));
                    }
                }
            }
        }
        return Optional.empty();
    }

    /**
     * 找到原始行，然后插入新表格行，并对每个表格变量追加索引序号
     * @param document
     * @param jsonObject
     * @return
     */
    @NonNull
    public Integer insertableRows(@NonNull XWPFDocument document, @NonNull JsonObject jsonObject) {
        Integer result=0;
        //抽取出表格对应的填充数组数据
        Map<String, JsonArray> arrayMap=this.getTableJsonArrayList(jsonObject);
        for (var jsonElement : arrayMap.entrySet().stream().map(Map.Entry::getValue).collect(Collectors.toList())){
            assert jsonElement.isJsonArray(): "发现在循环中，jsonElement类型非JsonArray";
            assert jsonElement.getAsJsonArray().size() > 0: "在分析变量时，发现模板文件中没有配置过变量";
            //获取变量实体
            JsonObject jsonArrayObject = Optional.ofNullable(jsonElement.getAsJsonArray().iterator().next()).map(o->o.isJsonObject()?o.getAsJsonObject():null).filter(Objects::nonNull).orElse(null);
            String firstVarName=Optional.ofNullable(jsonArrayObject.keySet().iterator().next()).filter(Objects::nonNull).map(o-> DocumentEntry.toVarName(o)).orElseThrow(()->new RuntimeException("在分析变量时，未能从json数组的下级json对象里提取到首个key值"));
            var firstXwpfEntry=this.findCellEntrty(document, firstVarName).orElseThrow(()->new RuntimeException(MessageFormatter.format("在分析变量时，未能根据{}在模板中找到单元格实体", firstVarName).getMessage()));

            //补充表格空白行
            var tableRow=firstXwpfEntry.getTableRow().orElseThrow();
            for(var i=jsonElement.getAsJsonArray().size()-1; i>0; i--){
                if (firstXwpfEntry.getTable().isPresent()){
                    var newRow=firstXwpfEntry.getTable().get().insertNewTableRow(firstXwpfEntry.rowIndex()+1);
                    this.createCellsAndCopyStyles(tableRow, newRow);
                    result++;
                    for(var j=0; j<=tableRow.getTableCells().size()-1; j++){
                        var cellSrc=tableRow.getTableCells().get(j);
                        var cellContent=DocumentEntry.toVarName(MessageFormatter.format("{}{}", DocumentEntry.toPureName(cellSrc.getText()), i).getMessage());
                        newRow.getTableCells().get(j).setText(cellContent);
                    }
                }
            }
        }
        return result;
    }

    public Map<String, JsonArray> getTableJsonArrayList(@NonNull JsonObject jsonObject){
        var result= Maps.<String, JsonArray>newHashMap();
        for(var name : jsonObject.keySet()){
            var ele = jsonObject.get(name);
            if (ele.isJsonArray()){
                result.put(name, ele.getAsJsonArray());
            }
        }
        return result;
    }

    /**
     * 找出最适合的根JsonObject
     * @param jsonObject
     * @return
     */
    public JsonObject findJsonObjectRoot(@NonNull JsonObject jsonObject){
        if (jsonObject.size()==1){
            String name= jsonObject.keySet().iterator().next();
            var jsonElement= jsonObject.get(name);
            assert jsonElement.isJsonObject(): "发现{}.findJsonObjectRoot，首级元素非JsonObject";
            return jsonElement.getAsJsonObject();
        }
        return jsonObject;
    }
}
