package com.example.resume_converter.documents;

import lombok.Data;
import lombok.experimental.Accessors;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.slf4j.helpers.MessageFormatter;

import java.util.Objects;
import java.util.Optional;

@Data
@Accessors(chain = true)
public class XWPFCellEntry {
    private XWPFTableCell cell;
    public int rowIndex(){
        assert Objects.nonNull(this.cell): MessageFormatter.format("{}.rowIndex()执行时发现单元格对象是空", this.getClass().getSimpleName());
        for(var result=0; result<=Objects.requireNonNull(this.cell).getTableRow().getTable().getNumberOfRows()-1; result++){
            var tableRow= this.cell.getTableRow().getTable().getRow(result);
            if (tableRow==this.cell.getTableRow()){
                return result;
            }
        }
        return -1;
    }

    public Optional<XWPFTableRow> getTableRow(){
        assert Objects.nonNull(this.cell): MessageFormatter.format("{}.getTableRow()执行时发现单元格对象是空", this.getClass().getSimpleName());
        return Optional.of(this.cell.getTableRow());
    }

    public Optional<XWPFTable> getTable(){
        assert Objects.nonNull(this.cell): MessageFormatter.format("{}.getTable()执行时发现单元格对象是空", this.getClass().getSimpleName());
        assert Objects.nonNull(this.cell.getTableRow()): MessageFormatter.format("{}.getTable()执行时发现行对象是空", this.getClass().getSimpleName());
        return Optional.of(this.cell.getTableRow().getTable());
    }
}
