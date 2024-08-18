package com.example.resume_converter;

import lombok.SneakyThrows;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.util.*;
import java.util.stream.Collectors;

public class Test {
    public void test1(){
        var s= """
                "我有一个简历模板《简历模板1.docx》，请认真理解其格式，稍候我会逐一提供简历，你的职责是把这些简历转换成《简历模板1.docx》所约定的格式。\\n
                要求
                1.简历的内容要认真核对。
                2.如果没有在简历模板中找到对应的数据，就保持为空。
                3.转换后的简历用json格式表示
                简历模板如下

                确认以上内容请恢复OK
                """;
        System.out.println(s);
    }

    public void test2(){
        // 示例字符串列表
        List<String> strings = Arrays.asList("apple", "banana", "apple", "orange", "banana", "banana", "kiwi");

        // 使用Stream API找出重复的字符串及其数量
        Map<String, Long> duplicates = strings.stream()
                .collect(Collectors.groupingBy(s -> s, Collectors.counting()))
                .entrySet().stream()
                .filter(entry -> entry.getValue() > 1)
                .collect(Collectors.toMap(Map.Entry::getKey, Map.Entry::getValue));

        // 输出结果
        duplicates.forEach((k, v) -> System.out.println(k + " : " + v));
    }

    @SneakyThrows
    public void test3(){
        try(var fis=new FileInputStream("/tmp/memfs/test1.docx");FileOutputStream fos=new FileOutputStream("/tmp/memfs/test2.docx");){
            XWPFDocument document=new XWPFDocument(fis);
            XWPFTableRow row=document.getTables().get(0).insertNewTableRow(2);
            row.createCell().setText("new cell1");
            row.createCell().setText("new cell2");
            document.write(fos);
        }catch (Exception e){

        }
    }

    public static void main(String[] args) {
        var test=new Test();
//        test.test1();
//        test.test2();
        test.test3();
    }
}
