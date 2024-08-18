package com.example.resume_converter.documents;

import lombok.Data;
import lombok.NonNull;
import lombok.experimental.Accessors;
import org.apache.commons.compress.utils.Lists;
import org.slf4j.helpers.MessageFormatter;

import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;

@Data
@Accessors(chain = true)
public class DocumentEntry{
    private String text="";
    private List<String> variables= Lists.newArrayList();
    public static Boolean isVariable(@NonNull String name){
        return name.trim().startsWith("${") && name.endsWith("}");
    }
    public static boolean isDocx(@NonNull String fileName){
        return fileName.toLowerCase().endsWith(".docx");
    }

//    public static boolean isDoc(@NonNull String fileName){
//        return fileName.toLowerCase().endsWith(".doc");
//    }

    public DocumentEntry addVar(@NonNull String varName){
        var temp=varName.trim();
        this.variables.add(temp.substring(2, temp.length() - 1));
        return this;
    }

    public static String toPureName(@NonNull String varName){
        if (isVariable(varName)){
            var result= varName.substring(2, varName.length() - 1);
            return result;
        }
        return varName;
    }

    public static String toVarName(@NonNull String pureName){
        if (isVariable(pureName)) return pureName;
        return "${" + pureName + "}";

    }

    public static String getTupleObjectName(@NonNull String parentName, @NonNull String childName){
        return MessageFormatter.format("{}.{}", parentName, childName).getMessage();
    }

    public Map<String, Long> extractIteratVariables(){
        Map<String, Long> result = this.variables.stream().collect(Collectors.groupingBy(s -> s, Collectors.counting())).entrySet().stream().filter(entry -> entry.getValue() > 1).collect(Collectors.toMap(Map.Entry::getKey, Map.Entry::getValue));
        return result;
    }
}