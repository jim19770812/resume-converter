package com.example.resume_converter.llm;

import com.google.gson.Gson;
import com.google.gson.JsonObject;
import lombok.Data;
import lombok.experimental.Accessors;
import org.apache.logging.log4j.util.Strings;

import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.util.Map;
import java.util.Optional;

@Data
@Accessors(chain = true)
public class LLMModel {
    private String systemMessage;
    public Optional<JsonObject> execute(String apiKey, String userMessage) {
        try {
            assert Strings.isNotBlank(this.systemMessage):"未设置系统消息";

            // 设置URL
            var url = new URL("https://api.baichuan-ai.com/v1/chat/completions");
            var connection = (HttpURLConnection) url.openConnection();

            // 设置请求方法为POST
            connection.setRequestMethod("POST");

            // 设置请求头
            connection.setRequestProperty("Content-Type", "application/json");
            connection.setRequestProperty("Authorization", "Bearer " + apiKey);

            // 允许发送数据
            connection.setDoOutput(true);

            // 创建请求体数据
            var requestBody = Map.of(
                    "model", "Baichuan2-Turbo",
                    "temperature", 0.3,
                    "stream", false,
                    "messages", new Map[]{
                            Map.of("role", "system", "content", this.systemMessage),
                            Map.of("role", "user", "content", userMessage)
                    }
            );

            // 使用Gson将Map转换为JSON
            var gson = new Gson();
            var jsonInputString = gson.toJson(requestBody);

            // 发送请求体数据
            try (var os = connection.getOutputStream()) {
                var input = jsonInputString.getBytes(StandardCharsets.UTF_8);
                os.write(input, 0, input.length);
            }

            // 处理响应
            var responseCode = connection.getResponseCode();
            if (responseCode!=HttpURLConnection.HTTP_OK){
                throw new RuntimeException(connection.getResponseMessage());
            }
            var br = new java.io.BufferedReader(new java.io.InputStreamReader(connection.getInputStream(), StandardCharsets.UTF_8));
            var response = new StringBuilder();
            String responseLine;
            while ((responseLine = br.readLine()) != null) {
                response.append(responseLine.trim());
            }
            var ret=new Gson().fromJson(response.toString(), JsonObject.class);
            System.out.println("Response: " + ret.toString());
            return Optional.ofNullable(ret);
        } catch (Exception e) {
            throw new RuntimeException(e.getMessage());
        }
    }
}
