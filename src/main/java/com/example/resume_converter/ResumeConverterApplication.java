package com.example.resume_converter;

import com.example.resume_converter.documents.DocumentEntry;
import com.example.resume_converter.documents.WordDocument;
import com.example.resume_converter.llm.LLMModel;
import com.google.common.collect.Lists;
import com.google.common.collect.Sets;
import com.google.common.collect.Streams;
import com.google.gson.Gson;
import com.google.gson.GsonBuilder;
import com.google.gson.JsonArray;
import com.google.gson.JsonObject;
import lombok.*;
import org.apache.logging.log4j.util.Strings;
import org.apache.poi.xwpf.usermodel.*;
import org.slf4j.helpers.MessageFormatter;
import org.springframework.boot.CommandLineRunner;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.beans.factory.annotation.Value;
import javax.swing.*;
import javax.swing.filechooser.FileNameExtensionFilter;
import java.awt.*;
import java.io.*;
import java.nio.file.Paths;
import java.text.DateFormat;
import java.util.*;
import java.util.List;
import java.util.stream.Stream;

@SpringBootApplication
public class ResumeConverterApplication implements CommandLineRunner {
	private static final String SYSTEM_MESSAGE="你是一个中文语言理解专家，特别擅长处理文档";
	private JTextArea textArea;
	private File fileLastDir=null;
	private String selectedTemplateFileName=null;
	private String selectedInputDir =null;
	private String selectedOutputDir =null;
	@Value("${converter.token}")
	private String token;
	private static Gson GSON = new GsonBuilder()
			.enableComplexMapKeySerialization()
			.serializeNulls()
			.setDateFormat(DateFormat.LONG)
			.setPrettyPrinting()
			.setVersion(1.0)
			.create();

	private JButton createIconButton(@NonNull String name, @NonNull String iconPath, String toolTip) {
		// 创建按钮并设置图标和大小
		JButton button = new JButton(name);
		Optional.ofNullable(toolTip).ifPresent(button::setToolTipText);
		button.setPreferredSize(new Dimension(120, 48));
		button.setBorder(BorderFactory.createBevelBorder(0));
		button.setFocusPainted(false);
		return button;
	}

	private void createAndShowGUI() {
		// 创建主窗口
		JFrame frame = new JFrame("简历处理工具");
		frame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
		frame.setSize(1024, 760);
		var screenSize= Toolkit.getDefaultToolkit().getScreenSize();
		frame.setLocation((screenSize.width-frame.getWidth())/2, (screenSize.height-frame.getWidth())/2);

		JToolBar toolBar = new JToolBar();
		JButton btnSelectedTemplateFile = this.createIconButton("选择模板文档", "/模板.png", "选择一个*.docx文件作为简历模板");
		JButton btnSelectedInputResumeDir = this.createIconButton("选择简历目录", "/简历.png", "选择输入简历目录，支持批量");
		JButton btnSelectedOutputDocumentDir = this.createIconButton("设置输出目录", "/输出.png", "选择转换后的文档保存目录");
		JButton btnConvert = this.createIconButton("转换文档格式", "/转换.png", "把输入文档按照模板格式进行转换");

		// 将按钮添加到工具栏
		toolBar.add(btnSelectedTemplateFile);
		toolBar.add(btnSelectedInputResumeDir);
		toolBar.add(btnSelectedOutputDocumentDir);
		toolBar.add(btnConvert);

		JPanel panel = new JPanel(new BorderLayout());
		panel.add(toolBar, BorderLayout.NORTH);

		// 创建文本区域
		textArea = new JTextArea();
		textArea.setLineWrap(true);
		textArea.setWrapStyleWord(true);
		textArea.setEditable(false);
		JScrollPane scrollPane = new JScrollPane(textArea);

		// 布局到主框架
		frame.getContentPane().add(panel, BorderLayout.NORTH);
		frame.getContentPane().add(scrollPane, BorderLayout.CENTER);

		// 显示窗口
		frame.setVisible(true);

		// 按钮事件处理
		btnSelectedTemplateFile.addActionListener(e -> onSelectedTemplateFileName(frame));
		btnSelectedOutputDocumentDir.addActionListener(e-> this.onSelectedOutputDocumentDir(frame));
		btnSelectedInputResumeDir.addActionListener(e->onSelectedInputResumeDir(frame));
		btnConvert.addActionListener(e -> onConvertDocuments(frame));
		var sb=new StringBuilder()
				.append("基于百川大模型的docx格式简历格式转换工具").append("\n")
				.append("用法").append("\n")
				.append("1.需要先修改application.properties文件，设置百川大模型的token").append("\n")
				.append("2.模板文件是一个.docx文件，其中要编辑多个变量，变量的形式是${变量1}, ${变量2},如果有类似工作履历这样的包含多行的，只要留首行就可以了，这行的数据部分插入变量 ${工作履历.时间} ${工作履历.项目} ${工作履历.职务} ${工作履历.工作内容}，转换工具会根据需要动态插行").append("\n")
				.append("3.设置完成后可以").append(btnConvert.getText()).append("按钮开始转换\n")
				;
		this.textArea.append(sb.toString());
	}

	private void onSelectedTemplateFileName(JFrame frame) {
		this.textArea.setText("");
		JFileChooser fileChooser = new JFileChooser("docs");
		Optional.ofNullable(this.fileLastDir).ifPresent(fileChooser::setCurrentDirectory);
		fileChooser.setFileFilter(new FileNameExtensionFilter("Word文档", "docx"));

		int returnValue = fileChooser.showOpenDialog(frame);
		if (returnValue != JFileChooser.APPROVE_OPTION)
			return;

		this.selectedTemplateFileName=fileChooser.getSelectedFile().getAbsolutePath();
		var  text=this.parseDocument(new File(this.selectedTemplateFileName));
		text.ifPresent(o->this.textArea.append(MessageFormatter.format("模板文件：{}", o).getMessage()));
	}

	private void onSelectedInputResumeDir(JFrame frame) {
		JFileChooser directoryChooser = new JFileChooser();
		Optional.ofNullable(this.fileLastDir).ifPresent(directoryChooser::setCurrentDirectory);
		directoryChooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);

		// 显示目录选择对话框
		int returnValue = directoryChooser.showOpenDialog(frame);
		if (returnValue != JFileChooser.APPROVE_OPTION) return;
		this.selectedInputDir =directoryChooser.getSelectedFile().getAbsoluteFile().getAbsolutePath();
		this.fileLastDir=new File(this.selectedInputDir);
		//this.textArea.append(MessageFormatter.format("输入目录：{}", this.selectedInputDir).getMessage());
		var fileLists=directoryChooser.getSelectedFile().listFiles((ff)->DocumentEntry.isDocx(ff.getName()));
		Stream.of(fileLists).forEach(f->this.textArea.append(MessageFormatter.format("待转换文件：{}", f.getAbsolutePath()).getMessage()));
	}

	private void onSelectedOutputDocumentDir(JFrame frame) {
		JFileChooser directoryChooser = new JFileChooser();
		Optional.ofNullable(this.fileLastDir).ifPresent(directoryChooser::setCurrentDirectory);
		directoryChooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
		// 显示目录选择对话框
		int returnValue = directoryChooser.showOpenDialog(frame);
		if (returnValue != JFileChooser.APPROVE_OPTION) return;

		this.selectedOutputDir =directoryChooser.getSelectedFile().getAbsoluteFile().getAbsolutePath();
		this.fileLastDir=new File(this.selectedOutputDir);
		this.textArea.append(MessageFormatter.format("输出目录：{}", this.selectedOutputDir).getMessage());
	}

	public Optional<DocumentEntry> parseDocument(@NonNull File file) {
		var __wordDocument=new WordDocument();
		try (FileInputStream fis = new FileInputStream(file)) {
			if (DocumentEntry.isDocx(file.getName())) {
				XWPFDocument document = new XWPFDocument(fis);
				var ret = __wordDocument.loadDoc(document);
				return Optional.ofNullable(ret);
			} else {
				throw new RuntimeException("扩展名非.doc和.docx");
			}
		} catch (Exception e) {
			e.printStackTrace();
			return Optional.empty();
		}
	}

	private void onConvertDocuments(JFrame frame) {
		if (Strings.isBlank(this.selectedTemplateFileName)) {
			JOptionPane.showMessageDialog(frame, "请先选择一个输出简历的模板文件", "错误", JOptionPane.ERROR_MESSAGE);
			return;
		}

		if (Strings.isBlank(this.selectedInputDir)){
			JOptionPane.showMessageDialog(frame, "请先选择待转换的简历目录", "错误", JOptionPane.ERROR_MESSAGE);
			return;
		}

		if (Strings.isBlank(this.selectedOutputDir)){
			JOptionPane.showMessageDialog(frame, "请先选择简历转换后的输出目录", "错误", JOptionPane.ERROR_MESSAGE);
			return;
		}
		var llm = new LLMModel().setSystemMessage(SYSTEM_MESSAGE);
		var resumeFiles=new File(this.selectedInputDir).listFiles((ff)->DocumentEntry.isDocx(ff.getName()));
		for (var resumeF : resumeFiles) {
			var destFile=this.convertDocument(llm, new File(this.selectedTemplateFileName), resumeF, this.selectedOutputDir);
			destFile.ifPresent(o-> this.textArea.append(MessageFormatter.format("输出文件：{}", o.getAbsolutePath()).getMessage()));
		}
	}

	@NonNull
	public String parseJsonFromString(@NonNull String string){
		var startIndex=string.indexOf('{');
		var endIndex=string.lastIndexOf('}');
		var ret= string.substring(startIndex, endIndex+1);
		return ret;
	}

	public JsonObject parseResponseFromJsonObject(@NonNull JsonObject jsonObject){
		var choices=jsonObject.getAsJsonArray("choices");
		assert Objects.nonNull(choices):"未能找到属性choices";
		assert choices.size()==1:MessageFormatter.format("发现choices属性数组长度非1，实际是[{}]", choices.size()).getMessage();
		var result=Streams.stream(choices).map(o->{
			if (Objects.isNull(o)) return null;
			if (Objects.isNull(o.getAsJsonObject())) return null;
			var message=o.getAsJsonObject().getAsJsonObject("message");
			if (Objects.isNull(message)) return null;
			var contentPrimitive=message.getAsJsonPrimitive("content");
			if (Objects.isNull(contentPrimitive)) return null;
			var contentStr=contentPrimitive.getAsString();
			if (Strings.isBlank(contentStr)) return null;
			var content = this.parseJsonFromString(contentStr);
			var ret= GSON.fromJson(content, JsonObject.class);
			return ret;
		}).filter(Objects::nonNull).findFirst().get();
		return result;
	}

	/**
	 * 遍历jsonObject里的数组，路径化数组的二级对象key，并为每个key追加序号
	 * @param jsonObject
	 */
	private void processJsonArrayKeys(@NonNull JsonObject jsonObject){
		Set<String> names= Sets.newConcurrentHashSet(jsonObject.keySet());
		for(var name : names){
			if (!jsonObject.get(name).isJsonArray()) continue;
			var rootName=name;
			var newArray=new JsonArray(); //把数组复制到临时数组里用于遍历和修改
			var contentList=jsonObject.getAsJsonArray(rootName);
			for(var i=0; i<=contentList.size()-1; i++){
				var item=contentList.get(i);
				var oNewObject=new JsonObject();
				for (var itemName : item.getAsJsonObject().keySet()){
					var item2=item.getAsJsonObject().get(itemName);
					assert item2.isJsonPrimitive(): MessageFormatter.format("发现key={}的值类型是[]，期待是JsonPrimitive", itemName, item2.getClass().getSimpleName()).getMessage();
					var value=item2.getAsJsonPrimitive().getAsString();
					var newItemName=DocumentEntry.getTupleObjectName(rootName, itemName);
					if (i>0){
						newItemName=newItemName+Integer.toString(i);
					}
					oNewObject.addProperty(newItemName, value);
				}
				newArray.add(oNewObject);
			}
			jsonObject.remove(rootName);  //移除数组
			jsonObject.add(rootName, newArray);
		}
	}
	public Optional<File> convertDocument(@NonNull LLMModel llm, @NonNull File templFile, @NonNull File resumeF, @NonNull String outputDir){
		var entry = this.parseDocument(templFile).orElseThrow(() -> new RuntimeException("解析模板文件失败"));
		System.out.println(entry.getText());
		System.out.println("---------------------------------------------------");
		entry.getVariables().forEach(System.out::println);
		System.out.println("---------------------------------------------------");
		entry.extractIteratVariables().entrySet().stream().forEach(o -> System.out.println(o));
		var resumeEntry = this.parseDocument(resumeF).orElseThrow(() -> new RuntimeException(MessageFormatter.format("解析简历{}失败", resumeF.getName()).getMessage()));
		var p=Paths.get(outputDir, resumeF.getName());
		//var destFile=new File(Path.of(outputDir, p.getFileName().toString()))
		var destFile=p.toAbsolutePath().toFile();
		var message = MessageFormatter.format("""
					我有一个简历模板如下
					{}

					请认真理解其格式，稍候我会逐一提供简历，你的职责是把这些简历转换成《简历模板1.docx》所约定的格式。
					要求
					1.简历的内容要认真核对。
					2.如果没有在简历模板中找到对应的数据，就保持为空。
					3.转换后的简历数据用json格式表示
					
					要处理的简历内容如下
					{}
					""", entry.getText(), resumeEntry.getText()).getMessage();
		System.out.println(MessageFormatter.format("""
					提示词：
					{}
					---------------------------------------------------""", message).getMessage());
//			var resp = llm.execute(this.token, message).orElseThrow(() -> new RuntimeException(MessageFormatter.format("大模型{}解析失败", "").getMessage()));

//			var respStr= """
//					{"id":"chatcmpl-ME647018HEIfo1R","object":"chat.completion","created":1723875521,"model":"Baichuan2-Turbo","choices":[{"index":0,"message":{"role":"assistant","content":"{\\n    \\"姓名\\": \\"李隆基\\",\\n    \\"性别\\": \\"\\",\\n    \\"职称\\": \\"\\",\\n    \\"毕业院校\\": \\"河北工业大学\\",\\n    \\"专业\\": \\"计算机科学与技术\\",\\n    \\"学位\\": \\"本科/学士\\",\\n    \\"本项目中任职\\": \\"技术负责人\\",\\n    \\"担任角色\\": \\"\\",\\n    \\"资格证书及编号\\": \\"\\",\\n    \\"主要工作经历\\": [\\n        {\\n            \\"时间\\": \\"2024.02-至今\\",\\n            \\"类似项目名称\\": \\"华润银行新核心建设项目\\",\\n            \\"担任职务\\": \\"技术专家\\",\\n            \\"主要工作内容\\": \\"担任技术专家，主要参与新核心底座的功能的研发，包括外联平台、文件传输、自动化部署、CICD等功能的优化，技术组件的升级。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2023.07-2024.01\\",\\n            \\"类似项目名称\\": \\"恒丰银行资本管理第三支柱信息披露系统建设项目\\",\\n            \\"担任职务\\": \\"项目经理\\",\\n            \\"主要工作内容\\": \\"担任项目经理，负责恒丰银行RWA系统的建设，参与需求分析、系统设计、系统开发、数据质量管理等工作。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2023.03-2023.06\\",\\n            \\"类似项目名称\\": \\"工商银行文件组件传输平台建设项目\\",\\n            \\"担任职务\\": \\"技术专家\\",\\n            \\"主要工作内容\\": \\"负责对原有报文传输平台和文件传输平台系统进行全面升级改造，负责架构设计、技术指导、对接新接入系统进行联调测试，配合第三方系统接入新建平台的上线工作。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2022.10-2023.02\\",\\n            \\"类似项目名称\\": \\"渤海银行信息科技开发通用外包人力资源池入围采购项目\\",\\n            \\"担任职务\\": \\"高级开发\\",\\n            \\"主要工作内容\\": \\"担任高级开发，参与报送系统数据加工项目；负责数据回传、分行特色系统架构设计、代码编写与评审，对开发人员提供技术指导等工作。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2021.06-2022.09\\",\\n            \\"类似项目名称\\": \\"中国光大银行通用领域科技人力外包采购项目\\",\\n            \\"担任职务\\": \\"技术专家\\",\\n            \\"主要工作内容\\": \\"根据光大银行工作安排，参与到相关开发项目组：1、协助项目管理有关工作，妥善处理项目开发过程中技术和管理问题，通过有效手段控制项目质量、进度，规范的实现开发工作及项目目标2、合理设计、把握系统的技术架构，明确理解确定系统的业务需求，准确掌握核心技术内容;3、参与项目的具体实施，需求的分析、设计、开发、测试、上线等，协助组织项目上线工作;4、协助需求上线后的优化升级和错误修正工作。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2020.07-2021.05\\",\\n            \\"类似项目名称\\": \\"浦发银行2020-2021年度运维外协服务项目\\",\\n            \\"担任职务\\": \\"运维开发工程师\\",\\n            \\"主要工作内容\\": \\"担任高级软件工程师，参与浦发银行科技系统的开发及运维工作，具体包括新建系统的部署，投产系统的故障排查处理等工作\\"\\n        },\\n        {\\n            \\"时间\\": \\"2020.01-2020.06\\",\\n            \\"类似项目名称\\": \\"华夏银行资本管理披露系统建设\\",\\n            \\"担任职务\\": \\"项目经理\\",\\n            \\"主要工作内容\\": \\"负责资本管理披露系统的项目实施工作，包括架构设计、技术开发、单元测试、交付上线等；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2017.04-2019.12\\",\\n            \\"类似项目名称\\": \\"中国民生银行RWA项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责RWA系统的整体部署搭建、定制化需求开发，配合系统上线及后续运维；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2016.07-2017.03\\",\\n            \\"类似项目名称\\": \\"中国光大银行跨境支付项目\\",\\n            \\"担任职务\\": \\"高级软件开发工程师\\",\\n            \\"主要工作内容\\": \\"参与swift系统的建设，主要负责贷记业务和对账功能的开发工作，熟悉C语言开发，熟悉ECAS核心架构。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2015.11-2016.06\\",\\n            \\"类似项目名称\\": \\"中国工商银行_移动营销项目\\",\\n            \\"担任职务\\": \\"项目经理\\",\\n            \\"主要工作内容\\": \\"制定项目计划、里程碑和时间表，并监控项目进度，确保项目按时交付。确保项目交付的软件产品符合质量标准，满足客户需求，并遵守相关法规和行业标准。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2014.12-2015.10\\",\\n            \\"类似项目名称\\": \\"中国银联UOSP质量管理系统研发项目\\",\\n            \\"担任职务\\": \\"高级软件开发工程师\\",\\n            \\"主要工作内容\\": \\"参与需求分析、概要设计、详细设计、编码及单元测试，配合行方进行验收测试及上线维护等工作。熟悉java开发及DB2数据库。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2014.01-2014.11\\",\\n            \\"类似项目名称\\": \\"中信银行积分权益系统开发项目\\",\\n            \\"担任职务\\": \\"高级软件开发工程师\\",\\n            \\"主要工作内容\\": \\"参与积分权益系统的建设工作，包括需求分析、概要设计、详细设计、编码及单元测试。\\"\\n        },\\n        {\\n            \\"时间\\": \\"2013.04-2013.12\\",\\n            \\"类似项目名称\\": \\"大连银行零售CRM项目\\",\\n            \\"担任职务\\": \\"高级软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责Java开发，负责项目的架构设计和核心代码开发以及项目部署，另外还参与运维团队得批量（ansible）处理组件的安装部署；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2011.08-2013.03\\",\\n            \\"类似项目名称\\": \\"农总行数据分析项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责Java开发，系统架构设计、主要业务组件功能设计、功能编码、参与代码评审及方案评审、指导组内人员进行开发；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2010.11-2011.07\\",\\n            \\"类似项目名称\\": \\"国家开发银行EDW项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责Java开发，负责管理小组成员，包括进度，疑难点解决。负责部份架构设计以及网络核心业务代码编写；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2009.12-2010.10\\",\\n            \\"类似项目名称\\": \\"北京银行经营管理数据标准化项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责Java开发，负责管理小组成员，包括进度，疑难点解决。负责部份架构设计以及网络核心业务代码编写；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2009.05-2009.11\\",\\n            \\"类似项目名称\\": \\"中国电信营销系统建设项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责与需求人员沟通需求，参与概要设计、详细设计、数据库设计、编码及单元测试等工作；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2008.02-2009.04\\",\\n            \\"类似项目名称\\": \\"新恒保险系统开发\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责需求分析、概要设计、详细设计、编码及单元测试工作；\\"\\n        },\\n        {\\n            \\"时间\\": \\"2006.07-2008.01\\",\\n            \\"类似项目名称\\": \\"山东建行pos前置维护项目\\",\\n            \\"担任职务\\": \\"软件开发工程师\\",\\n            \\"主要工作内容\\": \\"负责行内POS前置系统，银联前置系统的维护工作；\\"\\n        }\\n    ],\\n    \\"资质证书（毕业证、学位证）（本科、专科）\\": \\"\\",\\n    \\"社保证明（近六个月的社保缴纳证明）\\": \\"\\"\\n}\\n"},"finish_reason":"stop"}],"usage":{"prompt_tokens":1819,"completion_tokens":1872,"total_tokens":3691,"search_count":0}}
//					""";
//			var resp= GSON.fromJson(respStr, JsonObject.class);
		var respStr= """
					{"id":"chatcmpl-MD48C018IDnwo67","object":"chat.completion","created":1723960198,"model":"Baichuan2-Turbo","choices":[{"index":0,"message":{"role":"assistant","content":"{\\n    \\"人员简历\\": {\\n        \\"姓名\\": \\"李隆基\\",\\n        \\"性别\\": \\"\\",\\n        \\"职称\\": \\"\\",\\n        \\"毕业院校\\": \\"河北工业大学\\",\\n        \\"专业\\": \\"计算机科学与技术\\",\\n        \\"学位\\": \\"本科/学士\\",\\n        \\"本项目中任职\\": \\"技术负责人\\",\\n        \\"担任角色\\": \\"\\",\\n        \\"资格证书及编号\\": \\"\\",\\n        \\"主要工作经历\\": [\\n            {\\n                \\"时间\\": \\"2024.02-至今\\",\\n                \\"类似项目名称\\": \\"华润银行新核心建设项目\\",\\n                \\"担任职务\\": \\"技术专家\\",\\n                \\"主要工作内容\\": \\"担任技术专家，主要参与新核心底座的功能的研发，包括外联平台、文件传输、自动化部署、CICD等功能的优化，技术组件的升级。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2023.07-2024.01\\",\\n                \\"类似项目名称\\": \\"恒丰银行资本管理第三支柱信息披露系统建设项目\\",\\n                \\"担任职务\\": \\"项目经理\\",\\n                \\"主要工作内容\\": \\"担任项目经理，负责恒丰银行RWA系统的建设，参与需求分析、系统设计、系统开发、数据质量管理等工作。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2023.03-2023.06\\",\\n                \\"类似项目名称\\": \\"工商银行文件组件传输平台建设项目\\",\\n                \\"担任职务\\": \\"技术专家\\",\\n                \\"主要工作内容\\": \\"负责对原有报文传输平台和文件传输平台系统进行全面升级改造，负责架构设计、技术指导、对接新接入系统进行联调测试，配合第三方系统接入新建平台的上线工作。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2022.10-2023.02\\",\\n                \\"类似项目名称\\": \\"渤海银行信息科技开发通用外包人力资源池入围采购项目\\",\\n                \\"担任职务\\": \\"高级开发\\",\\n                \\"主要工作内容\\": \\"担任高级开发，参与报送系统数据加工项目；负责数据回传、分行特色系统架构设计、代码编写与评审，对开发人员提供技术指导等工作。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2021.06-2022.09\\",\\n                \\"类似项目名称\\": \\"中国光大银行通用领域科技人力外包采购项目\\",\\n                \\"担任职务\\": \\"技术专家\\",\\n                \\"主要工作内容\\": \\"根据光大银行工作安排，参与到相关开发项目组：1、协助项目管理有关工作，妥善处理项目开发过程中技术和管理问题，通过有效手段控制项目质量、进度，规范的实现开发工作及项目目标2、合理设计、把握系统的技术架构，明确理解确定系统的业务需求，准确掌握核心技术内容;3、参与项目的具体实施，需求的分析、设计、开发、测试、上线等，协助组织项目上线工作;4、协助需求上线后的优化升级和错误修正工作。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2020.07-2021.05\\",\\n                \\"类似项目名称\\": \\"浦发银行2020-2021年度运维外协服务项目\\",\\n                \\"担任职务\\": \\"运维开发工程师\\",\\n                \\"主要工作内容\\": \\"担任高级软件工程师，参与浦发银行科技系统的开发及运维工作，具体包括新建系统的部署，投产系统的故障排查处理等工作\\"\\n            },\\n            {\\n                \\"时间\\": \\"2020.01-2020.06\\",\\n                \\"类似项目名称\\": \\"华夏银行资本管理披露系统建设\\",\\n                \\"担任职务\\": \\"项目经理\\",\\n                \\"主要工作内容\\": \\"负责资本管理披露系统的项目实施工作，包括架构设计、技术开发、单元测试、交付上线等；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2017.04-2019.12\\",\\n                \\"类似项目名称\\": \\"中国民生银行RWA项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责RWA系统的整体部署搭建、定制化需求开发，配合系统上线及后续运维；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2016.07-2017.03\\",\\n                \\"类似项目名称\\": \\"中国光大银行跨境支付项目\\",\\n                \\"担任职务\\": \\"高级软件开发工程师\\",\\n                \\"主要工作内容\\": \\"参与swift系统的建设，主要负责贷记业务和对账功能的开发工作，熟悉C语言开发，熟悉ECAS核心架构。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2015.11-2016.06\\",\\n                \\"类似项目名称\\": \\"中国工商银行_移动营销项目\\",\\n                \\"担任职务\\": \\"项目经理\\",\\n                \\"主要工作内容\\": \\"制定项目计划、里程碑和时间表，并监控项目进度，确保项目按时交付。确保项目交付的软件产品符合质量标准，满足客户需求，并遵守相关法规和行业标准。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2014.12-2015.10\\",\\n                \\"类似项目名称\\": \\"中国银联UOSP质量管理系统研发项目\\",\\n                \\"担任职务\\": \\"高级软件开发工程师\\",\\n                \\"主要工作内容\\": \\"参与需求分析、概要设计、详细设计、编码及单元测试，配合行方进行验收测试及上线维护等工作。熟悉java开发及DB2数据库。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2014.01-2014.11\\",\\n                \\"类似项目名称\\": \\"中信银行积分权益系统开发项目\\",\\n                \\"担任职务\\": \\"高级软件开发工程师\\",\\n                \\"主要工作内容\\": \\"参与积分权益系统的建设工作，包括需求分析、概要设计、详细设计、编码及单元测试。\\"\\n            },\\n            {\\n                \\"时间\\": \\"2013.04-2013.12\\",\\n                \\"类似项目名称\\": \\"大连银行零售CRM项目\\",\\n                \\"担任职务\\": \\"高级软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责Java开发，负责项目的架构设计和核心代码开发以及项目部署，另外还参与运维团队得批量（ansible）处理组件的安装部署；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2011.08-2013.03\\",\\n                \\"类似项目名称\\": \\"农总行数据分析项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责Java开发，系统架构设计、主要业务组件功能设计、功能编码、参与代码评审及方案评审、指导组内人员进行开发；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2010.11-2011.07\\",\\n                \\"类似项目名称\\": \\"国家开发银行EDW项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责Java开发，负责管理小组成员，包括进度，疑难点解决。负责部份架构设计以及网络核心业务代码编写；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2009.12-2010.10\\",\\n                \\"类似项目名称\\": \\"北京银行经营管理数据标准化项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责Java开发，负责管理小组成员，包括进度，疑难点解决。负责部份架构设计以及网络核心业务代码编写；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2009.05-2009.11\\",\\n                \\"类似项目名称\\": \\"中国电信营销系统建设项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责与需求人员沟通需求，参与概要设计、详细设计、数据库设计、编码及单元测试等工作；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2008.02-2009.04\\",\\n                \\"类似项目名称\\": \\"新恒保险系统开发\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责需求分析、概要设计、详细设计、编码及单元测试工作；\\"\\n            },\\n            {\\n                \\"时间\\": \\"2006.07-2008.01\\",\\n                \\"类似项目名称\\": \\"山东建行pos前置维护项目\\",\\n                \\"担任职务\\": \\"软件开发工程师\\",\\n                \\"主要工作内容\\": \\"负责行内POS前置系统，银联前置系统的维护工作；\\"\\n            }\\n        ],\\n        \\"资质证书（毕业证、学位证）（本科、专科）\\": \\"\\",\\n        \\"社保证明（近六个月的社保缴纳证明）\\": \\"\\"\\n    }\\n}"},"finish_reason":"stop"}],"usage":{"prompt_tokens":1677,"completion_tokens":1881,"total_tokens":3558,"search_count":0}}
					""";
		var resp= GSON.fromJson(respStr, JsonObject.class);

		System.out.println(GSON.toJson(resp));
		var docData = this.parseResponseFromJsonObject(resp);
		System.out.println("---------------------------------------------------");
		System.out.println(GSON.toJson(docData));
		System.out.println("---------------------------------------------------");
		System.out.println(GSON.toJson(docData));
		Boolean ret = false;
		try (var fis = new FileInputStream(templFile); var fos = new FileOutputStream(destFile);) {
			var wordDoc = new WordDocument();
			assert DocumentEntry.isDocx(destFile.getAbsolutePath()) : "只支持docx文档！";
			if (DocumentEntry.isDocx(destFile.getAbsolutePath())) {
				XWPFDocument document = new XWPFDocument(fis);
				var jsonRoot=wordDoc.findJsonObjectRoot(docData);
				this.processJsonArrayKeys(jsonRoot);
				var rowCount = wordDoc.insertableRows(document, jsonRoot);
				//this.textArea.append(MessageFormatter.format("在文档表格中补偿{}行", rowCount).getMessage());
				for (var propName : jsonRoot.keySet()) {
					var jsonElement = jsonRoot.get(propName);
					var varName = DocumentEntry.toVarName(propName);
					if (jsonElement.isJsonPrimitive()) {
						wordDoc.findCellEntrty(document, varName).ifPresent(ce -> {
							var val = jsonElement.getAsJsonPrimitive().getAsString();
							ce.getCell().setText(val);
						});
					} else if (jsonElement.isJsonArray()) {
						for (var jsonElement2 : jsonElement.getAsJsonArray()) {
							assert jsonElement2.isJsonObject() : MessageFormatter.format("在填充数组数据时发现数组的二级元素类型是[{}]而非JsonObject", jsonElement2.getClass().getSimpleName()).getMessage();
							for (var tempContentPropName : jsonElement2.getAsJsonObject().keySet()) {
								var tempJsonElement = jsonElement2.getAsJsonObject().get(tempContentPropName);
								assert tempJsonElement.isJsonPrimitive() : MessageFormatter.format("在填充数组数据时发现数组的二级元素的数据类型是[{}]而非JsonPrimitive", tempJsonElement.getClass().getSimpleName()).getMessage();
								var contentVarName = DocumentEntry.toVarName(tempContentPropName);
								wordDoc.findCellEntrty(document, contentVarName).ifPresent(ce -> {
									var val = tempJsonElement.getAsString();
									ce.getCell().setText(val);
								});
							}
						}
					}
				}
				document.write(fos);
			}
			assert ret : MessageFormatter.format("文件[{}]处理失败", destFile.getAbsolutePath()).getMessage();
			return Optional.of(destFile);
		} catch (Exception e) {
			e.printStackTrace();
			return Optional.empty();
		}
	}

	@Override
	public void run(String... args) {
		// 设置操作系统的外观和感觉
		try {
			UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
		} catch (Exception e) {
			e.printStackTrace();
		}

		// 初始化并显示Swing窗口
		SwingUtilities.invokeLater(this::createAndShowGUI);
	}
//	@Override
	@SneakyThrows
	public void run2(String... args) {
		File templFile = new File("/data/work/resume-converter/docs/简历模板1.docx");
		String outputDir="/tmp/memfs";
		//File destFile = new File("/tmp/memfs/简历.docx");
		List<File> resumeFileList = Lists.newArrayList();
		resumeFileList.add(new File("/data/work/resume-converter/docs/李隆基简历.docx"));
		resumeFileList.add(new File("/data/work/resume-converter/docs/张三丰简历.docx"));
		var llm = new LLMModel().setSystemMessage(SYSTEM_MESSAGE);

		for (var resumeF : resumeFileList) {
			var destFile=this.convertDocument(llm, templFile, resumeF, outputDir);
			System.out.println();
			destFile.ifPresent(o-> System.out.println(MessageFormatter.format("\n输出文件：{}\n", o.getAbsolutePath()).getMessage()));
		}
	}

	public static void main(String[] args) {
		if (GraphicsEnvironment.isHeadless()) {
			System.err.println("当前环境不支持图形界面 (headless)，程序将退出。");
			return;
		}

		SpringApplication.run(ResumeConverterApplication.class, args);
	}
}