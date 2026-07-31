# 内容解析方法汇总与运行方式

## MinerU 解析
- 仅支持PDF文件，需要先做一次pdf转换
    - 使用convert_to_pdf.py
    - 需要Windows系统支持和comtypes三方库
- 运行文件
    - 先用服务器有的MinerU模型解析成content_list
        - MinerU脚本路径：D:\FelixWang_work\one_page_parse\run_mineru.py
        - 执行脚本路径：D:\FelixWang_work\one_page_parse\run_mineru.bat
        - MinerU本地模型运行环境路径："C:\Users\mtea\.conda\envs\mineru_backup\python.exe"
    - 再用本地mineru_section_splitter.py做模板组织
        - 脚本路径：C:\Users\wangy229\OneDrive - Corning Incorporated\Desktop\one_page_parse\mineru_section_splitter.py

## python-pptx 内容提取
- 针对于ppt文件直接做内容提取
- 直接读取 PPT 文件的 XML 结构，利用模板固定的 shape 布局提取内容
- 运行文件
    - onepage_extractor.py
    - 运行细节见脚本文件标注

## VLM 模型识别
- 对ppt全页面截图（截图步骤还未自动化）做视觉识别分析
- 缺点：单方法无法保存situation description中的图片信息，只能给出图片描述
- 运行文件
    - vlm_text.py

## 综合方法设计
- 文字部分可采取多内容vertification，以python-pptx为基准，模型辅助整理
- 图片保存可采取范围截图保存+原图保存
    - 探索是否可以找到框型矩阵bbox，对此范围完整截图
    - 范围内有图片就截图；有其他notes也做相对应处理

## Summary
这三个模型各有优缺点：1.python-pptx可以非常准确的获得ppt页面上的所有信息，但是对于怎么组织整理进行提取需要优化（有时会漏掉一些信息），同时其只能保存原有图片，如果图片上有一些文本框或者图形标注截图保存需要进一步设计；2.MinerU提取效果好，但是提取逻辑为黑盒，有时候会对几张图片整体截图，有时候会分别截图；3.VLM模型在设计好提示词的情况下能够输出满意的文本提取结果与结构，但是无法对图片进行截图，只能做图片描述。