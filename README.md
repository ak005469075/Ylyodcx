# **ylyodcx：批量抽取工单标题和正文，自动套模板输出docx**

# **适用条件：**

把工单 `.doc` / `.wps` / `.docx` 的**标题 + 正文**抽取出来，套进模板 `muban.docx`，输出规范的最终 docx

 Windows10 + 已安装 **Microsoft Word** 环境运行（`.doc/.wps` 转换依赖 Word COM）



1.目标文件是标题+正文格式，有工单号(字母+数字)，将自动提取作为文件名

2.是符合模板格式的情况，有序号xh、有标题gh、有正文zw，**其它内容随意修改**

3.模板文件是强制需要的，默认情况下与文件同目录(模板名在config.json中配置)

```
标题(可能有工单号y)

正文(可能有工单号y和若干图片)
```

然后目标文件格式是：

```bash
新开头
序号x
原标题
正文(可能有工单号y和若干图片)
```

<img width="1020" height="679" alt="image-20260814124421066" src="https://github.com/user-attachments/assets/f1bf45f7-0ba9-46a6-b960-7e9af2efd559" />




<img width="907" height="612" alt="image-20260814145539224" src="https://github.com/user-attachments/assets/494cfa8d-5997-4ef7-9534-5df7410f8f9c" />




```bash
Ylyodcx.exe
#批量处理(如果docx在同文件夹下)，就是：
Ylyodcx.exe --batch --dir .
```
<img width="1036" height="676" alt="image-20260814125552265" src="https://github.com/user-attachments/assets/bf69e6b1-b39a-4ce4-a7e2-068a61fa2254" />


模板自带内置的muban.docx，如果要自定义模板，则config.json修改文件名，并默认将该模板文件放到exe同目录下(或参数指定)：

```bash
{
    "template": "muban123.docx",
    "head_new_pos": 0,
    "title_keyword": "关于",
    "output_dir": "output",
    "junk_patterns": [],
    "junk_use_regex": false,
    "junk_auto_delete": false
}
```
**批处理测试：**

<img width="846" height="627" alt="image-20260814145437180" src="https://github.com/user-attachments/assets/de85205e-e066-49dd-9164-ce4b27fffe9f" />




### **改动：**

修复了浮动图片无法复制的问题

增加了文本清理(config.json或参数)，会自动备份旧文件

增加了对wps文件的转化

添加config.json，用于修改**默认标题关键字提取定位**、**指定文本清理**等默认配置

增加了对多文件的批处理

### 下载
[Ylyodcx.exe](https://github.com/ak005469075/Ylyodcx/releases/tag/Ylyodcx_final)
