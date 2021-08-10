### 这是什么？

一个使用`nodejs`和`koa2`编写的office文档导出接口，通常用于word文档导出，如需导出excel，请参阅[excel_node](http://192.168.11.202/zhongy/excel_node)，更专业的excel导出接口

### 如何使用？

##### 接口已发布至线上：**http://60.174.203.118:9001/genOffice**

##### 请求方法：post

##### 请求参数：

+ **filename**(非必须): 指定生成的文件名，需带后缀，不传则由后台生成

+ **docType**(非必须): 指定生成的文档类型，可选择`xlsx`、`pptx`、`docx`，不传默认为`docx`

+ **sentences**(必须): 具体的文档语句，需加密传输

##### sentences详解：

传给后台的`sentences`参数会以`eval()`方式执行，故为保证安全，该参数需进行加密

加密库统一使用`CryptoJS`，加密方法为`AES`，密钥(key)为：`water_frontend`，初始向量(iv)为：`water_day_day_up`，前端应将这两个变量进行混淆处理，注意**请勿在公共网络泄露key和iv**

因为`eval()`的限制，**文档实例化**只能由后台处理，即`docIns`变量，在语句中只要使用即可，不可更改

文档生成语句来源于开源库`officegen`，详细请查阅文档[https://github.com/Ziv-Barber/officegen/tree/master/manual](https://github.com/Ziv-Barber/officegen/tree/master/manual)

我的文档里面有图片怎么办？首先将图片上传，上传接口为`http://60.174.203.118:9001/upload`，
使用`formdata`格式，名称为`img`，支持多个图片，支持文件和base64两种格式，成功后会返回图片路径url，在语句中添加`pObj.addImage(path.resolve(__dirname, url));`

``` javascript
import CryptoJS from "crypto-js";
import axios from "axios";

let imgUrl = [];
let formdata = new FormData();
formdata.append("img", file)
formdata.append("img", "data:image/png;base64,SD3SDW2...")
axios.post("http://60.174.203.118:9001/upload", formdata).then(res => {
  // {
  //   "code": 0,
  //   "msg": "上传成功",
  //   "data": "public/imgs/b64_de62cf05-9dbc-45ae-9fca-cf4590a6f637.png,public/imgs/123H.jpg"
  // }
  if (res.data.code === 0) {
    imgUrl = res.data.data.split(",");
  }
})

const sentences = `let pObj = docIns.createP();
pObj.addText('with color',{color: '000088'});
pObj = docIns.createP({align: 'center'});
pObj.addImage(path.resolve(__dirname, ${imgUrl[0]}));
pObj.addText ('Bold + link', {bold: true, link: 'https://github.com'});`;

let enc = CryptoJS.AES.encrypt(sentences, "water_frontend", {
  mode: CryptoJS.mode.CBC,
  iv: CryptoJS.enc.Utf8.parse("water_day_day_up"),
  padding: CryptoJS.pad.Pkcs7
})

axios.post("http://60.174.203.118:9001/genOffice", {
  filename: "测试文档.docx",
  sentences: enc.toString()
}).then(res => {
  // { 
  //   code: 0, 
  //   msg: "ok", 
  //   data: "http://60.174.203.118:9001/out/测试文档.docx"
  // }
})
```

