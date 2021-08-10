const Koa = require("koa");
const Router = require("koa-router");
const KoaStatic = require("koa-static");
const KoaBody = require("koa-body");
const Cors = require("koa2-cors");
const path = require("path");
const fs = require("fs");
const officegen  = require("officegen-wt");
const CryptoJS = require("crypto-js");
const { v4: uuidv4 } = require('uuid');
const app = new Koa();
const User = new Router();

app.use(KoaStatic(path.resolve(__dirname, "public")));
app.use(Cors());
app.use(KoaBody({
  multipart: true,
  formLimit: "100mb",
  jsonLimit: "100mb",
  textLimit: "100mb",
  enableTypes: ['json', 'form', 'text'],
  formidable: {
    maxFieldsSize: 100 * 1024 * 1024 // 10M
  }
}))

User.get("/", async ctx => {
  ctx.body = {
    code: 0,
    msg: "ok",
    data: "请求成功"
  };
});

function isArray(data) {
  return Object.prototype.toString.call(data) === "[object Array]";
}

function saveFileFromBase64(data) {
  if (!data) {
    return
  }
  const st = data.indexOf("/");
  const ed = data.indexOf(";");
  const suff = "." + data.slice(st + 1, ed);
  const base64 = data.replace(/^data:image\/\w+;base64,/, "");
  const fileName = "b64_" + uuidv4() + suff;
  const path = "public/imgs/" + fileName;
  const dataBuffer = Buffer.from(base64, "base64");
  fs.writeFileSync(path, dataBuffer, err => {
    if(err){
      console.log("base64保存失败:" + err);
    }
  })
  removeFile("./" + path)
  return path;
}

function removeFile(path, delay = 30000) {
  setTimeout((path) => {
    if (isArray(path)) {
      for (const file of path) {
        fs.unlink(file, (err) => {
          if(err){
            console.log("删除失败:" + err)
          }
        })
      }
    } else {
      fs.unlink(path, (err) => {
        if(err){
          console.log("删除失败:" + err)
        }
      })
    }
  }, delay, path);
}

User.post("/upload", async ctx => {
  let results = [];
  if (ctx.request.body.img) {
    if (isArray(ctx.request.body.img)) {
      for (const imgStr of ctx.request.body.img) {
        if (imgStr) {
          results.push(saveFileFromBase64(imgStr))
        }
      }
    } else {
      results.push(saveFileFromBase64(ctx.request.body.img))
    }
  }
  if (ctx.request.files.img) {
    let files, paths = [];
    if (isArray(ctx.request.files.img)) {
      files = ctx.request.files.img;
    } else {
      files = [ctx.request.files.img];
    }
    for (const file of files) {
      const reader = fs.createReadStream(file.path);
      let filepath = path.join(__dirname, "public/imgs/") + `${file.name}`;
      results.push("public/imgs/" + file.name)
      paths.push("./public/imgs/" + file.name);
      const upStream = fs.createWriteStream(filepath);
      reader.pipe(upStream);
    }
    removeFile(paths)
  }
  return ctx.body = {
    code: 0,
    msg: "上传成功",
    data: results.toString()
  }
})

User.post("/gendocx", async ctx => {
  const body = ctx.request.body;
  const data = body.data;
  const month = body.month;
  const year = body.year;
  const showDate = body.showDate;
  const fontFace = "Microsoft Yahei";
  let docx = officegen('docx')
  let pObj = docx.createP({
    align: "center"
  })

  pObj.addText(`信阳市${year}年${month}月水情月报`, {
    font_size: 22
  })
  pObj.addLineBreak();
  pObj.addLineBreak();
  pObj = docx.createP()
  pObj.addText(`信阳水文水情处                                                                                    ${showDate}`, {
    font_size: 12
  })
  pObj.addLineBreak();
  pObj.addLineBreak();
  pObj = docx.createP()
  pObj.addText('一、雨情', {
    color: "0080ff",
    bold: true,
    font_face: fontFace,
    font_size: 16
  })
  pObj.addLineBreak();
  pObj = docx.createP({
    indentLeft: 1
  })
  pObj.addText('1、降水量', {
    color: "0e25ff",
    font_face: fontFace,
    font_size: 14
  })
  pObj.addLineBreak();

  if (data.rainms) {
    const rainArr = data.rainms.split("<br>");
    for (let i = 0; i < rainArr.length; i++) {
      let pStyle = {
        indentLeft: 1,
        indentFirstLine: 2
      }
      if (i > 0) {
        pStyle.lineSpacing = 1.5
      }
      PObj = docx.createP(pStyle);
      PObj.addText(rainArr[i], {font_size: 12,font_face: fontFace})
    }
  }
  docx.putPageBreak();
  let rainTable = [
    [{
      val: "区 市",
      opts: {
        cellColWidth: 900,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: month + "月",
      opts: {
        cellColWidth: 900,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "历年同期(mm)",
      opts: {
        cellColWidth: 1400,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "历年同期比较(mm)",
      opts: {
        cellColWidth: 1800,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "去年同期(mm)",
      opts: {
        cellColWidth: 1400,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "去年同期比较(mm)",
      opts: {
        cellColWidth: 1800,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    }]
  ]
  
  var tableStyle = {
    sz: 18,
    tableColor: "ada",
    tableAlign: "center",
    indent: 150,
    borders: true, // default is false. if true, default border size is 4
    borderSize: 1, // To use this option, the 'borders' must set as true, default is 4
    // columns: [{ width: 400 }, { width: 400 }, { width: 800 }], // Table logical columns
  }
  if (data.rainData) {
    const rdata = JSON.parse(data.rainData);
    rdata.forEach( item => {
      rainTable.push([item.ADDVNM, item.RAIN, item.CNTQRAIN, item.CNTQBJ, item.LASTRAIN, item.LASTBJ,])
    })
  }
  docx.createTable (rainTable, tableStyle);
  pObj = docx.createP({
    align: "center"
  })
  pObj.addText(`表1：信阳市${month}月平均降水量与历年同期比较表`, {
    font_size: 12,
    font_face: "仿宋",
    bold: true
  })
  pObj = docx.createP({
    align: "center"
  })
  pObj.addImage(path.resolve(__dirname, `public/imgs/${body.pics[0]}`), {cx: 570, cy: 360});
  pObj = docx.createP({
    align: "center"
  })
  pObj.addText(`图1：信阳市${month}月平均降水量与历年同期比较图`, {
    font_size: 12,
    font_face: "仿宋",
    bold: true
  })
  docx.putPageBreak();
  pObj = docx.createP({
    indentLeft: 1
  })
  pObj.addText('2、降水空间分布', {
    color: "0e25ff",
    font_face: fontFace,
    font_size: 14
  })
  pObj.addLineBreak();
  PObj = docx.createP({
    indentLeft: 1,
    lineSpacing: 1.5,
    indentFirstLine: 2
  });
  PObj.addText(data.rainkjms, {font_size: 12,font_face: fontFace});
  pObj = docx.createP({
    indentLeft: 1
  })
  pObj.addText('3、主要降水过程', {
    color: "0e25ff",
    font_face: fontFace,
    font_size: 14
  })
  pObj.addLineBreak();
  PObj = docx.createP({
    indentLeft: 1,
    lineSpacing: 1.5,
    indentFirstLine: 2
  });
  PObj.addText(data.raingcms, {font_size: 12,font_face: fontFace})
  docx.putPageBreak();
  pObj = docx.createP()
  pObj.addText('二、河道水情', {
    color: "0080ff",
    bold: true,
    font_face: fontFace,
    font_size: 16
  })
  if (data.hdsqms) {
    const rainArr = data.hdsqms.split("<br>");
    for (let i = 0; i < rainArr.length; i++) {
      let pStyle = {
        indentLeft: 1,
        indentFirstLine: 2
      }
      if (i > 0) {
        pStyle.lineSpacing = 1.5
      }
      PObj = docx.createP(pStyle);
      PObj.addText(rainArr[i], {font_size: 12,font_face: fontFace})
    }
  }
  pObj.addLineBreak();
  rainTable = [
    [{
      val: "站名",
      opts: {
        cellColWidth: 800,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val:  "水位(m)",
      opts: {
        cellColWidth: 1000,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "流量(m³/s)",
      opts: {
        cellColWidth: 1200,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "水势",
      opts: {
        cellColWidth: 800,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "月均流量",
      opts: {
        cellColWidth: 1200,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "常年同期流量",
      opts: {
        cellColWidth: 1800,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "常年同期比较",
      opts: {
        cellColWidth: 1600,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    }]
  ]
  if (data.hdsqData) {
    const rdata = JSON.parse(data.hdsqData);
    rdata.forEach( item => {
      rainTable.push([item.STNM, item.Z, item.Q, item.WPTN, item.MYAVQ, item.CNTQMYAVQ, item.CNTQBJ,])
    })
  }
  docx.createTable (rainTable, tableStyle);
  pObj = docx.createP({
    align: "center"
  })
  pObj.addText(`表2：信阳市${month}月河道水情与常年同期比较表`, {
    font_size: 12,
    font_face: "仿宋",
    bold: true
  })
  docx.putPageBreak();
  pObj = docx.createP()
  pObj.addText('三、水库蓄水', {
    color: "0080ff",
    font_face: fontFace,
    bold: true,
    font_size: 16
  })
  if (data.skxsms) {
    const rainArr = data.skxsms.split("<br>");
    for (let i = 0; i < rainArr.length; i++) {
      let pStyle = {
        indentLeft: 1,
        indentFirstLine: 2
      }
      if (i > 0) {
        pStyle.lineSpacing = 1.5
      }
      PObj = docx.createP(pStyle);
      PObj.addText(rainArr[i], {font_size: 12,font_face: fontFace})
    }
  }
  pObj.addLineBreak();
  rainTable = [
    [{
      val: "库名",
      opts: {
        cellColWidth: 1300,
        vMerge: 'restart',
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val:  "水位",
      opts: {
        cellColWidth: 800,
        vMerge: 'restart',
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: month + "月",
      opts: {
        cellColWidth: 3200,
        b:true,
        gridSpan: 3,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "常年同期",
      opts: {
        cellColWidth: 2200,
        b:true,
        gridSpan: 2,
        shd: {
          fill: "eaeaea",
        }
      }
    }],
    [{
      val: "",
      opts: {
        cellColWidth: 1200,
        vMerge: 'blank'
      }
    },{
      val: "",
      opts: {
        cellColWidth: 800,
        vMerge: 'blank'
      }
    },{
      val: "开始蓄水量",
      opts: {
        cellColWidth: 1300,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val:  "结束蓄水量",
      opts: {
        cellColWidth: 1300,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "比较",
      opts: {
        cellColWidth: 1000,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "蓄水量",
      opts: {
        cellColWidth: 1000,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    },{
      val: "蓄水量比较",
      opts: {
        cellColWidth: 1200,
        b:true,
        shd: {
          fill: "eaeaea",
        }
      }
    }]
  ]
  if (data.skData) {
    const rdata = JSON.parse(data.skData);
    rdata.forEach( item => {
      rainTable.push([item.STNM, item.Z, item.WBG, item.WEND, item.WBJ, item.CNTQW, item.CNTQWBJ,])
    })
  }
  docx.createTable (rainTable, tableStyle);
  pObj.addLineBreak();
  pObj = docx.createP({
    align: "center"
  })
  pObj.addText(`表3：信阳市${month}月大中型水库水情统计表`, {
    font_size: 12,
    font_face: "仿宋",
    bold: true
  })

  docx.putPageBreak();
  pObj = docx.createP({
    align: "center"
  })
  pObj.addImage(path.resolve(__dirname, `public/imgs/${body.pics[1]}`), {cx: 570, cy: 360});
  pObj = docx.createP({
    align: "center"
  })
  pObj.addText(`图2：信阳市${month}月大中型水库蓄水量与常年同期比较图`, {
    font_size: 12,
    font_face: "仿宋",
    bold: true
  })
  pObj.addLineBreak();
  pObj = docx.createP()
  pObj.addText('四、墒情', {
    color: "0080ff",
    font_face: fontFace,
    bold: true,
    font_size: 16
  })
  pObj.addLineBreak();
  if (data.sqms) {
    const rainArr = data.sqms.split("<br>");
    for (let i = 0; i < rainArr.length; i++) {
      let pStyle = {
        indentLeft: 1,
        indentFirstLine: 2
      }
      if (i > 0) {
        pStyle.lineSpacing = 1.5
      }
      PObj = docx.createP(pStyle);
      PObj.addText(rainArr[i], {font_size: 12,font_face: fontFace})
    }
  }

  const filename = body.filename ? body.filename : uuidv4() + ".docx";
  const filepath = path.resolve(__dirname, `public/out/${filename}`);
  let out = fs.createWriteStream(filepath);
  await docx.generate(out);
  ctx.body = {
    code : 0,
    msg: 'ok',
    data: `${ctx.origin}/out/${filename}`
  }
  removeFile(`./public/out/${filename}`)
})

User.post("/sxxdoc", async ctx => {
  let { body } = ctx.request,
      { page, elements, filename } = body,
      publicPath = 'public/imgs/';
  elements = JSON.parse(elements)
  if (!elements) {
    return console.error('无数据')
  }
  let docx = officegen(page), pObj
  elements.map(element => {
    let { type, option } = element
    switch (type) {
      case 'createP':
        pObj = docx.createP(option)
        break;
      case 'addImage':
        let { type = 'file', src = '' } = option
        if (type == 'file') {
          pObj.addImage(path.resolve(__dirname, publicPath + src), option.option)
        } else {
          //保存图片
          //过滤data:URL
          // console.log('option', option)
          const imgName = saveFileFromBase64(src)
          pObj.addImage(path.resolve(__dirname, imgName), option.option)
        }
        break;
      case 'addLineBreak':
        pObj.addLineBreak()
        break;
      case 'putPageBreak':
        docx.putPageBreak()
        break;
      case 'addText':
        pObj.addText(option.text, option.option)
        break;
      case '':
        break;
      default:
        break;
    }
  })
  filename = filename || uuidv4() + ".docx";
  const filepath = path.resolve(__dirname, `public/out/${filename}`);
  let out = fs.createWriteStream(filepath);
  await docx.generate(out);
  ctx.body = {
    code: 0,
    msg: 'ok',
    data: `${ctx.origin}/out/${filename}`
  }
  removeFile(`./public/out/${filename}`);
})

User.post("/genOffice", async ctx => {
  const body = ctx.request.body;
  let sentences = CryptoJS.AES.decrypt(body.sentences, "water_frontend", {
    mode: CryptoJS.mode.CBC,
    iv: CryptoJS.enc.Utf8.parse("water_day_day_up"),
    padding: CryptoJS.pad.Pkcs7
  });
  let docIns, suff;
  if (body.docType === "ppt" || body.docType === "pptx") {
    docIns = officegen('pptx');
    suff = ".pptx";
  } else if (body.docType === "excel" || body.docType === "xls" || body.docType === "xlsx") {
    docIns = officegen('xlsx');
    suff = ".xlsx";
  } else {
    docIns = officegen('docx');
    suff = ".docx";
  }
  let statement = sentences.toString(CryptoJS.enc.Utf8);
  eval(statement);
  const filename = body.filename ? body.filename : uuidv4() + suff;
  const filepath = path.resolve(__dirname, `public/out/${filename}`);
  let out = fs.createWriteStream(filepath);
  await docIns.generate(out);
  ctx.body = {
    code : 0,
    msg: 'ok',
    data: `${ctx.origin}/out/${filename}`
  }
  removeFile(`./public/out/${filename}`);
})

app.use(User.routes()).use(User.allowedMethods());
app.listen(9001);