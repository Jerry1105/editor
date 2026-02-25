<template>
  <div style="border: 1px solid #ccc; margin: 20px;height: 1000px;">
    <div class="editor-toolbar">
      <Toolbar :editor="editorInstance" :defaultConfig="toolbarConfig" mode="default" />
    </div>
    <div class="editor-content">
      <Editor v-model="editorContent" :defaultConfig="editorConfig" @onCreated="handleCreated" @customPaste="customPaste"
        mode="default" />
    </div>
  </div>
</template>

<script setup>
import { ref, onBeforeUnmount } from 'vue'
import { Toolbar, Editor } from '@wangeditor/editor-for-vue'
import '@wangeditor/editor/dist/css/style.css'

// 响应式内容
const editorContent = ref('<p>可直接从 Word 复制内容粘贴到这里...</p>')
// 响应式编辑器实例
const editorInstance = ref(null)

const toolbarConfig = {/*  */
  hideToolbar: false,
}

// 统一上传图片方法
const uploadToServer = async () => {
  //模拟后端返回图片
  return "http://p15.qhimg.com/bdr/__85/t0151ad4ac41239cb58.jpg";
}

// 编辑器核心配置（包含官方 pasteHtmlHandle）
const editorConfig = {
  placeholder: '可直接从 Word 复制内容粘贴到这里...',
  autoFocus: true,
  readOnly: false,
  pasteFilterStyle: false,
  wordPasteOptions: {
    keepStyle: true, // 保留所有样式（字体、段落、表格）
    handleImage: true, // 处理 Word 中的图片（转为 base64）
    handleTable: true, // 保留表格格式
    // 自定义样式映射（确保样式兼容）
    styleMap: {
      'font-size': 'font-size',
      'color': 'color',
      'background-color': 'background-color',
      'text-align': 'text-align',
      'font-weight': 'font-weight'
    }
  },

  // 官方 HTML 粘贴处理（替代手动过滤 Word 标签）
  pasteHtmlHandle: (html) => {
    // 清理 Word 多余标签 + 过滤本地图片路径
    debugger;
    const cleanHtml = html
      .replace(/<o:p>.*?<\/o:p>/g, '')
      .replace(/<xml>.*?<\/xml>/gs, '')
      .replace(/<w:.*?>/g, '')
      .replace(/<img[^>]*src=["']file:\/\/\/[^"']*["']?[^>]*>/gi, '') // 移除本地图片标签
    return cleanHtml
  },

  MENU_CONF: {
    uploadImage: {
      async customUpload(file, insertFn) {
        const url = await uploadToServer(file)
        if (url) {
          // debugger; // 如需调试可开启，记得后续删除
          insertFn(url)
        }
      }
    }
  }
}

// 初始化编辑器实例
const handleCreated = (editor) => {
  editorInstance.value = editor
}

const hd = (tx)=>{
  const p =tx;
  
}

const customPaste = (editor, event, callback) => {
  event.preventDefault()
  const clipboardData = event.clipboardData || window.clipboardData
  if (!clipboardData) return
  // 1. 先获取粘贴的HTML内容（核心：这里可能包含Base64图片）
  const htmlContent = clipboardData.getData('text/rtf') || ''
  // 2. 获取files中的图片（部分场景有效）
  const files = Array.from(clipboardData.files || [])
  const imageFiles = files.filter(file => file.type.startsWith('image/'))
  const dt = clipboardData.items[2].getAsString(hd);
  const imageBase64List = parseRTFForImages(htmlContent);
  // 步骤1：处理HTML中的Base64图片（解决files为空的核心）
  if (htmlContent) {
    // 提取并替换HTML中的Base64图片，同时清洗冗余样式
    const { cleanHtml, base64Images } = extractBase64FromHtml(htmlContent)
    // 插入清洗后的文本内容
    editor.dangerouslyInsertHtml(cleanHtml)
    // 处理提取到的Base64图片，转为文件并插入
    if (base64Images.length > 0) {
      base64ToFiles(base64Images).forEach(file => {
        uploadAndInsertImage(file, editor)
      })
    }
  }

  // 步骤2：处理files中的图片（兼容部分场景）
  if (imageFiles.length > 0) {
    imageFiles.forEach(file => {
      uploadAndInsertImage(file, editor)
    })
  }

  callback(false)
}



async function extractImageBase64FromRTF() {
  try {
    if (!navigator.clipboard) {
      alert('浏览器不支持 Clipboard API，请使用 Chrome/Firefox 最新版');
      return;
    }

    // 1. 读取剪贴板内容，优先获取 text/rtf 项
    const items = await navigator.clipboard.read();
    let rtfContent = '';
    for (const item of items) {
      // 匹配 RTF 格式（不同浏览器标识可能略有差异）
      if (item.types.includes('text/rtf') || item.types.includes('application/rtf')) {
        const rtfBlob = await item.getType(item.types.find(t => t.includes('rtf')));
        rtfContent = await rtfBlob.text();
        break;
      }
    }

    if (!rtfContent) {
      alert('剪贴板中无 RTF 格式内容（未复制 Word 图文）');
      return;
    }

    // 2. 解析 RTF 提取图片数据（核心逻辑）
    const imageBase64List = parseRTFForImages(rtfContent);
    if (imageBase64List.length === 0) {
      alert('RTF 中未解析到图片');
      return;
    }

    // 3. 输出结果 + 预览图片
    console.log('从 RTF 解析出的图片 Base64 列表：', imageBase64List);
    alert(`成功从 RTF 中提取 ${imageBase64List.length} 张图片的 Base64 编码`);

    // 预览图片
    imageBase64List.forEach((base64, idx) => {
      const img = document.createElement('img');
      img.src = base64;
      img.style.maxWidth = '300px';
      img.style.margin = '10px';
      img.title = `第${idx+1}张图片（从 RTF 解析）`;
      document.body.appendChild(img);
    });

  } catch (error) {
    console.error('解析 RTF 图片失败：', error);
    alert('解析失败，可能原因：\n1. RTF 格式不兼容\n2. 图片编码方式特殊\n3. 无剪贴板权限');
  }
}

/**
 * 核心工具函数：解析 RTF 文本，提取图片并转为 Base64
 * @param {string} rtfText - RTF 原始文本
 * @returns {string[]} 图片的 Base64 链接列表
 */
function parseRTFForImages(rtfText) {
  const imageList = [];
  // RTF 图片标记：{\pict ...} 块，匹配核心图片数据
  const pictRegex = /{\\pict[^}]*{(\\\w+ \d+;)*([0-9A-F]+)}}/gi;
  let match;

  while ((match = pictRegex.exec(rtfText)) !== null) {
    try {
      // 提取十六进制图片数据（match[3]）
      const hexData = match[3];
      if (!hexData || hexData.length < 10) continue; // 过滤无效数据

      // 识别图片格式（从 RTF 标记中提取）
      const picTypeMatch = match[0].match(/\\pngblip|\\jpegblip|\\gifblip/);
      let mimeType = 'image/png'; // 默认 PNG
      if (picTypeMatch) {
        const type = picTypeMatch[0].replace('\\', '').replace('blip', '');
        mimeType = `image/${type}`;
      }

      // 十六进制转 Uint8Array
      const uint8Array = hexToUint8Array(hexData);
      // Uint8Array 转 Blob
      const blob = new Blob([uint8Array], { type: mimeType });
      // Blob 转 Base64
      const base64 = new Promise((resolve) => {
        const reader = new FileReader();
        reader.onloadend = () => resolve(reader.result);
        reader.readAsDataURL(blob);
      });

      imageList.push(base64);
    } catch (e) {
      console.warn('单张图片解析失败：', e);
      continue;
    }
  }

  // 处理 Promise 并返回 Base64 列表（同步转异步兼容）
  return Promise.all(imageList);
}

/**
 * 辅助函数：十六进制字符串转 Uint8Array
 * @param {string} hex - 十六进制字符串
 * @returns {Uint8Array} 二进制数组
 */
function hexToUint8Array(hex) {
  const len = hex.length;
  const arr = new Uint8Array(len / 2);
  for (let i = 0; i < len; i += 2) {
    arr[i / 2] = parseInt(hex.substr(i, 2), 16);
  }
  return arr;
}

const extractBase64FromHtml = (html) => {
  if (!html) return { cleanHtml: '', base64Images: [] }

  // 1. 清洗Word冗余样式
  let cleanHtml = html

  // 2. 提取所有Base64图片的src
  const base64Reg = /<img[^>]+src="(data:image\/[^"]+)"/g
  const base64Images = []
  let match
  while ((match = base64Reg.exec(cleanHtml)) !== null) {
    base64Images.push(match[1])
    // 移除HTML中的原图片标签（后续统一插入）
    cleanHtml = cleanHtml.replace(match[0], '')
  }

  return { cleanHtml, base64Images }
}

// 工具函数2：Base64转File对象
const base64ToFiles = (base64List) => {
  return base64List.map((base64, index) => {
    const [type, data] = base64.split(',')
    const mime = type.match(/:(.*?);/)[1]
    const bytes = atob(data)
    let n = bytes.length
    const u8arr = new Uint8Array(n)
    while (n--) {
      u8arr[n] = bytes.charCodeAt(n)
    }
    return new File([u8arr], `word-image-${index}.${mime.split('/')[1]}`, { type: mime })
  })
}

// 工具函数3：上传图片并插入编辑器
const uploadAndInsertImage = (file, editor) => {
  editor.getMenuConfig('uploadImage').customUpload(file, (imgUrl) => {
    editor.insertText(imgUrl)
  })
}

// 销毁编辑器
onBeforeUnmount(() => {
  if (editorInstance.value) {
    editorInstance.value.destroy()
    editorInstance.value = null
  }
})
</script>

<style scoped>
.editor-toolbar {
  border-bottom: 1px solid #e8e8e8;
  overflow: initial !important;
  height: auto !important;
}

.editor-content {
  height: 1000px;
  overflow-y: auto;
}

:deep(.w-e-toolbar) {
  display: flex !important;
  flex-wrap: wrap;
  visibility: visible !important;
  opacity: 1 !important;
  border: none !important;
  padding: 5px !important;
  background: #fff !important;
}

:deep(.w-e-toolbar .w-e-menu) {
  display: inline-flex !important;
  align-items: center;
  margin: 0 2px !important;
  padding: 4px 8px !important;
  vertical-align: middle !important;
}

:deep(.w-e-toolbar .w-e-menu:hover) {
  background: #f5f5f5 !important;
  border-radius: 4px !important;
}
</style>