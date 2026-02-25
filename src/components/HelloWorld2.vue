<template>
  <div class="tiptap-editor">
    <!-- Tiptap 编辑器容器 -->
    <editor-content :editor="editor" class="editor-content" />
    <!-- 模拟上传状态 -->
    <div v-if="uploading" class="upload-tip">图片上传中...</div>
  </div>
</template>

<script setup>
import { ref, onUnmounted } from 'vue'
import { EditorContent, useEditor } from '@tiptap/vue-3'
import StarterKit from '@tiptap/starter-kit'
import Image from '@tiptap/extension-image'

// 上传状态
const uploading = ref(false)
// 自定义 Image 扩展（支持图片上传）
const CustomImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      src: {
        default: '',
      },
      alt: {
        default: null,
      },
      title: {
        default: null,
      },
    }
  },
})

// 初始化编辑器
let editor = useEditor({
  extensions: [
    StarterKit.configure({
      // 启用基础功能：标题、列表、表格等
      heading: { levels: [1, 2, 3] }
    }),
    CustomImage
  ],
  content: '<p>粘贴 Word 内容试试～</p>',
  // 核心：拦截粘贴事件
  onPaste: async (event) => {
    const clipboardData = event.clipboardData
    if (!clipboardData) return

    // 1. 获取剪贴板中的 HTML（Word 粘贴的核心是这个）
    const html = clipboardData.getData('text/html')
    if (!html) return

    // 阻止默认粘贴（避免 Tiptap 直接插入原始 Word 垃圾代码）
    event.preventDefault()

    uploading.value = true

    try {
      // 2. 处理 HTML：清理 Word 冗余样式，提取图片
      const processedHtml = await processWordHtml(html, clipboardData)

      // 3. 将处理后的 HTML 插入编辑器
      editor.commands.setContent(processedHtml, false)
    } catch (err) {
      console.error('处理 Word 粘贴失败：', err)
      editor.commands.pasteHTML(html) // 失败时回退到原始 HTML
    } finally {
      uploading.value = false
    }
  },
})

// 核心函数：处理 Word 粘贴的 HTML
async function processWordHtml(html, clipboardData) {
  // 步骤1：清理 Word 自带的冗余样式（保留核心格式）
  let cleanHtml = html
    // 移除 Word 命名空间和冗余标签
    .replace(/<xml[^>]*>[\s\S]*?<\/xml>/gi, '')
    .replace(/<o:p>[\s\S]*?<\/o:p>/gi, '')
    .replace(/class="Mso[^"]*"/gi, '')
    // 简化样式：保留粗体、斜体、下划线，移除其他冗余样式
    .replace(/style="[^"]*"/gi, (style) => {
      const keepStyles = ['font-weight', 'font-style', 'text-decoration']
      let newStyle = ''
      keepStyles.forEach((key) => {
        const match = style.match(new RegExp(`${key}:[^;]*`))
        if (match) newStyle += `${match[0]};`
      })
      return newStyle ? `style="${newStyle}"` : ''
    })

  // 步骤2：处理图片（提取剪贴板中的图片文件并上传）
  const files = Array.from(clipboardData.files || [])
  const imageFiles = files.filter(file => file.type.startsWith('image/'))

  if (imageFiles.length) {
    // 模拟图片上传（替换为你的真实上传接口）
    const uploadPromises = imageFiles.map(async (file) => {
      // 真实场景：调用后端接口上传文件，返回在线链接
      // const res = await fetch('/api/upload', { method: 'POST', body: new FormData().append('file', file) })
      // const { url } = await res.json()
      
      // 模拟上传：转为 Base64（仅演示，生产环境用真实 URL）
      const base64 = await fileToBase64(file)
      return base64
    })

    const imageUrls = await Promise.all(uploadPromises)
    
    // 将 HTML 中的图片占位符替换为上传后的链接
    cleanHtml = cleanHtml.replace(/<img[^>]*src="[^"]*"[^>]*>/gi, (imgTag, index) => {
      if (imageUrls[index]) {
        return `<img src="${imageUrls[index]}" alt="Word 图片" />`
      }
      return imgTag
    })
  }

  return cleanHtml
}

// 辅助函数：文件转 Base64（模拟上传）
function fileToBase64(file) {
  return new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = (e) => resolve(e.target?.result)
    reader.readAsDataURL(file)
  })
}

// 销毁编辑器
onUnmounted(() => {
  editor.value?.destroy()
})
</script>

<style scoped>
.tiptap-editor {
  border: 1px solid #e5e7eb;
  border-radius: 4px;
}
.editor-content {
  min-height: 400px;
  padding: 16px;
}
.upload-tip {
  padding: 8px 16px;
  color: #666;
  background: #f5f5f5;
}
</style>