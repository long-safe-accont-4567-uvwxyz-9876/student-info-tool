import './style.css'
import * as XLSX from 'xlsx'
import { Document, Packer, Paragraph, Table, TableRow, TableCell, WidthType, AlignmentType, ImageRun, BorderStyle } from 'docx'
import { saveAs } from 'file-saver'

let students = JSON.parse(localStorage.getItem('students') || '[]')
let editingIndex = -1

function render() {
  const app = document.getElementById('app')
  app.innerHTML = `
    <div class="container">
      <header>
        <h1>🎓 学生信息生成工具</h1>
        <p class="subtitle">输入姓名、学号、照片，一键生成 Excel 表格和 Word 文档</p>
      </header>

      <section class="input-section card">
        <h2>📋 录入信息</h2>
        <div class="form-grid">
          <div class="form-group">
            <label for="nameInput">姓名</label>
            <input type="text" id="nameInput" placeholder="请输入姓名" value="">
          </div>
          <div class="form-group">
            <label for="idInput">学号</label>
            <input type="text" id="idInput" placeholder="请输入学号" value="">
          </div>
          <div class="form-group">
            <label for="photoInput">照片</label>
            <input type="file" id="photoInput" accept="image/*" capture="environment">
          </div>
        </div>
        <div class="photo-preview" id="photoPreview"></div>
        <div class="form-actions">
          <button id="addBtn" class="btn btn-primary">➕ 添加</button>
          <button id="clearBtn" class="btn btn-secondary">🗑️ 清空</button>
        </div>
      </section>

      <section class="list-section card">
        <div class="list-header">
          <h2>📊 已录入 (${students.length} 人)</h2>
          <div class="export-actions">
            <button id="exportExcelBtn" class="btn btn-success" ${students.length === 0 ? 'disabled' : ''}>📥 导出 Excel</button>
            <button id="exportWordBtn" class="btn btn-success" ${students.length === 0 ? 'disabled' : ''}>📄 导出 Word</button>
          </div>
        </div>
        
        ${students.length === 0 ? `
          <div class="empty-state">
            <div class="empty-icon">📝</div>
            <p>还没有录入学生信息哦～</p>
            <p class="empty-hint">在上方填写信息后点击"添加"按钮</p>
          </div>
        ` : `
          <div class="table-wrapper">
            <table class="data-table">
              <thead>
                <tr>
                  <th style="width: 60px">序号</th>
                  <th>照片</th>
                  <th>姓名</th>
                  <th>学号</th>
                  <th style="width: 120px">操作</th>
                </tr>
              </thead>
              <tbody>
                ${students.map((s, i) => `
                  <tr data-index="${i}">
                    <td>${i + 1}</td>
                    <td><img src="${s.photo}" alt="照片" class="table-photo"></td>
                    <td>${s.name}</td>
                    <td>${s.id}</td>
                    <td>
                      <button class="btn-icon edit-btn" data-index="${i}" title="编辑">✏️</button>
                      <button class="btn-icon delete-btn" data-index="${i}" title="删除">🗑️</button>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        `}
      </section>

      <footer>
        <p>💚 本地运行，数据不上传服务器 | 自动保存到浏览器</p>
      </footer>
    </div>
  `

  bindEvents()
}

function bindEvents() {
  const nameInput = document.getElementById('nameInput')
  const idInput = document.getElementById('idInput')
  const photoInput = document.getElementById('photoInput')
  const photoPreview = document.getElementById('photoPreview')
  const addBtn = document.getElementById('addBtn')
  const clearBtn = document.getElementById('clearBtn')

  photoInput?.addEventListener('change', (e) => {
    const file = e.target.files[0]
    if (file) {
      const reader = new FileReader()
      reader.onload = (ev) => {
        photoPreview.innerHTML = `<img src="${ev.target.result}" alt="预览">`
      }
      reader.readAsDataURL(file)
    }
  })

  addBtn?.addEventListener('click', async () => {
    const name = nameInput.value.trim()
    const id = idInput.value.trim()
    const file = photoInput.files[0]

    if (!name || !id) {
      alert('请填写姓名和学号～')
      return
    }

    let photo = ''
    if (file) {
      photo = await readFileAsDataURL(file)
    } else if (editingIndex >= 0) {
      photo = students[editingIndex].photo
    }

    if (editingIndex >= 0) {
      students[editingIndex] = { name, id, photo }
      editingIndex = -1
      addBtn.textContent = '➕ 添加'
    } else {
      students.push({ name, id, photo })
    }

    saveStudents()
    clearForm()
    render()
  })

  clearBtn?.addEventListener('click', () => {
    if (confirm('确定要清空所有数据吗？此操作不可恢复！')) {
      students = []
      saveStudents()
      clearForm()
      render()
    }
  })

  document.querySelectorAll('.edit-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = parseInt(btn.dataset.index)
      const s = students[idx]
      nameInput.value = s.name
      idInput.value = s.id
      if (s.photo) {
        photoPreview.innerHTML = `<img src="${s.photo}" alt="预览">`
      }
      editingIndex = idx
      addBtn.textContent = '💾 保存修改'
    })
  })

  document.querySelectorAll('.delete-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = parseInt(btn.dataset.index)
      if (confirm(`确定要删除 ${students[idx].name} 吗？`)) {
        students.splice(idx, 1)
        saveStudents()
        render()
      }
    })
  })

  document.getElementById('exportExcelBtn')?.addEventListener('click', exportExcel)
  document.getElementById('exportWordBtn')?.addEventListener('click', exportWord)
}

function clearForm() {
  document.getElementById('nameInput').value = ''
  document.getElementById('idInput').value = ''
  document.getElementById('photoInput').value = ''
  document.getElementById('photoPreview').innerHTML = ''
  editingIndex = -1
  document.getElementById('addBtn').textContent = '➕ 添加'
}

function saveStudents() {
  localStorage.setItem('students', JSON.stringify(students))
}

function readFileAsDataURL(file) {
  return new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = (e) => resolve(e.target.result)
    reader.readAsDataURL(file)
  })
}

function dataURLtoUint8Array(dataURL) {
  const base64 = dataURL.split(',')[1]
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i)
  }
  return bytes
}

function exportExcel() {
  const data = students.map((s, i) => ({
    '序号': i + 1,
    '姓名': s.name,
    '学号': s.id,
  }))

  const ws = XLSX.utils.json_to_sheet(data)
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, '学生名单')

  ws['!cols'] = [{ wch: 8 }, { wch: 15 }, { wch: 15 }]

  XLSX.writeFile(wb, `学生名单_${new Date().toLocaleDateString()}.xlsx`)
}

async function exportWord() {
  const tableRows = [
    new TableRow({
      children: [
        new TableCell({
          children: [new Paragraph({ text: '序号', bold: true, alignment: AlignmentType.CENTER })],
          width: { size: 15, type: WidthType.PERCENTAGE }
        }),
        new TableCell({
          children: [new Paragraph({ text: '照片', bold: true, alignment: AlignmentType.CENTER })],
          width: { size: 25, type: WidthType.PERCENTAGE }
        }),
        new TableCell({
          children: [new Paragraph({ text: '姓名', bold: true, alignment: AlignmentType.CENTER })],
          width: { size: 30, type: WidthType.PERCENTAGE }
        }),
        new TableCell({
          children: [new Paragraph({ text: '学号', bold: true, alignment: AlignmentType.CENTER })],
          width: { size: 30, type: WidthType.PERCENTAGE }
        }),
      ]
    })
  ]

  for (let i = 0; i < students.length; i++) {
    const s = students[i]
    const cells = [
      new TableCell({
        children: [new Paragraph({ text: String(i + 1), alignment: AlignmentType.CENTER })]
      })
    ]

    if (s.photo) {
      const imageData = dataURLtoUint8Array(s.photo)
      const imageExtension = s.photo.includes('image/png') ? 'png' : 'jpg'
      cells.push(new TableCell({
        children: [new Paragraph({
          children: [new ImageRun({
            data: imageData,
            transformation: { width: 80, height: 80 },
            type: imageExtension === 'png' ? 'png' : 'jpg'
          })],
          alignment: AlignmentType.CENTER
        })]
      }))
    } else {
      cells.push(new TableCell({
        children: [new Paragraph({ text: '无照片', alignment: AlignmentType.CENTER })]
      }))
    }

    cells.push(
      new TableCell({
        children: [new Paragraph({ text: s.name, alignment: AlignmentType.CENTER })]
      }),
      new TableCell({
        children: [new Paragraph({ text: s.id, alignment: AlignmentType.CENTER })]
      })
    )

    tableRows.push(new TableRow({ children: cells }))
  }

  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          text: '学生信息表',
          heading: 'Heading1',
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 }
        }),
        new Table({
          rows: tableRows,
          width: { size: 100, type: WidthType.PERCENTAGE }
        })
      ]
    }]
  })

  const blob = await Packer.toBlob(doc)
  saveAs(blob, `学生名单_${new Date().toLocaleDateString()}.docx`)
}

render()
