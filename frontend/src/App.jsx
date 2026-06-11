import { useState, useRef } from 'react'
import './App.css'

function App() {
  const [selectedFile, setSelectedFile] = useState(null)
  const [parsedData, setParsedData] = useState(null)
  const [isProcessing, setIsProcessing] = useState(false)
  const [progress, setProgress] = useState(0)
  const [error, setError] = useState(null)
  const [success, setSuccess] = useState(null)
  const fileInputRef = useRef(null)

  const handleFileSelect = (e) => {
    const file = e.target.files[0]
    if (file) {
      if (!file.name.endsWith('.docx')) {
        setError('请选择.docx格式的Word文档')
        return
      }
      setSelectedFile(file)
      setError(null)
      setSuccess(null)
    }
  }

  const handleDragOver = (e) => {
    e.preventDefault()
    e.currentTarget.classList.add('dragover')
  }

  const handleDragLeave = (e) => {
    e.preventDefault()
    e.currentTarget.classList.remove('dragover')
  }

  const handleDrop = (e) => {
    e.preventDefault()
    e.currentTarget.classList.remove('dragover')
    
    const file = e.dataTransfer.files[0]
    if (file) {
      if (!file.name.endsWith('.docx')) {
        setError('请选择.docx格式的Word文档')
        return
      }
      setSelectedFile(file)
      setError(null)
      setSuccess(null)
    }
  }

  const parseDocument = async () => {
    if (!selectedFile) return

    setIsProcessing(true)
    setProgress(0)
    setError(null)
    setParsedData(null)

    try {
      const formData = new FormData()
      formData.append('file', selectedFile)

      const response = await fetch('/api/WordToExcel/parse', {
        method: 'POST',
        body: formData
      })

      setProgress(50)

      if (!response.ok) {
        const errorData = await response.json()
        throw new Error(errorData.message || '解析失败')
      }

      const data = await response.json()
      setParsedData(data)
      setProgress(100)
      setSuccess(`解析成功！共找到 ${data.excelRows.length} 条数据`)
    } catch (err) {
      setError(err.message)
    } finally {
      setIsProcessing(false)
    }
  }

  const exportToExcel = async () => {
    if (!parsedData) return

    setIsProcessing(true)
    setProgress(0)
    setError(null)

    try {
      const response = await fetch('/api/WordToExcel/export', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          fileName: selectedFile.name,
          rows: parsedData.excelRows
        })
      })

      setProgress(50)

      if (!response.ok) {
        const errorData = await response.json()
        throw new Error(errorData.message || '导出失败')
      }

      const blob = await response.blob()
      const url = window.URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `${selectedFile.name.replace('.docx', '')}.xlsx`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      window.URL.revokeObjectURL(url)

      setProgress(100)
      setSuccess('导出成功！')
    } catch (err) {
      setError(err.message)
    } finally {
      setIsProcessing(false)
    }
  }

  const parseAndExport = async () => {
    if (!selectedFile) return

    setIsProcessing(true)
    setProgress(0)
    setError(null)
    setParsedData(null)

    try {
      const formData = new FormData()
      formData.append('file', selectedFile)

      const response = await fetch('/api/WordToExcel/parse-and-export', {
        method: 'POST',
        body: formData
      })

      setProgress(70)

      if (!response.ok) {
        const errorData = await response.json()
        throw new Error(errorData.message || '解析并导出失败')
      }

      const blob = await response.blob()
      const url = window.URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `${selectedFile.name.replace('.docx', '')}.xlsx`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      window.URL.revokeObjectURL(url)

      setProgress(100)
      setSuccess('解析并导出成功！')
    } catch (err) {
      setError(err.message)
    } finally {
      setIsProcessing(false)
    }
  }

  const TreeView = ({ nodes }) => {
    return (
      <div className="tree-view">
        {nodes.map((node, index) => (
          <div key={index} className="tree-item">
            <div className="tree-title">
              {'└─'.repeat(node.level - 1)}{node.title}
            </div>
            {node.content && (
              <div className="tree-content">{node.content}</div>
            )}
            {node.children && node.children.length > 0 && (
              <div className="tree-children">
                <TreeView nodes={node.children} />
              </div>
            )}
          </div>
        ))}
      </div>
    )
  }

  return (
    <div className="container">
      <div className="header">
        <h1>📄 Word多级标题提取工具</h1>
        <p>上传Word文档，自动提取多级标题内容并导出为Excel表格</p>
      </div>

      <div className="card">
        <div
          className="upload-area"
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          onClick={() => fileInputRef.current?.click()}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".docx"
            onChange={handleFileSelect}
          />
          <div className="upload-icon">📁</div>
          <div className="upload-text">
            {selectedFile ? selectedFile.name : '点击或拖拽上传Word文档'}
          </div>
          <div className="upload-hint">
            支持 .docx 格式，最大10MB
          </div>
        </div>

        {selectedFile && (
          <div className="action-buttons">
            <button
              className="btn btn-primary"
              onClick={parseDocument}
              disabled={isProcessing}
            >
              {isProcessing ? '解析中...' : '解析文档'}
            </button>
            <button
              className="btn btn-primary"
              onClick={parseAndExport}
              disabled={isProcessing}
            >
              {isProcessing ? '导出中...' : '直接导出Excel'}
            </button>
            <button
              className="btn btn-secondary"
              onClick={() => {
                setSelectedFile(null)
                setParsedData(null)
                setError(null)
                setSuccess(null)
              }}
            >
              重新选择
            </button>
          </div>
        )}

        {isProcessing && (
          <div className="progress-bar">
            <div
              className="progress-bar-fill"
              style={{ width: `${progress}%` }}
            />
          </div>
        )}
      </div>

      {error && <div className="error-message">❌ {error}</div>}
      {success && <div className="success-message">✅ {success}</div>}

      <div className={`card result-section ${parsedData ? 'show' : ''}`}>
        <h2 className="section-title">📊 解析结果预览</h2>
        
        {parsedData && parsedData.excelRows && parsedData.excelRows.length > 0 ? (
          <>
            <div className="table-container">
              <table>
                <thead>
                  <tr>
                    <th>一级标题</th>
                    <th>二级标题</th>
                    <th>三级标题</th>
                    <th>四级标题</th>
                    <th>五级标题</th>
                    <th>六级标题</th>
                    <th>内容</th>
                  </tr>
                </thead>
                <tbody>
                  {parsedData.excelRows.map((row, index) => (
                    <tr key={index}>
                      <td>{row.level1}</td>
                      <td>{row.level2}</td>
                      <td>{row.level3}</td>
                      <td>{row.level4}</td>
                      <td>{row.level5}</td>
                      <td>{row.level6}</td>
                      <td style={{ maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {row.content}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="action-buttons">
              <button
                className="btn btn-primary"
                onClick={exportToExcel}
                disabled={isProcessing}
              >
                {isProcessing ? '导出中...' : '导出为Excel'}
              </button>
            </div>
          </>
        ) : (
          <div className="empty-state">
            <div>📭</div>
            <p>暂无数据</p>
          </div>
        )}
      </div>

      <div className={`card result-section ${parsedData && parsedData.titleTree ? 'show' : ''}`}>
        <h2 className="section-title">🌲 标题树形结构</h2>
        {parsedData && parsedData.titleTree && parsedData.titleTree.length > 0 ? (
          <TreeView nodes={parsedData.titleTree} />
        ) : (
          <div className="empty-state">
            <div>🌿</div>
            <p>暂无数据</p>
          </div>
        )}
      </div>
    </div>
  )
}

export default App