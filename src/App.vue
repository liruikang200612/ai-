<template>
  <div class="app-shell">
    <aside class="left-nav" aria-label="侧边栏">
      <button class="brand" type="button" title="回到报价" aria-label="回到报价" @click="openQuotePanel">Q</button>
      <button
        class="nav-icon"
        :class="{ active: activeNav === 'new' }"
        type="button"
        title="新建报价会话"
        aria-label="新建报价会话"
        @click="startNewSession"
      >＋</button>
      <button
        class="nav-icon"
        :class="{ active: activeNav === 'history' }"
        type="button"
        title="查看历史输入"
        aria-label="查看历史输入"
        @click="showHistory"
      >◷</button>
      <button
        class="nav-icon"
        :class="{ active: activeNav === 'quote' }"
        type="button"
        title="查看报价草稿"
        aria-label="查看报价草稿"
        @click="openQuotePanel"
      >￥</button>
      <button
        class="nav-icon"
        :class="{ active: activeNav === 'settings' }"
        type="button"
        title="智能体设置"
        aria-label="智能体设置"
        @click="openAgentSettings"
      >⚙</button>
    </aside>

    <main class="main-stage">
      <header class="topbar">
        <h1>AI 工程报价助手</h1>
      </header>

      <section ref="chatAreaRef" class="chat-area">
        <div v-if="messages.length === 0" class="chat-empty">今天要报价什么项目？</div>

        <article
          v-for="msg in messages"
          :key="msg.id"
          class="msg"
          :class="msg.role"
        >
          <div class="bubble">{{ msg.text }}</div>
          <div class="meta">{{ msg.role === 'assistant' ? 'AI报价助手' : '你' }} · {{ msg.time }}</div>
        </article>

        <section v-if="draft.items.length" class="form-card">
          <h3>需求确认表单 <span class="badge">可直接修改单价和数量</span></h3>
          <div class="items-table">
            <table>
              <thead>
                <tr>
                  <th>材料</th>
                  <th>规格</th>
                  <th>数量</th>
                  <th>单位</th>
                  <th>单价(元)</th>
                  <th>小计(元)</th>
                  <th>操作</th>
                </tr>
              </thead>
              <tbody>
                <tr v-for="item in draft.items" :key="item.id">
                  <td>
                    <input v-model.trim="item.name" name="item_name" placeholder="材料名" />
                  </td>
                  <td>
                    <input v-model.trim="item.spec" name="item_spec" placeholder="规格(可选)" />
                  </td>
                  <td>
                    <input v-model.number="item.quantity" name="item_quantity" type="number" min="0" step="0.01" />
                  </td>
                  <td>
                    <select v-model="item.unit" name="item_unit">
                      <option v-for="u in unitOptions" :key="u" :value="u">{{ u }}</option>
                    </select>
                  </td>
                  <td>
                    <input v-model.number="item.unitPrice" name="item_unit_price" type="number" min="0" step="1" />
                  </td>
                  <td>{{ currency(lineSubtotal(item)) }}</td>
                  <td>
                    <button class="cell-btn" @click="removeItem(item.id)">删除</button>
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          <div class="form-row">
            <label>
              项目名称
              <input v-model.trim="draft.projectName" name="project_name" />
            </label>
            <label>
              税率(%)
              <input v-model.number="draft.taxRate" name="tax_rate" type="number" min="0" step="0.1" />
            </label>
          </div>

          <div class="form-actions">
            <button class="primary" @click="calculateQuote">确认并计算</button>
            <button class="ghost" @click="appendBlankItem">补充一行材料</button>
          </div>
        </section>
      </section>

      <section class="composer-wrap">
        <form class="composer" @submit.prevent="handleSend">
          <input
            ref="excelInputRef"
            class="excel-input"
            type="file"
            accept=".xlsx,.xls,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
            @change="handleExcelSelected"
          />
          <button
            type="button"
            class="excel-btn icon-btn"
            title="添加Excel"
            aria-label="添加Excel"
            @click="triggerExcelPick"
          >＋</button>
          <input
            v-model="userInput"
            id="chatInput"
            name="chat_input"
            type="text"
            maxlength="500"
            placeholder="输入需求，例如：C30混凝土50m³，钢筋HRB400 2吨，电缆120米"
          />
          <button type="submit" :disabled="isRequesting">{{ isRequesting ? '发送中...' : '发送' }}</button>
        </form>
        <div v-if="selectedExcelName" class="excel-selected">已添加文件：{{ selectedExcelName }}</div>
      </section>
    </main>

    <aside ref="quotePanelRef" class="quote-panel">
      <h2>报价草稿</h2>
      <div class="agent-config">
        <button
          class="agent-config-toggle"
          type="button"
          :aria-expanded="(!agentConfigCollapsed).toString()"
          @click="agentConfigCollapsed = !agentConfigCollapsed"
        >
          <h3>智能体配置</h3>
          <span class="toggle-arrow" :class="{ collapsed: agentConfigCollapsed }">▾</span>
        </button>
        <div v-show="!agentConfigCollapsed" class="agent-config-body">
          <label>
            Token
            <input ref="agentTokenRef" id="agentToken" v-model.trim="agentConfig.token" name="agent_token" type="password" placeholder="粘贴 Bearer Token" />
          </label>
          <label>
            Session ID
            <input id="agentSessionId" v-model.trim="agentConfig.sessionId" name="agent_session_id" placeholder="例如 kHhPDdqYSlDoCG7pXApok" />
          </label>
          <label>
            Project ID
            <input id="agentProjectId" v-model.trim="agentConfig.projectId" name="agent_project_id" placeholder="例如 7615219568105046025" />
          </label>
          <button class="ghost save-btn" @click="saveAgentConfig">保存配置</button>
        </div>
      </div>
      <div class="draft-meta">
        <div class="meta-line"><span>项目</span><strong>{{ draft.projectName || '未命名项目' }}</strong></div>
        <div class="meta-line"><span>税率</span><strong>{{ Number(draft.taxRate || 0).toFixed(1) }}%</strong></div>
        <div class="meta-line"><span>条目</span><strong>{{ draft.items.length }} 项</strong></div>
      </div>

      <div class="draft-list">
        <div v-if="!draft.items.length" class="draft-empty">暂无材料条目</div>
        <article v-for="item in draft.items" :key="`draft-${item.id}`" class="draft-item">
          <div>{{ item.name }} <small>{{ item.spec || '通用规格' }}</small></div>
          <div>{{ item.quantity }} {{ item.unit }} x {{ currency(item.unitPrice) }}</div>
        </article>
      </div>

      <div id="printArea" ref="printRef" class="quote-result">
        <div class="quote-result-head">
          <div class="print-title">{{ draft.projectName || '未命名项目' }} 报价单</div>
          <button
            class="quote-fullscreen-btn icon-btn"
            type="button"
            title="全屏查看"
            aria-label="全屏查看"
            @click="openQuoteModal"
          >⛶</button>
        </div>
        <table class="print-table">
          <thead>
            <tr>
              <th>材料</th>
              <th>规格</th>
              <th>数量</th>
              <th>单位</th>
              <th>单价(元)</th>
              <th>小计(元)</th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="item in draft.items" :key="`print-${item.id}`">
              <td>{{ item.name }}</td>
              <td>{{ item.spec || '-' }}</td>
              <td>{{ item.quantity }}</td>
              <td>{{ item.unit }}</td>
              <td>{{ Number(item.unitPrice || 0).toFixed(2) }}</td>
              <td>{{ Number(lineSubtotal(item)).toFixed(2) }}</td>
            </tr>
          </tbody>
        </table>
        <div class="line"><span>不含税合计</span><strong>{{ currency(quote.subtotal) }}</strong></div>
        <div class="line"><span>税额</span><strong>{{ currency(quote.taxAmount) }}</strong></div>
        <div class="line total"><span>含税总价</span><strong>{{ currency(quote.total) }}</strong></div>
        <div class="line"><span>更新时间</span><strong>{{ quote.updatedAt }}</strong></div>
      </div>

      <div class="actions">
        <button class="action-main" @click="calculateQuote">重新计算</button>
        <button @click="exportExcel">导出Excel</button>
        <button @click="exportPdf">导出PDF</button>
      </div>

      <div v-if="isQuoteModalOpen" class="quote-modal-mask" @click.self="closeQuoteModal">
        <section class="quote-modal" aria-label="全屏报价单">
          <header class="quote-modal-head">
            <h3>{{ draft.projectName || '未命名项目' }} 报价单</h3>
            <div class="quote-modal-actions">
              <button type="button" @click="exportExcel">下载Excel</button>
              <button type="button" @click="exportPdfFromModal">下载PDF</button>
              <button type="button" class="ghost" @click="closeQuoteModal">关闭</button>
            </div>
          </header>

          <div id="printAreaModal" ref="printModalRef" class="quote-result quote-modal-result">
            <table class="print-table">
              <thead>
                <tr>
                  <th>材料</th>
                  <th>规格</th>
                  <th>数量</th>
                  <th>单位</th>
                  <th>单价(元)</th>
                  <th>小计(元)</th>
                </tr>
              </thead>
              <tbody>
                <tr v-for="item in draft.items" :key="`modal-print-${item.id}`">
                  <td>{{ item.name }}</td>
                  <td>{{ item.spec || '-' }}</td>
                  <td>{{ item.quantity }}</td>
                  <td>{{ item.unit }}</td>
                  <td>{{ Number(item.unitPrice || 0).toFixed(2) }}</td>
                  <td>{{ Number(lineSubtotal(item)).toFixed(2) }}</td>
                </tr>
              </tbody>
            </table>
            <div class="line"><span>不含税合计</span><strong>{{ currency(quote.subtotal) }}</strong></div>
            <div class="line"><span>税额</span><strong>{{ currency(quote.taxAmount) }}</strong></div>
            <div class="line total"><span>含税总价</span><strong>{{ currency(quote.total) }}</strong></div>
            <div class="line"><span>更新时间</span><strong>{{ quote.updatedAt }}</strong></div>
          </div>
        </section>
      </div>
    </aside>
  </div>
</template>

<script setup>
import { computed, nextTick, reactive, ref } from 'vue'
import html2canvas from 'html2canvas'
import { jsPDF } from 'jspdf'
import * as XLSX from 'xlsx'

const unitOptions = ['m3', 'm2', '吨', '袋', '米', '台', '项', '批', '块', '桶']

const materialPriceDB = [
  { name: 'C30混凝土', aliases: ['混凝土', 'c30'], unit: 'm3', price: 460 },
  { name: '钢筋HRB400', aliases: ['钢筋', 'hrb400'], unit: '吨', price: 4380 },
  { name: '水泥P.O42.5', aliases: ['水泥', 'po42.5', 'p.o42.5'], unit: '袋', price: 32 },
  { name: '红砖', aliases: ['砖', '红砖'], unit: '块', price: 0.65 },
  { name: '砂石', aliases: ['砂石', '砂'], unit: '吨', price: 185 },
  { name: '电缆YJV', aliases: ['电缆', 'yjv'], unit: '米', price: 78 },
  { name: '乳胶漆', aliases: ['乳胶漆', '涂料'], unit: '桶', price: 420 },
  { name: '人工安装', aliases: ['人工', '安装'], unit: '项', price: 1200 }
]

const messages = ref([])
const userInput = ref('')
const excelInputRef = ref(null)
const selectedExcelName = ref('')
const chatAreaRef = ref(null)
const printRef = ref(null)
const printModalRef = ref(null)
const quotePanelRef = ref(null)
const agentTokenRef = ref(null)
const activeNav = ref('quote')
const agentConfigCollapsed = ref(false)
const isQuoteModalOpen = ref(false)
const hasCalculated = ref(false)
const isRequesting = ref(false)
const STORAGE_KEY = 'coze_agent_config_v1'
const HISTORY_KEY = 'quote_input_history_v1'
const AGENT_API_ENDPOINT = '/api/stream_run'
const historyInputs = ref([])

const agentConfig = reactive({
  token: '',
  sessionId: 'kHhPDdqYSlDoCG7pXApok',
  projectId: '7615219568105046025'
})

const draft = reactive({
  projectName: '未命名项目',
  taxRate: 9,
  items: []
})

const quote = computed(() => {
  const subtotal = draft.items.reduce((sum, item) => sum + lineSubtotal(item), 0)
  const taxAmount = subtotal * (Number(draft.taxRate || 0) / 100)
  const total = subtotal + taxAmount
  return {
    subtotal,
    taxAmount,
    total,
    updatedAt: formatTime()
  }
})

function formatTime() {
  const d = new Date()
  const date = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  const time = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`
  return `${date} ${time}`
}

function currency(value) {
  return `¥${Number(value || 0).toLocaleString('zh-CN', { maximumFractionDigits: 2, minimumFractionDigits: 2 })}`
}

function lineSubtotal(item) {
  return Number(item.quantity || 0) * Number(item.unitPrice || 0)
}

function addMessage(role, text) {
  const id = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`
  messages.value.push({
    id,
    role,
    text,
    time: formatTime().split(' ')[1]
  })
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
  return id
}

function updateMessageText(messageId, text) {
  const target = messages.value.find(msg => msg.id === messageId)
  if (!target) return
  target.text = text
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
}

function normalizeText(input) {
  return input.toLowerCase().replace(/\s+/g, '')
}

function detectMaterial(segment) {
  const normalized = normalizeText(segment)
  for (const entry of materialPriceDB) {
    if (entry.aliases.some(alias => normalized.includes(alias))) {
      return entry
    }
  }
  return null
}

function parseItemsFromInput(text) {
  const segments = text
    .split(/[，,；;\n]/)
    .map(s => s.trim())
    .filter(Boolean)

  return segments.map((segment, idx) => {
    const matched = detectMaterial(segment)
    const quantityMatch = segment.match(/(\d+(?:\.\d+)?)\s*(m3|m²|m2|吨|袋|米|台|项|批|块|桶)?/i)

    const quantity = quantityMatch ? Number(quantityMatch[1]) : 1
    const rawUnit = quantityMatch?.[2]?.toLowerCase()
    const normalizedUnit = rawUnit === 'm²' || rawUnit === 'm2' ? 'm2' : rawUnit || matched?.unit || '项'

    let name = matched?.name
    let unitPrice = matched?.price ?? 0

    if (!name) {
      const inferred = segment.replace(/\d+(?:\.\d+)?\s*(m3|m²|m2|吨|袋|米|台|项|批|块|桶)?/gi, '').trim()
      name = inferred || `自定义材料${idx + 1}`
      unitPrice = 0
    }

    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      name,
      spec: '',
      quantity,
      unit: normalizedUnit,
      unitPrice,
      remark: ''
    }
  })
}

function mergeItems(newItems) {
  for (const item of newItems) {
    const existing = draft.items.find(it => it.name === item.name && it.unit === item.unit)
    if (existing) {
      existing.quantity = Number(existing.quantity || 0) + Number(item.quantity || 0)
    } else {
      draft.items.push(item)
    }
  }
}

function loadAgentConfig() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)
    if (!raw) return
    const parsed = JSON.parse(raw)
    if (parsed.token) agentConfig.token = parsed.token
    if (parsed.sessionId) agentConfig.sessionId = parsed.sessionId
    if (parsed.projectId) agentConfig.projectId = parsed.projectId
  } catch {
    // ignore malformed local config
  }
}

function loadInputHistory() {
  try {
    const raw = localStorage.getItem(HISTORY_KEY)
    if (!raw) return
    const parsed = JSON.parse(raw)
    if (Array.isArray(parsed)) historyInputs.value = parsed
  } catch {
    historyInputs.value = []
  }
}

function saveInputHistory() {
  localStorage.setItem(HISTORY_KEY, JSON.stringify(historyInputs.value))
}

function pushHistory(text) {
  const trimmed = String(text || '').trim()
  if (!trimmed) return
  historyInputs.value.unshift({
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    text: trimmed,
    time: formatTime()
  })
  historyInputs.value = historyInputs.value.slice(0, 12)
  saveInputHistory()
}

function saveAgentConfig() {
  localStorage.setItem(
    STORAGE_KEY,
    JSON.stringify({
      token: agentConfig.token,
      sessionId: agentConfig.sessionId,
      projectId: agentConfig.projectId
    })
  )
  addMessage('assistant', '智能体配置已保存。')
}

function extractTextFromEvent(payload) {
  if (payload == null) return ''
  if (typeof payload === 'string') return payload
  if (Array.isArray(payload)) {
    return payload.map(extractTextFromEvent).join('')
  }
  const directPaths = [
    payload.text,
    payload.answer,
    payload.output,
    payload.delta,
    payload.message,
    payload.content?.text,
    payload.content?.answer,
    payload.content?.delta,
    payload.content?.output,
    payload.data?.text,
    payload.data?.answer,
    payload.data?.content?.text
  ]
  for (const candidate of directPaths) {
    if (typeof candidate === 'string' && candidate.trim()) return candidate
  }
  if (payload.content && typeof payload.content === 'object') {
    const nested = extractTextFromEvent(payload.content)
    if (nested) return nested
  }
  return ''
}

async function requestAgentStream(prompt, onDelta) {
  const projectIdAsNumber = Number(agentConfig.projectId)
  const body = {
    content: {
      query: {
        prompt: [
          {
            type: 'text',
            content: {
              text: prompt
            }
          }
        ]
      }
    },
    type: 'query',
    session_id: agentConfig.sessionId,
    project_id: Number.isNaN(projectIdAsNumber) ? agentConfig.projectId : projectIdAsNumber
  }

  const response = await fetch(AGENT_API_ENDPOINT, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${agentConfig.token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify(body)
  })

  if (!response.ok) {
    const errorText = await response.text()
    throw new Error(`请求失败(${response.status}) ${errorText || response.statusText}`)
  }

  if (!response.body) {
    const plain = await response.text()
    if (plain) onDelta(plain)
    return
  }

  const reader = response.body.getReader()
  const decoder = new TextDecoder('utf-8')
  let buffer = ''

  while (true) {
    const { done, value } = await reader.read()
    if (done) break

    buffer += decoder.decode(value, { stream: true })
    const lines = buffer.split(/\r?\n/)
    buffer = lines.pop() || ''

    for (const rawLine of lines) {
      const line = rawLine.trim()
      if (!line || line.startsWith('event:')) continue
      const dataLine = line.startsWith('data:') ? line.slice(5).trim() : line
      if (!dataLine || dataLine === '[DONE]') continue

      try {
        const parsed = JSON.parse(dataLine)
        const text = extractTextFromEvent(parsed)
        if (text) onDelta(text)
      } catch {
        onDelta(dataLine)
      }
    }
  }

  if (buffer.trim()) {
    const tail = buffer.trim()
    try {
      const parsed = JSON.parse(tail)
      const text = extractTextFromEvent(parsed)
      if (text) onDelta(text)
    } catch {
      onDelta(tail)
    }
  }
}

async function handleSend() {
  const text = userInput.value.trim()
  if (!text || isRequesting.value) return

  activeNav.value = 'quote'
  addMessage('user', text)
  pushHistory(text)
  userInput.value = ''

  const parsed = parseItemsFromInput(text)
  if (parsed.length) {
    mergeItems(parsed)
    hasCalculated.value = false
  }

  if (!agentConfig.token || !agentConfig.sessionId || !agentConfig.projectId) {
    addMessage('assistant', '请先在右侧填写并保存 Token、Session ID、Project ID，再发送消息。')
    return
  }

  isRequesting.value = true
  const assistantId = addMessage('assistant', '')
  let fullText = ''

  try {
    await requestAgentStream(text, (chunk) => {
      if (!chunk) return
      fullText += chunk
      updateMessageText(assistantId, fullText)
    })
    if (!fullText.trim()) {
      updateMessageText(assistantId, '智能体已响应，但未返回可展示文本。')
    }
  } catch (error) {
    updateMessageText(assistantId, `智能体请求失败：${error instanceof Error ? error.message : '未知错误'}`)
  } finally {
    isRequesting.value = false
  }
}

function startNewSession() {
  activeNav.value = 'new'
  userInput.value = ''
  selectedExcelName.value = ''
  draft.projectName = '未命名项目'
  draft.taxRate = 9
  draft.items.splice(0, draft.items.length)
  messages.value = []
  hasCalculated.value = false
  addMessage('assistant', '已新建报价会话。可直接输入材料和数量开始。')
}

function showHistory() {
  activeNav.value = 'history'
  if (!historyInputs.value.length) {
    addMessage('assistant', '暂无历史输入。你发送过需求后，这里会显示最近记录。')
    return
  }
  const historyText = historyInputs.value
    .slice(0, 6)
    .map((item, idx) => `${idx + 1}. ${item.text}（${item.time}）`)
    .join('\n')
  addMessage('assistant', `最近输入记录：\n${historyText}`)
}

function openQuotePanel() {
  activeNav.value = 'quote'
  quotePanelRef.value?.scrollIntoView({ behavior: 'smooth', block: 'start' })
}

function openAgentSettings() {
  activeNav.value = 'settings'
  agentConfigCollapsed.value = false
  nextTick(() => {
    agentTokenRef.value?.focus()
  })
}

function openQuoteModal() {
  isQuoteModalOpen.value = true
}

function closeQuoteModal() {
  isQuoteModalOpen.value = false
}

function triggerExcelPick() {
  excelInputRef.value?.click()
}

function handleExcelSelected(event) {
  const input = event.target
  const file = input?.files?.[0]
  if (!file) return

  const isExcel = /\.(xlsx|xls|xlsm)$/i.test(file.name)
  if (!isExcel) {
    addMessage('assistant', '仅支持上传 Excel 文件（.xlsx / .xls / .xlsm）。')
    input.value = ''
    return
  }

  selectedExcelName.value = file.name
  addMessage('assistant', `已添加 Excel 文件：${file.name}`)
}

function removeItem(id) {
  const targetIndex = draft.items.findIndex(item => item.id === id)
  if (targetIndex !== -1) draft.items.splice(targetIndex, 1)
  hasCalculated.value = false
}

function appendBlankItem() {
  draft.items.push({
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    name: '新材料',
    spec: '',
    quantity: 1,
    unit: '项',
    unitPrice: 0,
    remark: ''
  })
}

function calculateQuote() {
  if (!draft.items.length) {
    addMessage('assistant', '还没有材料条目，请先输入需求。')
    return
  }

  hasCalculated.value = true
  const summary = `报价已更新：不含税 ${currency(quote.value.subtotal)}，税额 ${currency(quote.value.taxAmount)}，含税总价 ${currency(quote.value.total)}。`
  addMessage('assistant', summary)
}

function exportExcel() {
  if (!draft.items.length) {
    addMessage('assistant', '没有可导出的报价数据。')
    return
  }

  const rows = [
    ['项目名称', draft.projectName],
    ['税率(%)', Number(draft.taxRate || 0)],
    [],
    ['材料', '规格', '数量', '单位', '单价(元)', '小计(元)'],
    ...draft.items.map(item => [
      item.name,
      item.spec || '',
      Number(item.quantity || 0),
      item.unit,
      Number(item.unitPrice || 0),
      Number(lineSubtotal(item))
    ]),
    [],
    ['不含税合计', quote.value.subtotal],
    ['税额', quote.value.taxAmount],
    ['含税总价', quote.value.total]
  ]

  const sheet = XLSX.utils.aoa_to_sheet(rows)
  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, sheet, '报价单')
  const fileName = `${draft.projectName || '工程项目'}-报价单.xlsx`
  XLSX.writeFile(workbook, fileName)

  addMessage('assistant', `Excel 已导出：${fileName}`)
}

async function exportPdfByRef(targetRef) {
  if (!draft.items.length) {
    addMessage('assistant', '没有可导出的报价数据。')
    return
  }

  if (!targetRef?.value) return

  const canvas = await html2canvas(targetRef.value, {
    scale: 2,
    useCORS: true,
    backgroundColor: '#ffffff'
  })

  const imageData = canvas.toDataURL('image/png')
  const pdf = new jsPDF('p', 'mm', 'a4')
  const pageWidth = pdf.internal.pageSize.getWidth()
  const pageHeight = (canvas.height * pageWidth) / canvas.width
  pdf.addImage(imageData, 'PNG', 0, 10, pageWidth, pageHeight)

  const fileName = `${draft.projectName || '工程项目'}-报价单.pdf`
  pdf.save(fileName)
  addMessage('assistant', `PDF 已导出：${fileName}`)
}

async function exportPdf() {
  await exportPdfByRef(printRef)
}

async function exportPdfFromModal() {
  await exportPdfByRef(printModalRef)
}

loadAgentConfig()
loadInputHistory()
addMessage('assistant', '请输入工程材料和数量。我会调用智能体对话，并同步生成可编辑报价草稿。')
</script>
