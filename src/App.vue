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
        title="查看历史会话"
        aria-label="查看历史会话"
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

    <Transition name="history-drawer">
      <aside v-if="isHistoryDrawerOpen" class="history-drawer" aria-label="历史会话">
        <header class="history-head">
          <h3>历史会话</h3>
          <div class="history-head-actions">
            <button class="ghost" type="button" @click="createSessionFromHistory">新建</button>
            <button class="ghost danger-btn" type="button" :disabled="!sortedSessions.length" @click="confirmClearAllSessions">清空</button>
            <button class="drawer-close-btn icon-btn" type="button" title="关闭历史" aria-label="关闭历史" @click="closeHistoryDrawer">×</button>
          </div>
        </header>
        <div class="history-list">
          <article
            v-for="session in sortedSessions"
            :key="session.id"
            class="history-session"
            :class="{ active: session.id === currentSessionId }"
          >
            <button class="history-session-main" type="button" @click="switchSession(session.id)">
              <strong>{{ session.title || '未命名会话' }}</strong>
              <span>{{ session.updatedAt }}</span>
            </button>
            <div class="history-session-preview">{{ session.preview || '暂无消息' }}</div>
            <div class="history-session-actions">
              <button
                class="ghost history-delete-btn icon-btn"
                type="button"
                title="删除会话"
                aria-label="删除会话"
                @click="confirmDeleteSession(session.id)"
              >🗑</button>
            </div>
          </article>
          <div v-if="!sortedSessions.length" class="history-empty">暂无历史会话</div>
        </div>
      </aside>
    </Transition>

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

        <section v-if="draft.items.length && !showDemandForm" class="form-entry-hint">
          <div>已识别 {{ draft.items.length }} 条材料，当前为对话模式。</div>
          <button class="ghost" type="button" @click="openDemandForm">展开需求确认表单</button>
        </section>

        <section v-if="draft.items.length && showDemandForm" class="form-card">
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
        <div v-if="selectedExcelName" class="excel-selected">
          已添加文件：{{ selectedExcelName }}
          <template v-if="isUploadingExcel">（上传中...）</template>
          <template v-else-if="uploadedExcelFileId">（已上传，file_id: {{ uploadedExcelFileId }}）</template>
          <template v-else>（未上传）</template>
        </div>
      </section>
    </main>

    <aside ref="quotePanelRef" class="quote-panel">
      <header class="quote-panel-head">
        <h2>报价草稿</h2>
        <button
          class="agent-settings-btn icon-btn"
          type="button"
          title="智能体配置"
          aria-label="智能体配置"
          @click="openAgentSettings"
        >⚙</button>
      </header>
      <div class="agent-config-status">
        <span>智能体配置</span>
        <strong :class="{ connected: isAgentConfigReady, disconnected: !isAgentConfigReady }">
          {{ isAgentConfigReady ? '已连接' : '未连接' }}
        </strong>
      </div>
      <section class="project-summary">
        <header class="project-summary-head">
          <h3>项目信息</h3>
          <button class="ghost summary-action" type="button" :disabled="!draft.items.length" @click="openDemandFormFromPanel">
            编辑条目
          </button>
        </header>
        <div class="project-stats">
          <article class="stat-pill">
            <span>项目</span>
            <strong>{{ draft.projectName || '未命名项目' }}</strong>
          </article>
          <article class="stat-pill">
            <span>税率</span>
            <strong>{{ Number(draft.taxRate || 0).toFixed(1) }}%</strong>
          </article>
          <article class="stat-pill">
            <span>条目</span>
            <strong>{{ draft.items.length }} 项</strong>
          </article>
        </div>
      </section>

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

      <Transition name="agent-drawer">
        <div v-if="isAgentDrawerOpen" class="agent-config-drawer-mask" @click.self="closeAgentSettings">
          <section class="agent-config-drawer" aria-label="智能体配置抽屉">
            <header class="agent-config-drawer-head">
              <h3>智能体配置</h3>
              <button
                class="drawer-close-btn icon-btn"
                type="button"
                title="关闭配置"
                aria-label="关闭配置"
                @click="closeAgentSettings"
              >×</button>
            </header>
            <div class="agent-config agent-config-drawer-body">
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
          </section>
        </div>
      </Transition>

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
import { computed, nextTick, reactive, ref, watch } from 'vue'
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
const selectedExcelFile = ref(null)
const showDemandForm = ref(false)
const chatAreaRef = ref(null)
const printRef = ref(null)
const printModalRef = ref(null)
const quotePanelRef = ref(null)
const agentTokenRef = ref(null)
const activeNav = ref('quote')
const isAgentDrawerOpen = ref(false)
const isQuoteModalOpen = ref(false)
const isHistoryDrawerOpen = ref(false)
const hasCalculated = ref(false)
const isRequesting = ref(false)
const isUploadingExcel = ref(false)
const STORAGE_KEY = 'coze_agent_config_v1'
const SESSIONS_KEY = 'quote_sessions_v1'
const AGENT_API_ENDPOINT = '/api/stream_run'
const FILE_UPLOAD_ENDPOINT = '/api/files/upload'
const WELCOME_MESSAGE = '请先上传甲方 Excel 材料清单，再发送报价要求。我会先生成初版报价，随后你可在表单中人工修改并导出。前端版本：2026-04-08-flow-v2'
const sessions = ref([])
const currentSessionId = ref('')
const isRestoringSession = ref(false)
const uploadedExcelFileId = ref('')
const AGENT_NO_FILE_TOOL_RULE = [
  '【执行约束】',
  '1. 禁止调用任何“读取服务器本地文件路径”的工具（例如 /opt/bytefaas/...）。',
  '2. 必须使用请求中提供的 file_id 读取表格，不要自行拼接文件路径。',
  '3. 若你认为数据不足，只能明确指出缺少哪些字段/哪些工作表，不要返回“文件不存在”。',
  '4. 调用工具 search_material_round2 时，ambiguous_pool 必须是字符串；没有候选时传空字符串 ""，不要传 []。'
].join('\n')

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
const isAgentConfigReady = computed(() => {
  return Boolean(agentConfig.token?.trim() && agentConfig.sessionId?.trim() && agentConfig.projectId?.trim())
})
const sortedSessions = computed(() => {
  return [...sessions.value].sort((a, b) => String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')))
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

function createMessage(role, text) {
  return {
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    role,
    text: role === 'assistant' ? prettifyAssistantText(text) : String(text || ''),
    time: formatTime().split(' ')[1]
  }
}

function cloneDraftState() {
  return {
    projectName: String(draft.projectName || '未命名项目'),
    taxRate: Number(draft.taxRate || 0),
    items: draft.items.map(item => ({
      id: item.id,
      name: item.name,
      spec: item.spec,
      quantity: Number(item.quantity || 0),
      unit: item.unit,
      unitPrice: Number(item.unitPrice || 0),
      remark: item.remark || ''
    }))
  }
}

function buildSessionTitle(session) {
  const firstUser = Array.isArray(session.messages)
    ? session.messages.find(msg => msg.role === 'user' && String(msg.text || '').trim())
    : null
  if (firstUser) return String(firstUser.text).slice(0, 18)
  const projectName = session.draft?.projectName
  if (projectName && projectName !== '未命名项目') return String(projectName).slice(0, 18)
  return '未命名会话'
}

function buildSessionPreview(messagesList) {
  if (!Array.isArray(messagesList) || !messagesList.length) return ''
  const latest = messagesList[messagesList.length - 1]
  return String(latest?.text || '').replace(/\s+/g, ' ').slice(0, 42)
}

function persistSessions() {
  const payload = {
    currentSessionId: currentSessionId.value,
    sessions: sessions.value
  }
  localStorage.setItem(SESSIONS_KEY, JSON.stringify(payload))
}

function applySessionToView(session) {
  isRestoringSession.value = true
  messages.value = Array.isArray(session.messages) ? session.messages.map(msg => ({
    id: msg.id || `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    role: msg.role === 'user' ? 'user' : 'assistant',
    text: String(msg.text || ''),
    time: String(msg.time || formatTime().split(' ')[1])
  })) : []

  const restoredDraft = session.draft || {}
  draft.projectName = String(restoredDraft.projectName || '未命名项目')
  draft.taxRate = Number(restoredDraft.taxRate || 9)
  draft.items.splice(0, draft.items.length, ...(Array.isArray(restoredDraft.items) ? restoredDraft.items.map(item => ({
    id: item.id || `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    name: String(item.name || '新材料'),
    spec: String(item.spec || ''),
    quantity: Number(item.quantity || 0),
    unit: String(item.unit || '项'),
    unitPrice: Number(item.unitPrice || 0),
    remark: String(item.remark || '')
  })) : []))

  showDemandForm.value = Boolean(session.showDemandForm && draft.items.length)
  selectedExcelName.value = String(session.selectedExcelName || '')
  uploadedExcelFileId.value = String(session.uploadedExcelFileId || '')
  selectedExcelFile.value = null
  if (excelInputRef.value) excelInputRef.value.value = ''
  hasCalculated.value = false

  agentConfig.sessionId = String(session.backendSessionId || generateSessionId())
  persistAgentConfig()
  isRestoringSession.value = false
}

function saveCurrentSessionSnapshot() {
  if (isRestoringSession.value || !currentSessionId.value) return
  const idx = sessions.value.findIndex(session => session.id === currentSessionId.value)
  if (idx === -1) return
  const now = formatTime()
  const clonedMessages = messages.value.map(msg => ({
    id: msg.id,
    role: msg.role,
    text: msg.text,
    time: msg.time
  }))
  const nextSession = {
    ...sessions.value[idx],
    backendSessionId: agentConfig.sessionId,
    draft: cloneDraftState(),
    messages: clonedMessages,
    showDemandForm: showDemandForm.value,
    selectedExcelName: selectedExcelName.value,
    uploadedExcelFileId: uploadedExcelFileId.value,
    title: buildSessionTitle({ messages: clonedMessages, draft }),
    preview: buildSessionPreview(clonedMessages),
    updatedAt: now
  }
  sessions.value[idx] = nextSession
  persistSessions()
}

function createFreshSession() {
  const now = formatTime()
  const backendSessionId = generateSessionId()
  return {
    id: `local-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`,
    title: '未命名会话',
    preview: WELCOME_MESSAGE.slice(0, 42),
    createdAt: now,
    updatedAt: now,
    backendSessionId,
    messages: [createMessage('assistant', WELCOME_MESSAGE)],
    draft: {
      projectName: '未命名项目',
      taxRate: 9,
      items: []
    },
    showDemandForm: false,
    selectedExcelName: '',
    uploadedExcelFileId: ''
  }
}

function switchSession(sessionId) {
  if (!sessionId) return
  if (currentSessionId.value && currentSessionId.value !== sessionId) {
    saveCurrentSessionSnapshot()
  }
  const target = sessions.value.find(session => session.id === sessionId)
  if (!target) return
  currentSessionId.value = target.id
  applySessionToView(target)
  activeNav.value = 'quote'
  isHistoryDrawerOpen.value = false
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
}

function createAndOpenSession() {
  saveCurrentSessionSnapshot()
  const fresh = createFreshSession()
  sessions.value.unshift(fresh)
  persistSessions()
  switchSession(fresh.id)
}

function closeHistoryDrawer() {
  isHistoryDrawerOpen.value = false
  if (activeNav.value === 'history') activeNav.value = 'quote'
}

function createSessionFromHistory() {
  createAndOpenSession()
}

function ensureAtLeastOneSession() {
  if (sessions.value.length) return
  const fresh = createFreshSession()
  sessions.value = [fresh]
  currentSessionId.value = fresh.id
  applySessionToView(fresh)
}

function confirmDeleteSession(sessionId) {
  const target = sessions.value.find(session => session.id === sessionId)
  if (!target) return
  const ok = window.confirm(`确认删除会话「${target.title || '未命名会话'}」吗？该操作不可恢复。`)
  if (!ok) return

  const targetIndex = sessions.value.findIndex(session => session.id === sessionId)
  if (targetIndex === -1) return
  sessions.value.splice(targetIndex, 1)

  if (currentSessionId.value === sessionId) {
    const fallback = sessions.value[0] || null
    if (fallback) {
      currentSessionId.value = fallback.id
      applySessionToView(fallback)
    } else {
      ensureAtLeastOneSession()
    }
  }

  ensureAtLeastOneSession()
  persistSessions()
}

function confirmClearAllSessions() {
  if (!sessions.value.length) return
  const ok = window.confirm('确认清空全部历史会话吗？该操作不可恢复。')
  if (!ok) return

  sessions.value = []
  currentSessionId.value = ''
  ensureAtLeastOneSession()
  persistSessions()
}

function loadSessions() {
  try {
    const raw = localStorage.getItem(SESSIONS_KEY)
    if (raw) {
      const parsed = JSON.parse(raw)
      if (Array.isArray(parsed?.sessions)) {
        sessions.value = parsed.sessions
      }
      if (parsed?.currentSessionId) {
        currentSessionId.value = parsed.currentSessionId
      }
    }
  } catch {
    sessions.value = []
    currentSessionId.value = ''
  }

  if (!sessions.value.length) {
    const fresh = createFreshSession()
    sessions.value = [fresh]
    currentSessionId.value = fresh.id
    persistSessions()
  }

  const targetId = sessions.value.some(session => session.id === currentSessionId.value)
    ? currentSessionId.value
    : sessions.value[0].id
  switchSession(targetId)
}

function addMessage(role, text) {
  const entry = createMessage(role, text)
  messages.value.push(entry)
  saveCurrentSessionSnapshot()
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
  return entry.id
}

function updateMessageText(messageId, text) {
  const target = messages.value.find(msg => msg.id === messageId)
  if (!target) return
  target.text = target.role === 'assistant' ? prettifyAssistantText(text) : text
  saveCurrentSessionSnapshot()
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
}

function normalizeText(input) {
  return input.toLowerCase().replace(/\s+/g, '')
}

function parsePipeRow(line) {
  return line
    .trim()
    .replace(/^\|/, '')
    .replace(/\|$/, '')
    .split('|')
    .map(cell => cell.trim())
}

function prettifyAssistantText(input) {
  const text = String(input || '').replace(/\r\n/g, '\n').replace(/\u200B/g, '')
  if (!text.includes('|')) return text

  const normalized = text.replace(/\|\|/g, '\n|')
  const lines = normalized.split('\n')
  const firstPipeIndex = lines.findIndex(line => /^\|.*\|$/.test(line.trim()))
  if (firstPipeIndex === -1) return normalized

  const pipeRows = lines.slice(firstPipeIndex).map(line => line.trim()).filter(line => /^\|.*\|$/.test(line))
  if (pipeRows.length < 2) return normalized

  const header = parsePipeRow(pipeRows[0])
  const nameIndex = header.findIndex(cell => cell.includes('工作表'))
  const rowIndex = header.findIndex(cell => cell.includes('行数'))
  if (nameIndex === -1 || rowIndex === -1) return normalized

  const items = []
  for (const row of pipeRows.slice(1)) {
    const cells = parsePipeRow(row)
    if (!cells.length || cells.every(cell => /^-+$/.test(cell))) continue
    const name = cells[nameIndex] || ''
    const rowCount = cells[rowIndex] || ''
    if (!name) continue
    items.push({
      name,
      rowCount
    })
  }
  if (!items.length) return normalized

  const prefix = lines.slice(0, firstPipeIndex).join('\n').trim()
  const summary = `共识别 ${items.length} 个工作表：`
  const listText = items.map((item, index) => `${index + 1}. ${item.name}：${item.rowCount || '-'} 行`).join('\n')

  return [prefix, summary, listText].filter(Boolean).join('\n')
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

function toNumberLike(value, fallback = 0) {
  const n = Number(String(value ?? '').replace(/[,，\s]/g, ''))
  return Number.isFinite(n) ? n : fallback
}

function parseQuoteItemsFromAssistantText(text) {
  const lines = String(text || '').replace(/\r\n/g, '\n').split('\n')
  const blocks = []
  let current = []

  for (const line of lines) {
    if (/^\|.*\|$/.test(line.trim())) {
      current.push(line.trim())
    } else if (current.length) {
      blocks.push(current)
      current = []
    }
  }
  if (current.length) blocks.push(current)

  const parsedItems = []
  for (const block of blocks) {
    if (block.length < 2) continue
    const header = parsePipeRow(block[0]).map(cell => cell.trim())
    const nameIndex = header.findIndex(cell => /材料|名称|项目/.test(cell))
    const specIndex = header.findIndex(cell => /规格|型号/.test(cell))
    const qtyIndex = header.findIndex(cell => /数量|工程量/.test(cell))
    const unitIndex = header.findIndex(cell => /单位/.test(cell))
    const priceIndex = header.findIndex(cell => /单价|参考价|报价/.test(cell))
    if (nameIndex === -1 || qtyIndex === -1) continue

    for (const row of block.slice(1)) {
      const cells = parsePipeRow(row)
      if (!cells.length || cells.every(cell => /^-+$/.test(cell))) continue
      const name = String(cells[nameIndex] || '').trim()
      if (!name) continue
      parsedItems.push({
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        name,
        spec: String(specIndex >= 0 ? cells[specIndex] || '' : '').trim(),
        quantity: toNumberLike(cells[qtyIndex], 1),
        unit: String(unitIndex >= 0 ? cells[unitIndex] || '项' : '项').trim() || '项',
        unitPrice: toNumberLike(priceIndex >= 0 ? cells[priceIndex] : 0, 0),
        remark: ''
      })
    }
  }

  return parsedItems
}

function openDemandForm() {
  if (!draft.items.length) return
  showDemandForm.value = true
}

function openDemandFormFromPanel() {
  if (!draft.items.length) return
  showDemandForm.value = true
  nextTick(() => {
    if (chatAreaRef.value) {
      chatAreaRef.value.scrollTop = chatAreaRef.value.scrollHeight
    }
  })
}

function saveAgentConfig() {
  persistAgentConfig()
  saveCurrentSessionSnapshot()
  addMessage('assistant', '智能体配置已保存。')
}

function persistAgentConfig() {
  localStorage.setItem(
    STORAGE_KEY,
    JSON.stringify({
      token: agentConfig.token,
      sessionId: agentConfig.sessionId,
      projectId: agentConfig.projectId
    })
  )
}

function generateSessionId() {
  return `s${Date.now().toString(36)}${Math.random().toString(36).slice(2, 12)}`
}

function extractTextFromEvent(payload) {
  if (payload == null) return ''
  if (typeof payload === 'string') return payload
  if (Array.isArray(payload)) {
    return payload.map(extractTextFromEvent).join('')
  }

  const choiceText = Array.isArray(payload.choices)
    ? payload.choices.map(choice => extractTextFromEvent(choice)).join('')
    : ''
  if (choiceText.trim()) return choiceText

  const directPaths = [
    payload.text,
    payload.answer,
    payload.output,
    payload.delta,
    payload.message,
    payload.content,
    payload.result,
    payload.delta?.content,
    payload.delta?.text,
    payload.content?.text,
    payload.content?.answer,
    payload.content?.delta,
    payload.content?.output,
    payload.content?.content,
    payload.data?.text,
    payload.data?.answer,
    payload.data?.delta,
    payload.data?.output,
    payload.data?.content,
    payload.data?.content?.text,
    payload.data?.message
  ]
  for (const candidate of directPaths) {
    if (typeof candidate === 'string' && candidate.trim()) return candidate
  }
  if (payload.content && typeof payload.content === 'object') {
    const nested = extractTextFromEvent(payload.content)
    if (nested) return nested
  }

  // Fallback: recursively scan nested objects/arrays for common text fields.
  if (payload && typeof payload === 'object') {
    const preferredKeys = new Set(['text', 'content', 'answer', 'output', 'delta', 'message', 'result'])
    const queue = [payload]
    const seen = new Set()
    while (queue.length) {
      const current = queue.shift()
      if (!current || typeof current !== 'object') continue
      if (seen.has(current)) continue
      seen.add(current)

      if (Array.isArray(current)) {
        for (const item of current) queue.push(item)
        continue
      }

      for (const [key, value] of Object.entries(current)) {
        if (typeof value === 'string' && preferredKeys.has(key) && value.trim()) return value
        if (value && typeof value === 'object') queue.push(value)
      }
    }
  }

  return ''
}

function buildAuthorizationHeader(rawToken) {
  const normalized = String(rawToken || '')
    .replace(/^Bearer\s+/i, '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/\s+/g, '')
    .trim()

  const asciiToken = normalized.replace(/[^\x21-\x7E]/g, '')

  if (!asciiToken) {
    throw new Error('Token 为空，请在右侧重新填写有效 Token。')
  }

  return `Bearer ${asciiToken}`
}

async function requestAgentStream(prompt, onDelta) {
  const projectIdAsNumber = Number(agentConfig.projectId)
  const queryContent = {
    prompt: [
      {
        type: 'text',
        content: {
          text: prompt
        }
      }
    ]
  }
  if (uploadedExcelFileId.value) {
    queryContent.files = [
      {
        file_id: uploadedExcelFileId.value,
        file_name: selectedExcelName.value || undefined
      }
    ]
  }
  const body = {
    content: {
      query: queryContent
    },
    type: 'query',
    session_id: agentConfig.sessionId,
    project_id: Number.isNaN(projectIdAsNumber) ? agentConfig.projectId : projectIdAsNumber
  }
  if (uploadedExcelFileId.value) {
    body.file_id = uploadedExcelFileId.value
    body.file_ids = [uploadedExcelFileId.value]
  }

  const response = await fetch(AGENT_API_ENDPOINT, {
    method: 'POST',
    headers: {
      Authorization: buildAuthorizationHeader(agentConfig.token),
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
  let eventCount = 0
  const eventSamples = []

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
      eventCount += 1
      if (eventSamples.length < 3) eventSamples.push(dataLine.slice(0, 240))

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
    eventCount += 1
    if (eventSamples.length < 3) eventSamples.push(tail.slice(0, 240))
    try {
      const parsed = JSON.parse(tail)
      const text = extractTextFromEvent(parsed)
      if (text) onDelta(text)
    } catch {
      onDelta(tail)
    }
  }

  return {
    eventCount,
    eventSamples
  }
}

async function buildPromptWithExcel(userText) {
  if (!selectedExcelFile.value) return userText

  if (!uploadedExcelFileId.value) {
    throw new Error('Excel 文件尚未上传成功，请稍后重试。')
  }

  const file = selectedExcelFile.value

  return `${userText}

[系统补充指令]
${AGENT_NO_FILE_TOOL_RULE}

[用户上传表格]
文件名: ${file.name}
file_id: ${uploadedExcelFileId.value}

请使用 file_id 读取完整表格并完成报价，不要再尝试读取本地路径文件。
`
}

function resolveSheetNameFromText(text, sheetNames) {
  const normalize = value => String(value || '').toLowerCase().replace(/\s+/g, '')
  const normalizedInput = normalize(text)
  const byName = sheetNames.find(name => normalizedInput.includes(normalize(name)))
  if (byName) return byName

  const idxMatch = String(text || '').match(/(?:sheet|工作表)\s*([0-9]{1,3})/i)
  if (!idxMatch) return sheetNames[0] || ''
  const index = Number(idxMatch[1])
  if (!Number.isFinite(index) || index < 1) return sheetNames[0] || ''

  const byExactAlias = sheetNames.find(name => {
    const normalizedName = normalize(name)
    return normalizedName === `sheet${index}` || normalizedName === `工作表${index}`
  })
  if (byExactAlias) return byExactAlias

  return sheetNames[index - 1] || sheetNames[0] || ''
}

function resolveRequestedRowCount(text) {
  const rowMatch = String(text || '').match(/(?:前|头|top)?\s*([0-9]{1,4})\s*行/i)
  if (!rowMatch) return 10
  const count = Number(rowMatch[1])
  if (!Number.isFinite(count)) return 10
  return Math.max(1, Math.min(count, 50))
}

async function buildLocalExcelFallbackReply(userText) {
  if (!selectedExcelFile.value) return ''
  const file = selectedExcelFile.value
  const buffer = await file.arrayBuffer()
  const workbook = XLSX.read(buffer, { type: 'array' })
  const sheetNames = workbook.SheetNames || []
  if (!sheetNames.length) return '本地回退失败：Excel 中没有可读取工作表。'

  const targetSheet = resolveSheetNameFromText(userText, sheetNames)
  const rowCount = resolveRequestedRowCount(userText)
  const sheet = workbook.Sheets[targetSheet]
  if (!sheet) return `本地回退失败：未找到工作表 ${targetSheet}。`

  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' })
  const sampled = rows.slice(0, rowCount)
  const previewLines = sampled.map((row, index) => {
    const cells = Array.isArray(row) ? row : []
    const normalizedCells = cells
      .slice(0, 16)
      .map(cell => String(cell ?? '').replace(/\r?\n/g, ' ').trim().slice(0, 120))
    return `${index + 1}\t${normalizedCells.join('\t')}`
  })

  return [
    '后端上下文超限，已切换本地读取结果：',
    `文件：${file.name}`,
    `工作表：${targetSheet}`,
    `展示行数：${sampled.length}/${rows.length}`,
    '',
    '行号\t数据',
    ...previewLines
  ].join('\n')
}

async function buildLocalDraftItemsFromExcel(userText) {
  if (!selectedExcelFile.value) return []
  const file = selectedExcelFile.value
  const buffer = await file.arrayBuffer()
  const workbook = XLSX.read(buffer, { type: 'array' })
  const sheetNames = workbook.SheetNames || []
  if (!sheetNames.length) return []

  const targetSheet = resolveSheetNameFromText(userText, sheetNames)
  const sheet = workbook.Sheets[targetSheet]
  if (!sheet) return []

  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' })
  if (!rows.length) return []

  const headerRow = rows.find(row => Array.isArray(row) && row.some(cell => String(cell || '').trim())) || []
  const norm = v => String(v || '').trim().toLowerCase()
  const headerNorm = headerRow.map(norm)

  const nameIndex = headerNorm.findIndex(v => /材料|名称|项目/.test(v))
  const specIndex = headerNorm.findIndex(v => /规格|型号/.test(v))
  const unitIndex = headerNorm.findIndex(v => /单位/.test(v))
  const qtyIndex = headerNorm.findIndex(v => /数量|工程量|用量/.test(v))

  const dataStart = rows.indexOf(headerRow) + 1
  const dataRows = rows.slice(dataStart, dataStart + 300)
  const items = []
  for (const row of dataRows) {
    const cells = Array.isArray(row) ? row : []
    const name = String(nameIndex >= 0 ? cells[nameIndex] ?? '' : cells[0] ?? '').trim()
    if (!name) continue
    const quantity = toNumberLike(qtyIndex >= 0 ? cells[qtyIndex] : 1, 1)
    items.push({
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      name,
      spec: String(specIndex >= 0 ? cells[specIndex] ?? '' : '').trim(),
      quantity,
      unit: String(unitIndex >= 0 ? cells[unitIndex] ?? '项' : '项').trim() || '项',
      unitPrice: 0,
      remark: ''
    })
  }

  return items.slice(0, 200)
}

async function handleSend() {
  const text = userInput.value.trim()
  if (!text || isRequesting.value) return

  activeNav.value = 'quote'
  addMessage('user', text)
  userInput.value = ''

  if (!agentConfig.token || !agentConfig.sessionId || !agentConfig.projectId) {
    addMessage('assistant', '请先在右侧填写并保存 Token、Session ID、Project ID，再发送消息。')
    return
  }

  isRequesting.value = true
  const assistantId = addMessage('assistant', '')
  let fullText = ''
  let prompt = ''

  if (selectedExcelFile.value && !uploadedExcelFileId.value) {
    updateMessageText(
      assistantId,
      '检测到已选择 Excel 但尚未上传，正在上传后重试...'
    )
    try {
      isUploadingExcel.value = true
      uploadedExcelFileId.value = await uploadExcelToBackend(selectedExcelFile.value)
    } catch (uploadError) {
      updateMessageText(
        assistantId,
        `Excel 上传失败：${uploadError instanceof Error ? uploadError.message : '未知错误'}`
      )
      isRequesting.value = false
      return
    } finally {
      isUploadingExcel.value = false
    }
  }

  const consumeStream = async () => {
    const streamMeta = await requestAgentStream(prompt, (chunk) => {
      if (!chunk) return
      fullText += chunk
      updateMessageText(assistantId, fullText)
    })
    if (!fullText.trim()) {
      const samples = Array.isArray(streamMeta?.eventSamples) ? streamMeta.eventSamples : []
      const debugBlock = samples.length
        ? `\n调试片段：\n${samples.map((item, idx) => `${idx + 1}. ${item}`).join('\n')}`
        : ''
      updateMessageText(
        assistantId,
        `智能体已响应，但未返回可展示文本。共收到事件 ${streamMeta?.eventCount ?? 0} 条。可能是后端返回结构与当前解析规则不一致。${debugBlock}`
      )
    }

    if (fullText.trim()) {
      const aiItems = parseQuoteItemsFromAssistantText(fullText)
      if (aiItems.length) {
        draft.items.splice(0, draft.items.length, ...aiItems)
        showDemandForm.value = true
        hasCalculated.value = false
      }
    }

  }

  try {
    prompt = await buildPromptWithExcel(text)
    await consumeStream()
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : '未知错误'
    if (String(errorMessage).includes('context_window_exceeded')) {
      try {
        const previousSessionId = agentConfig.sessionId
        agentConfig.sessionId = generateSessionId()
        persistAgentConfig()
        saveCurrentSessionSnapshot()
        fullText = ''
        updateMessageText(assistantId, '检测到上下文超限，正在自动切换新会话重试...')
        await consumeStream()
        if (fullText.trim()) return
        updateMessageText(
          assistantId,
          `已自动切换新会话（${previousSessionId} -> ${agentConfig.sessionId}），但仍未返回可展示文本。`
        )
      } catch (retryError) {
        const retryMessage = retryError instanceof Error ? retryError.message : '未知错误'
        updateMessageText(assistantId, `智能体请求失败：${retryMessage}`)
      }
    } else {
      updateMessageText(assistantId, `智能体请求失败：${errorMessage}`)
    }
  } finally {
    isRequesting.value = false
  }
}

function startNewSession() {
  activeNav.value = 'new'
  createAndOpenSession()
}

function showHistory() {
  activeNav.value = 'history'
  isHistoryDrawerOpen.value = true
}

function openQuotePanel() {
  activeNav.value = 'quote'
  isHistoryDrawerOpen.value = false
  quotePanelRef.value?.scrollIntoView({ behavior: 'smooth', block: 'start' })
}

function openAgentSettings() {
  activeNav.value = 'settings'
  isAgentDrawerOpen.value = true
  nextTick(() => {
    agentTokenRef.value?.focus()
  })
}

function closeAgentSettings() {
  isAgentDrawerOpen.value = false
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

async function uploadExcelToBackend(file) {
  const headers = {}
  if (agentConfig.token?.trim()) {
    headers.Authorization = buildAuthorizationHeader(agentConfig.token)
  }

  const uploadEndpoints = [
    FILE_UPLOAD_ENDPOINT,
    '/api/upload',
    '/files/upload'
  ]
  let lastError = ''

  for (const endpoint of uploadEndpoints) {
    try {
      const formData = new FormData()
      formData.append('file', file, file.name)

      const response = await fetch(endpoint, {
        method: 'POST',
        headers,
        body: formData
      })

      const rawText = await response.text()
      let parsed = null
      try {
        parsed = rawText ? JSON.parse(rawText) : null
      } catch {
        parsed = null
      }

      if (!response.ok) {
        const errorText = parsed?.message || parsed?.error || rawText || response.statusText
        lastError = `上传失败(${response.status}) ${errorText}`
        if (response.status === 404) continue
        throw new Error(lastError)
      }

      const fileId =
        parsed?.file_id ||
        parsed?.data?.file_id ||
        parsed?.result?.file_id ||
        parsed?.id ||
        ''

      if (!fileId) {
        lastError = '上传接口未返回 file_id，请检查后端响应结构。'
        continue
      }

      return String(fileId)
    } catch (error) {
      lastError = error instanceof Error ? error.message : '未知错误'
    }
  }

  throw new Error(lastError || '上传失败：未找到可用上传接口。')
}

async function handleExcelSelected(event) {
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
  selectedExcelFile.value = file
  uploadedExcelFileId.value = ''
  showDemandForm.value = false
  isUploadingExcel.value = true
  addMessage('assistant', `已添加 Excel 文件：${file.name}，正在上传到后端...`)
  try {
    uploadedExcelFileId.value = await uploadExcelToBackend(file)
    addMessage('assistant', `Excel 上传完成。file_id: ${uploadedExcelFileId.value}。请发送“开始报价”。`)
  } catch (error) {
    addMessage('assistant', `Excel 上传失败：${error instanceof Error ? error.message : '未知错误'}`)
  } finally {
    isUploadingExcel.value = false
  }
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
  showDemandForm.value = true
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

watch(
  [
    messages,
    () => draft.projectName,
    () => draft.taxRate,
    () => draft.items,
    showDemandForm,
    selectedExcelName,
    uploadedExcelFileId
  ],
  () => {
    saveCurrentSessionSnapshot()
  },
  { deep: true }
)

loadAgentConfig()
loadSessions()
</script>
