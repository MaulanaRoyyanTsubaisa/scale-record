import { zodResolver } from '@hookform/resolvers/zod'
import {
  BarChart3,
  CheckCircle2,
  ClipboardList,
  FileSpreadsheet,
  FileText,
  X,
  Lock,
  LogOut,
  Pencil,
  Plus,
  Printer,
  Scale,
  ShieldCheck,
  Trash2,
  UserCog,
  Users,
} from 'lucide-react'
import jsPDF from 'jspdf'
import autoTable from 'jspdf-autotable'
import { useEffect, useMemo, useState } from 'react'
import { useForm } from 'react-hook-form'
import * as XLSX from 'xlsx'
import { z } from 'zod'
import { isSupabaseConfigured, supabase } from './lib/supabase'

type Role = 'admin' | 'operator' | 'shipping' | 'chief'
type ChargingStatus = 'draft' | 'submitted' | 'confirmed'

type UserProfile = {
  id: string
  name: string
  email: string
  role: Role
  active: boolean
}

type WeighingItem = {
  id: string
  chargingId: string
  sequence: number
  operatorWeight: number
  finalWeight: number
  note: string
  correctionNote?: string
}

type Charging = {
  id: string
  number: string
  productName: string
  groupCode: string
  picName: string
  operatorName: string
  status: ChargingStatus
  createdAt: string
  submittedAt?: string
  confirmedAt?: string
}

type AuditLog = {
  id: string
  actor: string
  action: string
  target: string
  createdAt: string
}

type DbStatus = 'local' | 'connecting' | 'online' | 'schema-missing' | 'error'
type ToastTone = 'success' | 'info' | 'error'

type ToastMessage = {
  id: string
  title: string
  description?: string
  tone: ToastTone
}

type DbCharging = {
  id: string
  number: string
  product_name: string | null
  group_code: string
  pic_name: string
  operator_name: string
  status: ChargingStatus
  created_at: string
  submitted_at: string | null
  confirmed_at: string | null
}

type DbWeighingItem = {
  id: string
  charging_id: string
  sequence: number
  operator_weight: number
  final_weight: number
  note: string
  correction_note: string | null
}

type DbAuditLog = {
  id: string
  actor_name: string
  action: string
  target: string
  created_at: string
}

const roleLabels: Record<Role, string> = {
  admin: 'Admin',
  operator: 'Operator',
  shipping: 'Shipping',
  chief: 'Chief',
}

const statusLabels: Record<ChargingStatus, string> = {
  draft: 'Sedang berjalan',
  submitted: 'Menunggu Shipping',
  confirmed: 'Terkonfirmasi',
}

const starterUsers: UserProfile[] = [
  { id: 'u-operator', name: 'Operator', email: 'operator@gmail.com', role: 'operator', active: true },
  { id: 'u-shipping', name: 'Shipping', email: 'shipping@gmail.com', role: 'shipping', active: true },
  { id: 'u-chief', name: 'Chief', email: 'chief@gmail.com', role: 'chief', active: true },
]

const loginAccounts = [
  { email: 'operator@gmail.com', password: 'op123', userId: 'u-operator' },
  { email: 'shipping@gmail.com', password: 'ship123', userId: 'u-shipping' },
  { email: 'chief@gmail.com', password: 'chief123', userId: 'u-chief' },
]

const loginStorageKey = 'daikii-current-user-id'

const starterChargings: Charging[] = [
  {
    id: 'chg-1',
    number: 'CH-1101',
    productName: 'AD12.1 SHIN',
    groupCode: 'A',
    picName: 'Agus',
    operatorName: 'Raka Operator',
    status: 'submitted',
    createdAt: new Date(Date.now() - 1000 * 60 * 32).toISOString(),
    submittedAt: new Date(Date.now() - 1000 * 60 * 25).toISOString(),
  },
  {
    id: 'chg-2',
    number: 'CH-1098',
    productName: 'AD12.1 SHIN',
    groupCode: 'B',
    picName: 'Sari',
    operatorName: 'Raka Operator',
    status: 'confirmed',
    createdAt: new Date(Date.now() - 1000 * 60 * 130).toISOString(),
    submittedAt: new Date(Date.now() - 1000 * 60 * 118).toISOString(),
    confirmedAt: new Date(Date.now() - 1000 * 60 * 95).toISOString(),
  },
]

const starterItems: WeighingItem[] = [
  { id: 'item-1', chargingId: 'chg-1', sequence: 1, operatorWeight: 520, finalWeight: 520, note: 'Tumpukan awal' },
  { id: 'item-2', chargingId: 'chg-1', sequence: 2, operatorWeight: 498, finalWeight: 498, note: '' },
  { id: 'item-3', chargingId: 'chg-1', sequence: 3, operatorWeight: 506, finalWeight: 506, note: '' },
  { id: 'item-4', chargingId: 'chg-2', sequence: 1, operatorWeight: 511, finalWeight: 511, note: '' },
  {
    id: 'item-5',
    chargingId: 'chg-2',
    sequence: 2,
    operatorWeight: 499,
    finalWeight: 501,
    note: '',
    correctionNote: 'Hasil timbang ulang shipping.',
  },
]

const itemSchema = z.object({
  weight: z.number().positive('Berat wajib lebih dari 0'),
  note: z.string().max(120, 'Catatan maksimal 120 karakter').optional(),
})

const accountSchema = z.object({
  name: z.string().min(3, 'Nama minimal 3 karakter'),
  role: z.enum(['admin', 'operator', 'shipping', 'chief']),
})

type ItemForm = z.infer<typeof itemSchema>
type AccountForm = z.infer<typeof accountSchema>
type LoginForm = {
  email: string
  password: string
}

const formatKg = (value: number) => `${new Intl.NumberFormat('id-ID').format(value)} kg`

const formatDate = (value: string) =>
  new Intl.DateTimeFormat('id-ID', {
    dateStyle: 'medium',
    timeStyle: 'short',
  }).format(new Date(value))

const makeId = (prefix: string) => `${prefix}-${crypto.randomUUID()}`

const mapCharging = (row: DbCharging): Charging => ({
  id: row.id,
  number: row.number,
  productName: row.product_name ?? 'AD12.1 SHIN',
  groupCode: row.group_code,
  picName: row.pic_name,
  operatorName: row.operator_name,
  status: row.status,
  createdAt: row.created_at,
  submittedAt: row.submitted_at ?? undefined,
  confirmedAt: row.confirmed_at ?? undefined,
})

const mapItem = (row: DbWeighingItem): WeighingItem => ({
  id: row.id,
  chargingId: row.charging_id,
  sequence: row.sequence,
  operatorWeight: Number(row.operator_weight),
  finalWeight: Number(row.final_weight),
  note: row.note ?? '',
  correctionNote: row.correction_note ?? undefined,
})

const mapAudit = (row: DbAuditLog): AuditLog => ({
  id: row.id,
  actor: row.actor_name,
  action: row.action,
  target: row.target,
  createdAt: row.created_at,
})

function App() {
  const [currentUser, setCurrentUser] = useState<UserProfile | null>(() => {
    const savedUserId = window.localStorage.getItem(loginStorageKey)
    return starterUsers.find((user) => user.id === savedUserId && user.active) ?? null
  })
  const [activeView, setActiveView] = useState<Role>('operator')
  const [users, setUsers] = useState(starterUsers)
  const [chargings, setChargings] = useState(starterChargings)
  const [items, setItems] = useState(starterItems)
  const [dbStatus, setDbStatus] = useState<DbStatus>(isSupabaseConfigured ? 'connecting' : 'local')
  const [dbMessage, setDbMessage] = useState('')
  const [toasts, setToasts] = useState<ToastMessage[]>([])
  const [auditLogs, setAuditLogs] = useState<AuditLog[]>([
    {
      id: 'log-1',
      actor: 'Dina Shipping',
      action: 'Konfirmasi charging',
      target: 'CH-1098',
      createdAt: new Date(Date.now() - 1000 * 60 * 95).toISOString(),
    },
  ])

  const isDbOnline = dbStatus === 'online' && Boolean(supabase)

  useEffect(() => {
    if (currentUser && currentUser.role !== 'admin') {
      setActiveView(currentUser.role)
    }
  }, [currentUser])

  const showToast = (title: string, description?: string, tone: ToastTone = 'success') => {
    const id = makeId('toast')
    setToasts((list) => [{ id, title, description, tone }, ...list].slice(0, 4))
    window.setTimeout(() => {
      setToasts((list) => list.filter((toast) => toast.id !== id))
    }, 3200)
  }

  useEffect(() => {
    if (!supabase) {
      setDbStatus('local')
      return
    }

    let cancelled = false

    async function loadSupabaseData(showConnecting = false) {
      if (showConnecting) setDbStatus('connecting')
      const [chargingResult, itemResult, auditResult] = await Promise.all([
        supabase!.from('chargings').select('id,number,product_name,group_code,pic_name,operator_name,status,created_at,submitted_at,confirmed_at').order('created_at', {
          ascending: false,
        }),
        supabase!.from('weighing_items').select('id,charging_id,sequence,operator_weight,final_weight,note,correction_note').order('sequence'),
        supabase!.from('audit_logs').select('id,actor_name,action,target,created_at').order('created_at', { ascending: false }).limit(50),
      ])

      if (cancelled) return

      const firstError = chargingResult.error ?? itemResult.error ?? auditResult.error
      if (firstError) {
        const missing = firstError.message.toLowerCase().includes('could not find the table')
        setDbStatus(missing ? 'schema-missing' : 'error')
        setDbMessage(firstError.message)
        return
      }

      setChargings((chargingResult.data ?? []).map(mapCharging))
      setItems((itemResult.data ?? []).map(mapItem))
      setAuditLogs((auditResult.data ?? []).map(mapAudit))
      setDbStatus('online')
      setDbMessage('Supabase tersambung. Data demo tersimpan di database.')
    }

    loadSupabaseData(true)

    const channel = supabase
      .channel('demo-timbang-ingot')
      .on('postgres_changes', { event: '*', schema: 'public', table: 'chargings' }, () => loadSupabaseData())
      .on('postgres_changes', { event: '*', schema: 'public', table: 'weighing_items' }, () => loadSupabaseData())
      .subscribe()
    const syncTimer = window.setInterval(() => {
      loadSupabaseData()
    }, 2000)

    return () => {
      cancelled = true
      window.clearInterval(syncTimer)
      supabase?.removeChannel(channel)
    }
  }, [])

  const loginAs = (user: UserProfile) => {
    window.localStorage.setItem(loginStorageKey, user.id)
    setCurrentUser(user)
    setActiveView(user.role)
  }

  const logout = () => {
    window.localStorage.removeItem(loginStorageKey)
    setCurrentUser(null)
    setActiveView('operator')
  }

  const addAudit = async (action: string, target: string, actor = currentUser?.name ?? 'System') => {
    if (isDbOnline) {
      const { data, error } = await supabase!
        .from('audit_logs')
        .insert({ actor_name: actor, action, target })
        .select('id,actor_name,action,target,created_at')
        .single()
      if (!error && data) {
        setAuditLogs((logs) => [mapAudit(data), ...logs])
        return
      }
    }

    setAuditLogs((logs) => [
      {
        id: makeId('log'),
        actor,
        action,
        target,
        createdAt: new Date().toISOString(),
      },
      ...logs,
    ])
  }

  const activeOperatorNames = useMemo(
    () => new Set(users.filter((user) => user.active && user.role === 'operator').map((user) => user.name)),
    [users],
  )
  const monitorableChargings = useMemo(
    () =>
      chargings.filter(
        (charging) =>
          charging.status !== 'draft' ||
          (activeOperatorNames.has(charging.operatorName) && items.some((item) => item.chargingId === charging.id)),
      ),
    [activeOperatorNames, chargings, items],
  )

  const totals = useMemo(() => {
    const monitorableIds = new Set(monitorableChargings.map((charging) => charging.id))
    const totalWeight = items
      .filter((item) => monitorableIds.has(item.chargingId))
      .reduce((sum, item) => sum + item.finalWeight, 0)
    const draft = monitorableChargings.filter((charging) => charging.status === 'draft').length
    const submitted = monitorableChargings.filter((charging) => charging.status === 'submitted').length
    const confirmed = monitorableChargings.filter((charging) => charging.status === 'confirmed').length
    return { totalWeight, draft, submitted, confirmed, count: monitorableChargings.length }
  }, [items, monitorableChargings])

  const roleViews: Role[] =
    currentUser?.role === 'admin' ? ['admin', 'operator', 'shipping', 'chief'] : currentUser ? [currentUser.role] : []

  if (!currentUser) {
    return (
      <>
        <LoginView users={users} loginAs={loginAs} showToast={showToast} />
        <ToastStack toasts={toasts} dismiss={(id) => setToasts((list) => list.filter((toast) => toast.id !== id))} />
      </>
    )
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">
            <Scale size={24} />
          </div>
          <div>
            <span>DAikii</span>
            <strong>Timbang Ingot</strong>
          </div>
        </div>

        <div className="role-switcher account-card">
          <span>Akun login</span>
          <div className="account-summary">
            {roleIcon(currentUser.role)}
            <div>
              <strong>{currentUser.name}</strong>
              <small>{currentUser.email}</small>
            </div>
          </div>
        </div>

        <nav className="nav-list">
          {roleViews.map((role) => (
            <button
              className={activeView === role ? 'nav-item active' : 'nav-item'}
              key={role}
              onClick={() => setActiveView(role)}
              type="button"
            >
              {roleIcon(role)}
              <span>{roleLabels[role]}</span>
            </button>
          ))}
        </nav>

        <div className="sidebar-footer">
          <div>
            <span>Backend demo</span>
            <strong>{dbStatusLabel(dbStatus)}</strong>
          </div>
          <button className="icon-button" type="button" title="Logout" onClick={logout}>
            <LogOut size={18} />
          </button>
        </div>
      </aside>

      <main className="workspace">
        {dbStatus !== 'local' && (
          <div className={`connection-banner ${dbStatus}`}>
            <strong>{dbStatusLabel(dbStatus)}</strong>
            <span>
              {dbStatus === 'schema-missing'
                ? 'Jalankan supabase/schema.sql di SQL Editor Supabase, lalu refresh halaman.'
                : dbMessage || 'Memeriksa koneksi Supabase...'}
            </span>
          </div>
        )}

        <header className="topbar">
          <div>
            <span className="eyebrow">PT Aluminium Demo</span>
            <h1>Sistem timbang ingot aluminium</h1>
          </div>
          <div className="user-chip">
            {roleIcon(currentUser.role)}
            <div>
              <span>{roleLabels[currentUser.role]}</span>
              <strong>{currentUser.email}</strong>
            </div>
          </div>
        </header>

        <section className="metrics-grid">
          <MetricCard icon={<ClipboardList />} label="Sedang berjalan" value={totals.draft.toString()} tone="mint" />
          <MetricCard icon={<Scale />} label="Total berat final" value={formatKg(totals.totalWeight)} tone="amber" />
          <MetricCard icon={<FileText />} label="Menunggu shipping" value={totals.submitted.toString()} tone="coral" />
          <MetricCard icon={<CheckCircle2 />} label="Terkonfirmasi" value={totals.confirmed.toString()} tone="blue" />
        </section>

        {activeView === 'operator' && (
          <OperatorView
            currentUser={currentUser}
            chargings={chargings}
            items={items}
            addAudit={addAudit}
            isDbOnline={isDbOnline}
            setChargings={setChargings}
            setItems={setItems}
            showToast={showToast}
          />
        )}
        {activeView === 'shipping' && (
          <ShippingView
            chargings={monitorableChargings}
            items={items}
            currentUser={currentUser}
            addAudit={addAudit}
            isDbOnline={isDbOnline}
            setChargings={setChargings}
            setItems={setItems}
            showToast={showToast}
          />
        )}
        {activeView === 'chief' && <ChiefView chargings={monitorableChargings} items={items} showToast={showToast} />}
        {activeView === 'admin' && (
          <AdminView
            users={users}
            auditLogs={auditLogs}
            setUsers={setUsers}
            addAudit={addAudit}
            showToast={showToast}
          />
        )}
      </main>
      <ToastStack toasts={toasts} dismiss={(id) => setToasts((list) => list.filter((toast) => toast.id !== id))} />
    </div>
  )
}

function roleIcon(role: Role) {
  const icons = {
    admin: <UserCog size={18} />,
    operator: <Scale size={18} />,
    shipping: <ShieldCheck size={18} />,
    chief: <BarChart3 size={18} />,
  }
  return icons[role]
}

function dbStatusLabel(status: DbStatus) {
  const labels: Record<DbStatus, string> = {
    local: 'Local state',
    connecting: 'Menghubungkan',
    online: 'Supabase online',
    'schema-missing': 'Schema belum ada',
    error: 'Supabase error',
  }
  return labels[status]
}

function ToastStack({ toasts, dismiss }: { toasts: ToastMessage[]; dismiss: (id: string) => void }) {
  return (
    <div className="toast-stack" aria-live="polite" aria-atomic="true">
      {toasts.map((toast) => (
        <div className={`toast-card ${toast.tone}`} key={toast.id}>
          <div>
            <strong>{toast.title}</strong>
            {toast.description && <span>{toast.description}</span>}
          </div>
          <button type="button" title="Tutup notifikasi" onClick={() => dismiss(toast.id)}>
            <X size={16} />
          </button>
        </div>
      ))}
    </div>
  )
}

function MetricCard({
  icon,
  label,
  value,
  tone,
}: {
  icon: React.ReactNode
  label: string
  value: string
  tone: 'mint' | 'amber' | 'coral' | 'blue'
}) {
  return (
    <div className={`metric-card ${tone}`}>
      <div className="metric-icon">{icon}</div>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  )
}

function LoginView({
  users,
  loginAs,
  showToast,
}: {
  users: UserProfile[]
  loginAs: (user: UserProfile) => void
  showToast: (title: string, description?: string, tone?: ToastTone) => void
}) {
  const loginForm = useForm<LoginForm>({
    defaultValues: { email: '', password: '' },
  })
  const [message, setMessage] = useState('')

  const submitLogin = (formValue: LoginForm) => {
    const email = formValue.email.trim().toLowerCase()
    const account = loginAccounts.find((item) => item.email === email && item.password === formValue.password)
    const user = account ? users.find((item) => item.id === account.userId && item.active) : undefined

    if (!user) {
      setMessage('Email atau sandi tidak sesuai.')
      showToast('Login gagal', 'Periksa email dan sandi akun.', 'error')
      return
    }

    setMessage('')
    loginAs(user)
    loginForm.reset({ email: '', password: '' })
    showToast('Login berhasil', `Masuk sebagai ${roleLabels[user.role]}.`)
  }

  return (
    <main className="login-page">
      <section className="login-shell">
        <div className="login-brand">
          <div className="brand-mark">
            <Scale size={24} />
          </div>
          <div>
            <span className="eyebrow">DAikii</span>
            <h1>Timbang Ingot</h1>
          </div>
        </div>

        <form className="login-panel" onSubmit={loginForm.handleSubmit(submitLogin)}>
          <div>
            <span className="eyebrow">Login akun</span>
            <h2>Masuk sesuai role</h2>
          </div>

          <label>
            Email
            <input autoFocus type="email" placeholder="nama@gmail.com" {...loginForm.register('email', { required: true })} />
          </label>
          <label>
            Sandi
            <input type="password" placeholder="Masukkan sandi" {...loginForm.register('password', { required: true })} />
          </label>

          <button className="primary-button" type="submit">
            <Lock size={18} />
            Login
          </button>
          {message && <p className="inline-message error">{message}</p>}
        </form>
      </section>
    </main>
  )
}

function OperatorView({
  currentUser,
  chargings,
  items,
  addAudit,
  isDbOnline,
  setChargings,
  setItems,
  showToast,
}: {
  currentUser: UserProfile
  chargings: Charging[]
  items: WeighingItem[]
  addAudit: (action: string, target: string, actor?: string) => Promise<void>
  isDbOnline: boolean
  setChargings: React.Dispatch<React.SetStateAction<Charging[]>>
  setItems: React.Dispatch<React.SetStateAction<WeighingItem[]>>
  showToast: (title: string, description?: string, tone?: ToastTone) => void
}) {
  const [groupCode, setGroupCode] = useState('A')
  const [picName, setPicName] = useState('')
  const [productName, setProductName] = useState('')
  const [chargingNumber, setChargingNumber] = useState(`CH-${new Date().getHours()}${new Date().getMinutes()}`)
  const [draftItems, setDraftItems] = useState<WeighingItem[]>([])
  const [activeDraftId, setActiveDraftId] = useState('')
  const [draftPage, setDraftPage] = useState(1)
  const [editingItem, setEditingItem] = useState<WeighingItem | null>(null)
  const [message, setMessage] = useState('')

  const itemForm = useForm<ItemForm>({
    resolver: zodResolver(itemSchema),
    defaultValues: { weight: 500, note: '' },
  })
  const editForm = useForm<ItemForm>({
    resolver: zodResolver(itemSchema),
    defaultValues: { weight: 500, note: '' },
  })

  const operatorChargings = chargings.filter((charging) => charging.operatorName === currentUser.name)
  const draftTotal = draftItems.reduce((sum, item) => sum + item.operatorWeight, 0)
  const draftPageSize = 10
  const draftPageCount = Math.max(1, Math.ceil(draftItems.length / draftPageSize))
  const visibleDraftItems = draftItems.slice((draftPage - 1) * draftPageSize, draftPage * draftPageSize)

  useEffect(() => {
    if (activeDraftId) return
    const latestDraft = operatorChargings
      .filter((charging) => charging.status === 'draft')
      .sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime())[0]

    if (!latestDraft) return

    setActiveDraftId(latestDraft.id)
    setGroupCode(latestDraft.groupCode)
    setPicName(latestDraft.picName === 'Belum diisi' ? '' : latestDraft.picName)
    setProductName(latestDraft.productName)
    setChargingNumber(latestDraft.number)
    setDraftItems(items.filter((item) => item.chargingId === latestDraft.id).sort((a, b) => a.sequence - b.sequence))
    setDraftPage(1)
  }, [activeDraftId, items, operatorChargings])

  useEffect(() => {
    if (!activeDraftId) return
    const activeDraft = chargings.find((charging) => charging.id === activeDraftId && charging.status === 'draft')
    if (!activeDraft) return

    setDraftItems(items.filter((item) => item.chargingId === activeDraft.id).sort((a, b) => a.sequence - b.sequence))
  }, [activeDraftId, chargings, items])

  const changeGroup = (nextGroup: string) => {
    setGroupCode(nextGroup)
  }

  const getDraftMetadata = () => ({
    number: chargingNumber.trim().toUpperCase(),
    productName: productName.trim().toUpperCase() || 'AD12.1 SHIN',
    picName: picName.trim() || 'Belum diisi',
  })

  const ensureDraftCharging = async () => {
    const metadata = getDraftMetadata()
    if (!metadata.number) {
      setMessage('Nomor charging wajib diisi sebelum tambah timbang.')
      return null
    }
    const duplicate = chargings.some(
      (charging) => charging.id !== activeDraftId && charging.number.toUpperCase() === metadata.number,
    )
    if (duplicate) {
      setMessage('Nomor charging sudah ada di demo ini.')
      return null
    }

    const existingDraft = activeDraftId ? chargings.find((charging) => charging.id === activeDraftId) : undefined
    if (existingDraft) {
      const updatedDraft = {
        ...existingDraft,
        number: metadata.number,
        productName: metadata.productName,
        groupCode,
        picName: metadata.picName,
      }

      if (isDbOnline) {
        const { error } = await supabase!
          .from('chargings')
          .update({
            number: metadata.number,
            product_name: metadata.productName,
            group_code: groupCode,
            pic_name: metadata.picName,
          })
          .eq('id', existingDraft.id)

        if (error) {
          setMessage(error.message)
          showToast('Draft gagal diperbarui', error.message, 'error')
          return null
        }
      }

      setChargings((list) => list.map((charging) => (charging.id === updatedDraft.id ? updatedDraft : charging)))
      return updatedDraft
    }

    const createdAt = new Date().toISOString()
    let nextDraft: Charging = {
      id: makeId('chg'),
      number: metadata.number,
      productName: metadata.productName,
      groupCode,
      picName: metadata.picName,
      operatorName: currentUser.name,
      status: 'draft',
      createdAt,
    }

    if (isDbOnline) {
      const { data, error } = await supabase!
        .from('chargings')
        .insert({
          number: metadata.number,
          product_name: metadata.productName,
          group_code: groupCode,
          pic_name: metadata.picName,
          operator_name: currentUser.name,
          status: 'draft',
        })
        .select('id,number,product_name,group_code,pic_name,operator_name,status,created_at,submitted_at,confirmed_at')
        .single()

      if (error || !data) {
        setMessage(error?.message ?? 'Gagal menyimpan draft ke Supabase.')
        showToast('Draft gagal disimpan', error?.message, 'error')
        return null
      }
      nextDraft = mapCharging(data)
    }

    setActiveDraftId(nextDraft.id)
    setChargings((list) => [nextDraft, ...list])
    return nextDraft
  }

  const upsertDraftItem = async (formValue: ItemForm) => {
    setMessage('')
    const draftCharging = await ensureDraftCharging()
    if (!draftCharging) return

    const nextSequence = draftItems.length + 1
    let nextItem: WeighingItem = {
      id: makeId('draft'),
      chargingId: draftCharging.id,
      sequence: nextSequence,
      operatorWeight: formValue.weight,
      finalWeight: formValue.weight,
      note: formValue.note ?? '',
    }

    if (isDbOnline) {
      const { data, error } = await supabase!
        .from('weighing_items')
        .insert({
          charging_id: draftCharging.id,
          sequence: nextSequence,
          operator_weight: formValue.weight,
          final_weight: formValue.weight,
          note: formValue.note ?? '',
        })
        .select('id,charging_id,sequence,operator_weight,final_weight,note,correction_note')
        .single()

      if (error || !data) {
        setMessage(error?.message ?? 'Gagal menyimpan item timbang.')
        showToast('Item gagal disimpan', error?.message, 'error')
        return
      }
      nextItem = mapItem(data)
    }

    setDraftItems((list) => [
      ...list,
      nextItem,
    ])
    setItems((list) => [nextItem, ...list])
    setDraftPage(Math.ceil((draftItems.length + 1) / draftPageSize))
    itemForm.reset({ weight: 500, note: '' })
    showToast('Item timbang ditambahkan', `Item nomor ${draftItems.length + 1} masuk ke draft.`)
  }

  const editDraftItem = (item: WeighingItem) => {
    setEditingItem(item)
    editForm.reset({ weight: item.operatorWeight, note: item.note })
  }

  const saveEditedItem = (formValue: ItemForm) => {
    if (!editingItem) return
    if (isDbOnline) {
      supabase!
        .from('weighing_items')
        .update({
          operator_weight: formValue.weight,
          final_weight: formValue.weight,
          note: formValue.note ?? '',
        })
        .eq('id', editingItem.id)
        .then(({ error }) => {
          if (error) showToast('Item gagal diperbarui', error.message, 'error')
        })
    }
    setDraftItems((list) =>
      list.map((item) =>
        item.id === editingItem.id
          ? {
              ...item,
              operatorWeight: formValue.weight,
              finalWeight: formValue.weight,
              note: formValue.note ?? '',
            }
          : item,
      ),
    )
    setItems((list) =>
      list.map((item) =>
        item.id === editingItem.id
          ? {
              ...item,
              operatorWeight: formValue.weight,
              finalWeight: formValue.weight,
              note: formValue.note ?? '',
            }
          : item,
      ),
    )
    setEditingItem(null)
    showToast('Item timbang diperbarui', `Item nomor ${editingItem.sequence} berhasil diedit.`)
  }

  const deleteDraftItem = async (id: string) => {
    const nextDraftItems = draftItems.filter((item) => item.id !== id).map((item, index) => ({ ...item, sequence: index + 1 }))
    if (isDbOnline) {
      const { error } = await supabase!
        .from('weighing_items')
        .delete()
        .eq('id', id)
      if (error) {
        showToast('Item gagal dihapus', error.message, 'error')
        return
      }

      if (nextDraftItems.length === 0 && activeDraftId) {
        const { error: chargingError } = await supabase!.from('chargings').delete().eq('id', activeDraftId)
        if (chargingError) {
          showToast('Draft gagal dihapus', chargingError.message, 'error')
          return
        }
      } else {
        await Promise.all(
          nextDraftItems.map((item) =>
            supabase!
              .from('weighing_items')
              .update({ sequence: item.sequence })
              .eq('id', item.id),
          ),
        )
      }
    }
    setDraftItems(nextDraftItems)
    setItems((list) =>
      list
        .filter((item) => item.id !== id)
        .map((item) => {
          const updatedDraftItem = nextDraftItems.find((draftItem) => draftItem.id === item.id)
          return updatedDraftItem ?? item
        }),
    )
    if (nextDraftItems.length === 0 && activeDraftId) {
      setChargings((list) => list.filter((charging) => charging.id !== activeDraftId))
      setActiveDraftId('')
      setPicName('')
      setProductName('')
      setChargingNumber(`CH-${Math.floor(1000 + Math.random() * 8999)}`)
      setMessage('')
      setDraftPage(1)
      showToast('Draft charging dihapus', 'Tidak ada item tersisa, draft tidak ditampilkan di Shipping.', 'info')
      return
    }
    setDraftPage((page) => Math.min(page, Math.max(1, Math.ceil((draftItems.length - 1) / draftPageSize))))
    showToast('Item timbang dihapus', 'Nomor urut item sudah disusun ulang.', 'info')
  }

  const submitCharging = async () => {
    const number = chargingNumber.trim().toUpperCase()
    const duplicate = chargings.some((charging) => charging.id !== activeDraftId && charging.number.toUpperCase() === number)
    if (!number) {
      setMessage('Nomor charging wajib diisi.')
      return
    }
    if (!picName) {
      setMessage('Nama PIC wajib diketik sebelum submit.')
      return
    }
    const normalizedProductName = productName.trim().toUpperCase()
    if (!normalizedProductName) {
      setMessage('Nama produk wajib diisi.')
      return
    }
    if (duplicate) {
      setMessage('Nomor charging sudah ada di demo ini.')
      return
    }
    if (draftItems.length === 0) {
      setMessage('Masukkan minimal satu berat timbangan.')
      return
    }

    const draftCharging = await ensureDraftCharging()
    if (!draftCharging) return

    const submittedAt = new Date().toISOString()
    let nextCharging: Charging = {
      ...draftCharging,
      number,
      productName: normalizedProductName,
      groupCode,
      picName,
      status: 'submitted',
      submittedAt,
    }

    if (isDbOnline) {
      const { data, error } = await supabase!
        .from('chargings')
        .update({
          number,
          product_name: normalizedProductName,
          group_code: groupCode,
          pic_name: picName,
          operator_name: currentUser.name,
          status: 'submitted',
          submitted_at: submittedAt,
        })
        .eq('id', draftCharging.id)
        .select('id,number,product_name,group_code,pic_name,operator_name,status,created_at,submitted_at,confirmed_at')
        .single()

      if (error || !data) {
        setMessage(error?.message ?? 'Gagal menyimpan charging ke Supabase.')
        showToast('Gagal submit charging', error?.message, 'error')
        return
      }

      nextCharging = mapCharging(data)
    }

    setChargings((list) => list.map((charging) => (charging.id === nextCharging.id ? nextCharging : charging)))
    await addAudit('Submit charging ke shipping', number)
    setActiveDraftId('')
    setDraftItems([])
    setDraftPage(1)
    setChargingNumber(`CH-${Math.floor(1000 + Math.random() * 8999)}`)
    setMessage('Charging terkirim ke shipping secara realtime demo.')
    showToast('Charging berhasil disubmit', `${number} terkirim ke Shipping.`)
  }

  return (
    <div className="content-grid two-columns">
      <section className="panel">
        <div className="panel-heading">
          <div>
            <span className="eyebrow">Operator</span>
            <h2>Input charging baru</h2>
          </div>
          <span className="status-pill submitted">Realtime demo</span>
        </div>

        <div className="form-grid">
          <label>
            Grup
            <select value={groupCode} onChange={(event) => changeGroup(event.target.value)}>
              <option value="A">Grup A</option>
              <option value="B">Grup B</option>
              <option value="C">Grup C</option>
            </select>
          </label>
          <label>
            PIC
            <input placeholder="Ketik nama PIC" value={picName} onChange={(event) => setPicName(event.target.value)} />
          </label>
          <label>
            Nomor charging
            <input value={chargingNumber} onChange={(event) => setChargingNumber(event.target.value)} />
          </label>
          <label>
            Nama produk
            <input
              placeholder="AD12.1 SHIN"
              value={productName}
              onChange={(event) => setProductName(event.target.value.toUpperCase())}
            />
          </label>
        </div>

        <form className="weight-form" onSubmit={itemForm.handleSubmit(upsertDraftItem)}>
          <label>
            Berat kg
            <input type="number" step="0.01" {...itemForm.register('weight', { valueAsNumber: true })} />
            {itemForm.formState.errors.weight && <small>{itemForm.formState.errors.weight.message}</small>}
          </label>
          <label>
            Catatan
            <input placeholder="Opsional" {...itemForm.register('note')} />
            {itemForm.formState.errors.note && <small>{itemForm.formState.errors.note.message}</small>}
          </label>
          <button className="primary-button" type="submit">
            <Plus size={18} />
            Tambah timbang
          </button>
        </form>

        <div className="table-wrap compact-table">
          <table>
            <thead>
              <tr>
                <th>No</th>
                <th>Berat</th>
                <th>Catatan</th>
                <th>Aksi</th>
              </tr>
            </thead>
            <tbody>
              {visibleDraftItems.map((item) => (
                <tr key={item.id}>
                  <td>{item.sequence}</td>
                  <td>{formatKg(item.operatorWeight)}</td>
                  <td>{item.note || '-'}</td>
                  <td>
                    <div className="row-actions">
                      <button type="button" title="Edit item" onClick={() => editDraftItem(item)}>
                        <Pencil size={16} />
                      </button>
                      <button type="button" title="Hapus item" onClick={() => deleteDraftItem(item.id)}>
                        <Trash2 size={16} />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
              {draftItems.length === 0 && (
                <tr>
                  <td colSpan={4}>Belum ada item timbang.</td>
                </tr>
              )}
            </tbody>
          </table>
        </div>

        {draftItems.length > draftPageSize && (
          <div className="pagination-bar">
            <span>
              Halaman {draftPage} dari {draftPageCount} - tampil {visibleDraftItems.length} dari {draftItems.length} item
            </span>
            <div>
              <button
                className="secondary-button"
                disabled={draftPage === 1}
                type="button"
                onClick={() => setDraftPage((page) => Math.max(1, page - 1))}
              >
                Sebelumnya
              </button>
              <button
                className="secondary-button"
                disabled={draftPage === draftPageCount}
                type="button"
                onClick={() => setDraftPage((page) => Math.min(draftPageCount, page + 1))}
              >
                Berikutnya
              </button>
            </div>
          </div>
        )}

        <div className="submit-bar">
          <div>
            <span>{draftItems.length} item</span>
            <strong>{formatKg(draftTotal)}</strong>
          </div>
          <button className="primary-button" type="button" onClick={submitCharging}>
            <FileText size={18} />
            Submit charging
          </button>
        </div>
        {message && <p className="inline-message">{message}</p>}
      </section>

      <ChargingList title="Riwayat operator" chargings={operatorChargings} items={items} />

      {editingItem && (
        <div className="modal-backdrop" role="dialog" aria-modal="true" aria-labelledby="edit-item-title">
          <form className="modal-card" onSubmit={editForm.handleSubmit(saveEditedItem)}>
            <div className="modal-heading">
              <div>
                <span className="eyebrow">Edit data timbang</span>
                <h2 id="edit-item-title">Item nomor {editingItem.sequence}</h2>
              </div>
              <button className="icon-button" type="button" title="Tutup popup" onClick={() => setEditingItem(null)}>
                <X size={18} />
              </button>
            </div>

            <label>
              Berat kg
              <input autoFocus type="number" step="0.01" {...editForm.register('weight', { valueAsNumber: true })} />
              {editForm.formState.errors.weight && <small>{editForm.formState.errors.weight.message}</small>}
            </label>

            <label>
              Catatan
              <input placeholder="Opsional" {...editForm.register('note')} />
              {editForm.formState.errors.note && <small>{editForm.formState.errors.note.message}</small>}
            </label>

            <div className="modal-actions">
              <button className="secondary-button" type="button" onClick={() => setEditingItem(null)}>
                Batal
              </button>
              <button className="primary-button" type="submit">
                <Pencil size={18} />
                Simpan perubahan
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  )
}

function ShippingView({
  chargings,
  items,
  currentUser,
  addAudit,
  isDbOnline,
  setChargings,
  setItems,
  showToast,
}: {
  chargings: Charging[]
  items: WeighingItem[]
  currentUser: UserProfile
  addAudit: (action: string, target: string, actor?: string) => Promise<void>
  isDbOnline: boolean
  setChargings: React.Dispatch<React.SetStateAction<Charging[]>>
  setItems: React.Dispatch<React.SetStateAction<WeighingItem[]>>
  showToast: (title: string, description?: string, tone?: ToastTone) => void
}) {
  const queue = [...chargings].sort((a, b) => {
    const statusOrder: Record<ChargingStatus, number> = { draft: 0, submitted: 1, confirmed: 2 }
    return statusOrder[a.status] - statusOrder[b.status] || new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime()
  })
  const [selectedId, setSelectedId] = useState(queue[0]?.id ?? '')
  const [confirmingCharging, setConfirmingCharging] = useState<Charging | null>(null)
  const selected = queue.find((charging) => charging.id === selectedId) ?? queue[0]
  const selectedItems = items.filter((item) => item.chargingId === selected?.id).sort((a, b) => a.sequence - b.sequence)
  const total = selectedItems.reduce((sum, item) => sum + item.finalWeight, 0)
  const canEditShipping = selected?.status === 'submitted'

  const updateShippingItem = async (itemId: string, finalWeight: number, correctionNote: string) => {
    if (isDbOnline) {
      await supabase!
        .from('weighing_items')
        .update({
          final_weight: finalWeight,
          correction_note: correctionNote,
        })
        .eq('id', itemId)
    }

    setItems((list) =>
      list.map((item) =>
        item.id === itemId
          ? {
              ...item,
              finalWeight,
              correctionNote,
            }
          : item,
      ),
    )
    showToast('Data shipping diperbarui', 'Berat final/catatan koreksi berhasil disimpan.', 'info')
  }

  const confirmCharging = async (chargingToConfirm: Charging, chargingItems: WeighingItem[]) => {
    const hasInvalidCorrection = chargingItems.some(
      (item) => item.finalWeight !== item.operatorWeight && !(item.correctionNote ?? '').trim(),
    )
    if (hasInvalidCorrection) {
      alert('Koreksi berat wajib memiliki catatan shipping.')
      showToast('Catatan koreksi wajib diisi', 'Isi catatan untuk berat yang dikoreksi.', 'error')
      return
    }
    const confirmedAt = new Date().toISOString()
    if (isDbOnline) {
      const { error } = await supabase!
        .from('chargings')
        .update({
          status: 'confirmed',
          confirmed_at: confirmedAt,
        })
        .eq('id', chargingToConfirm.id)

      if (error) {
        alert(error.message)
        showToast('Gagal konfirmasi charging', error.message, 'error')
        return
      }
    }

    setChargings((list) =>
      list.map((charging) =>
        charging.id === chargingToConfirm.id
          ? {
              ...charging,
              status: 'confirmed',
              confirmedAt,
            }
          : charging,
      ),
    )
    await addAudit('Konfirmasi charging', chargingToConfirm.number, currentUser.name)
    setConfirmingCharging(null)
    showToast('Charging dikonfirmasi', `${chargingToConfirm.number} berhasil dikunci.`)
  }

  const confirmingItems = confirmingCharging
    ? items.filter((item) => item.chargingId === confirmingCharging.id).sort((a, b) => a.sequence - b.sequence)
    : []
  const confirmingTotal = confirmingItems.reduce((sum, item) => sum + item.finalWeight, 0)

  const printSelectedCharging = () => {
    if (!selected) return
    const printableRows = selectedItems
      .map(
        (item) => `
          <tr>
            <td>${item.sequence}</td>
            <td>${formatKg(item.operatorWeight)}</td>
            <td>${formatKg(item.finalWeight)}</td>
            <td>${item.note || '-'}</td>
            <td>${item.correctionNote || '-'}</td>
          </tr>
        `,
      )
      .join('')
    const printWindow = window.open('', '_blank', 'width=900,height=700')
    if (!printWindow) return
    printWindow.document.write(`
      <!doctype html>
      <html>
        <head>
          <title>Laporan ${selected.number}</title>
          <style>
            body { font-family: Arial, sans-serif; color: #172421; margin: 28px; }
            h1 { margin: 0 0 6px; font-size: 24px; }
            p { margin: 4px 0; }
            .summary { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin: 20px 0; }
            .box { border: 1px solid #d7e3df; padding: 10px; border-radius: 6px; }
            .box span { display: block; color: #586b66; font-size: 12px; font-weight: 700; text-transform: uppercase; }
            .box strong { display: block; margin-top: 4px; font-size: 18px; }
            table { width: 100%; border-collapse: collapse; margin-top: 18px; }
            th, td { border: 1px solid #d7e3df; padding: 9px; text-align: left; font-size: 13px; }
            th { background: #edf7f2; text-transform: uppercase; font-size: 11px; }
            .footer { margin-top: 34px; display: grid; grid-template-columns: 1fr 1fr; gap: 50px; }
            .sign { min-height: 88px; border-bottom: 1px solid #172421; }
            @media print { button { display: none; } body { margin: 18px; } }
          </style>
        </head>
        <body>
          <h1>Laporan Timbang Ingot Aluminium</h1>
          <p>Nomor charging: <strong>${selected.number}</strong></p>
          <p>Nama produk: <strong>${selected.productName}</strong></p>
          <p>Dicetak: ${formatDate(new Date().toISOString())}</p>
          <div class="summary">
            <div class="box"><span>Grup</span><strong>${selected.groupCode}</strong></div>
            <div class="box"><span>Nama Produk</span><strong>${selected.productName}</strong></div>
            <div class="box"><span>PIC</span><strong>${selected.picName}</strong></div>
            <div class="box"><span>Status</span><strong>${statusLabels[selected.status]}</strong></div>
            <div class="box"><span>Operator</span><strong>${selected.operatorName}</strong></div>
            <div class="box"><span>Total Item</span><strong>${selectedItems.length}</strong></div>
            <div class="box"><span>Total Berat</span><strong>${formatKg(total)}</strong></div>
          </div>
          <table>
            <thead>
              <tr>
                <th>No</th>
                <th>Berat Operator</th>
                <th>Berat Final</th>
                <th>Catatan Operator</th>
                <th>Catatan Shipping</th>
              </tr>
            </thead>
            <tbody>${printableRows}</tbody>
          </table>
          <div class="footer">
            <div><p>Shipping</p><div class="sign"></div></div>
            <div><p>Chief</p><div class="sign"></div></div>
          </div>
          <script>window.onload = () => { window.print(); window.onafterprint = () => window.close(); }</script>
        </body>
      </html>
    `)
    printWindow.document.close()
    showToast('Print charging dibuka', `${selected.number} siap dicetak.`, 'info')
  }

  return (
    <div className="content-grid shipping-layout">
      <section className="panel">
        <div className="panel-heading">
          <div>
            <span className="eyebrow">Shipping</span>
            <h2>Antrian double check</h2>
          </div>
        </div>
        <div className="queue-list">
          {queue.map((charging) => (
            <button
              className={selected?.id === charging.id ? 'queue-item active' : 'queue-item'}
              key={charging.id}
              type="button"
              onClick={() => setSelectedId(charging.id)}
            >
              <div>
                <strong>{charging.number}</strong>
                <span>
                  {charging.productName} - Grup {charging.groupCode} - {charging.picName}
                </span>
              </div>
              <span className={`status-pill ${charging.status}`}>{statusLabels[charging.status]}</span>
            </button>
          ))}
        </div>
      </section>

      <section className="panel detail-panel">
        {selected ? (
          <>
            <div className="panel-heading">
              <div>
                <span className="eyebrow">Detail charging</span>
                <h2>{selected.number}</h2>
              </div>
              <div className="toolbar">
                <button type="button" onClick={printSelectedCharging}>
                  <Printer size={18} />
                  Print charging
                </button>
                <button
                  className="primary-button"
                  disabled={!canEditShipping}
                  type="button"
                  onClick={() => setConfirmingCharging(selected)}
                >
                  <CheckCircle2 size={18} />
                  Konfirmasi
                </button>
              </div>
            </div>
            {selected.status === 'draft' && (
              <p className="inline-message">
                Charging ini masih berjalan di operator. Shipping bisa monitor, lalu double check setelah operator submit.
              </p>
            )}
            <div className="detail-summary">
              <span>{selected.operatorName}</span>
              <span>{selectedItems.length} item</span>
              <strong>{formatKg(total)}</strong>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>No</th>
                    <th>Operator</th>
                    <th>Catatan Operator</th>
                    <th>Final shipping</th>
                    <th>Catatan koreksi</th>
                  </tr>
                </thead>
                <tbody>
                  {selectedItems.map((item) => (
                    <tr key={item.id}>
                      <td>{item.sequence}</td>
                      <td>{formatKg(item.operatorWeight)}</td>
                      <td>{item.note || '-'}</td>
                      <td>
                        <input
                          disabled={!canEditShipping}
                          type="number"
                          value={item.finalWeight}
                          onChange={(event) =>
                            updateShippingItem(item.id, Number(event.target.value), item.correctionNote ?? '')
                          }
                        />
                      </td>
                      <td>
                        <input
                          disabled={!canEditShipping}
                          placeholder={item.finalWeight !== item.operatorWeight ? 'Wajib diisi' : 'Opsional'}
                          value={item.correctionNote ?? ''}
                          onChange={(event) => updateShippingItem(item.id, item.finalWeight, event.target.value)}
                        />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        ) : (
          <div className="empty-state">Belum ada charging masuk.</div>
        )}
      </section>

      {confirmingCharging && (
        <div className="modal-backdrop" role="dialog" aria-modal="true" aria-labelledby="confirm-charging-title">
          <div className="modal-card confirm-card">
            <div className="modal-heading">
              <div>
                <span className="eyebrow">Konfirmasi shipping</span>
                <h2 id="confirm-charging-title">Konfirmasi {confirmingCharging.number}?</h2>
              </div>
              <button className="icon-button" type="button" title="Tutup popup" onClick={() => setConfirmingCharging(null)}>
                <X size={18} />
              </button>
            </div>

            <p className="confirm-copy">
              Pastikan data timbang sudah cocok sebelum charging dikunci sebagai terkonfirmasi.
            </p>

            <div className="confirm-summary">
              <div>
                <span>Produk</span>
                <strong>{confirmingCharging.productName}</strong>
              </div>
              <div>
                <span>Total Berat</span>
                <strong>{formatKg(confirmingTotal)}</strong>
              </div>
              <div>
                <span>Total Item</span>
                <strong>{confirmingItems.length} item</strong>
              </div>
              <div>
                <span>Grup / PIC</span>
                <strong>
                  Grup {confirmingCharging.groupCode} / {confirmingCharging.picName}
                </strong>
              </div>
            </div>

            <div className="confirm-note">
              <CheckCircle2 size={18} />
              <span>Setelah dikonfirmasi, operator tidak bisa mengubah charging ini.</span>
            </div>

            <div className="modal-actions">
              <button className="secondary-button" type="button" onClick={() => setConfirmingCharging(null)}>
                Batal
              </button>
              <button
                className="primary-button"
                type="button"
                onClick={() => confirmCharging(confirmingCharging, confirmingItems)}
              >
                <CheckCircle2 size={18} />
                Ya, konfirmasi
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}

function ChiefView({
  chargings,
  items,
  showToast,
}: {
  chargings: Charging[]
  items: WeighingItem[]
  showToast: (title: string, description?: string, tone?: ToastTone) => void
}) {
  const [statusFilter, setStatusFilter] = useState<'all' | ChargingStatus>('all')
  const [groupFilter, setGroupFilter] = useState('all')
  const [selectedId, setSelectedId] = useState('')
  const filtered = chargings.filter((charging) => {
    const statusMatches = statusFilter === 'all' || charging.status === statusFilter
    const groupMatches = groupFilter === 'all' || charging.groupCode === groupFilter
    return statusMatches && groupMatches
  })

  const rows = filtered.map((charging) => {
    const chargingItems = items.filter((item) => item.chargingId === charging.id)
    return {
      ...charging,
      itemCount: chargingItems.length,
      totalWeight: chargingItems.reduce((sum, item) => sum + item.finalWeight, 0),
    }
  })
  const selected = rows.find((row) => row.id === selectedId) ?? rows[0]
  const selectedItems = selected
    ? items.filter((item) => item.chargingId === selected.id).sort((a, b) => a.sequence - b.sequence)
    : []
  const selectedTotal = selectedItems.reduce((sum, item) => sum + item.finalWeight, 0)

  const exportExcel = () => {
    const reportRows = rows.map((row, index) => ({
      No: index + 1,
      'Nomor Charging': row.number,
      'Nama Produk': row.productName,
      Grup: `Grup ${row.groupCode}`,
      PIC: row.picName,
      Status: statusLabels[row.status],
      'Jumlah Item': row.itemCount,
      'Total Kg': row.totalWeight,
      'Tanggal Dibuat': formatDate(row.createdAt),
    }))
    const worksheet = XLSX.utils.aoa_to_sheet([
      ['Laporan Timbang Ingot Aluminium'],
      [`Dicetak: ${formatDate(new Date().toISOString())}`],
      [`Filter Status: ${statusFilter === 'all' ? 'Semua' : statusLabels[statusFilter]}`],
      [`Filter Grup: ${groupFilter === 'all' ? 'Semua grup' : `Grup ${groupFilter}`}`],
      [],
    ])

    XLSX.utils.sheet_add_json(worksheet, reportRows, {
      origin: 'A6',
      skipHeader: false,
    })

    worksheet['!cols'] = [
      { wch: 6 },
      { wch: 18 },
      { wch: 22 },
      { wch: 12 },
      { wch: 18 },
      { wch: 20 },
      { wch: 12 },
      { wch: 14 },
      { wch: 24 },
    ]
    worksheet['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } }]

    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Laporan Charging')
    XLSX.writeFile(workbook, 'laporan-timbang-ingot.xlsx')
    showToast('Excel berhasil dibuat', 'Laporan charging tersimpan sebagai .xlsx.')
  }

  const exportPdf = () => {
    const doc = new jsPDF()
    doc.text('Laporan Timbang Ingot Aluminium', 14, 16)
    autoTable(doc, {
      startY: 24,
      head: [['Charging', 'Produk', 'Grup', 'PIC', 'Status', 'Item', 'Total Kg']],
      body: rows.map((row) => [
        row.number,
        row.productName,
        row.groupCode,
        row.picName,
        statusLabels[row.status],
        row.itemCount,
        row.totalWeight,
      ]),
    })
    doc.save('laporan-timbang-ingot.pdf')
    showToast('PDF berhasil dibuat', 'Laporan charging tersimpan sebagai PDF.')
  }

  const printSelectedCharging = () => {
    if (!selected) return
    const printableRows = selectedItems
      .map(
        (item) => `
          <tr>
            <td>${item.sequence}</td>
            <td>${formatKg(item.operatorWeight)}</td>
            <td>${formatKg(item.finalWeight)}</td>
            <td>${item.note || '-'}</td>
            <td>${item.correctionNote || '-'}</td>
          </tr>
        `,
      )
      .join('')
    const printWindow = window.open('', '_blank', 'width=900,height=700')
    if (!printWindow) return
    printWindow.document.write(`
      <!doctype html>
      <html>
        <head>
          <title>Monitoring ${selected.number}</title>
          <style>
            body { font-family: Arial, sans-serif; color: #172421; margin: 28px; }
            h1 { margin: 0 0 6px; font-size: 24px; }
            p { margin: 4px 0; }
            .summary { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin: 20px 0; }
            .box { border: 1px solid #d7e3df; padding: 10px; border-radius: 6px; }
            .box span { display: block; color: #586b66; font-size: 12px; font-weight: 700; text-transform: uppercase; }
            .box strong { display: block; margin-top: 4px; font-size: 18px; }
            table { width: 100%; border-collapse: collapse; margin-top: 18px; }
            th, td { border: 1px solid #d7e3df; padding: 9px; text-align: left; font-size: 13px; }
            th { background: #edf7f2; text-transform: uppercase; font-size: 11px; }
            .footer { margin-top: 34px; display: grid; grid-template-columns: 1fr 1fr; gap: 50px; }
            .sign { min-height: 88px; border-bottom: 1px solid #172421; }
            @media print { button { display: none; } body { margin: 18px; } }
          </style>
        </head>
        <body>
          <h1>Monitoring Timbang Ingot Aluminium</h1>
          <p>Nomor charging: <strong>${selected.number}</strong></p>
          <p>Nama produk: <strong>${selected.productName}</strong></p>
          <p>Dicetak: ${formatDate(new Date().toISOString())}</p>
          <div class="summary">
            <div class="box"><span>Grup</span><strong>${selected.groupCode}</strong></div>
            <div class="box"><span>PIC</span><strong>${selected.picName}</strong></div>
            <div class="box"><span>Status</span><strong>${statusLabels[selected.status]}</strong></div>
            <div class="box"><span>Operator</span><strong>${selected.operatorName}</strong></div>
            <div class="box"><span>Total Item</span><strong>${selectedItems.length}</strong></div>
            <div class="box"><span>Total Berat</span><strong>${formatKg(selectedTotal)}</strong></div>
          </div>
          <table>
            <thead>
              <tr>
                <th>No</th>
                <th>Berat Operator</th>
                <th>Berat Final</th>
                <th>Catatan Operator</th>
                <th>Catatan Shipping</th>
              </tr>
            </thead>
            <tbody>${printableRows}</tbody>
          </table>
          <div class="footer">
            <div><p>Chief</p><div class="sign"></div></div>
            <div><p>Mengetahui</p><div class="sign"></div></div>
          </div>
          <script>window.onload = () => { window.print(); window.onafterprint = () => window.close(); }</script>
        </body>
      </html>
    `)
    printWindow.document.close()
    showToast('Print charging dibuka', `${selected.number} siap dicetak.`, 'info')
  }

  return (
    <div className="content-grid shipping-layout">
      <section className="panel">
        <div className="panel-heading">
          <div>
            <span className="eyebrow">Chief</span>
            <h2>Monitoring charging</h2>
          </div>
        </div>

        <div className="filters chief-filters">
          <label>
            Status
            <select value={statusFilter} onChange={(event) => setStatusFilter(event.target.value as 'all' | ChargingStatus)}>
              <option value="all">Semua</option>
              <option value="draft">Sedang berjalan</option>
              <option value="submitted">Menunggu Shipping</option>
              <option value="confirmed">Terkonfirmasi</option>
            </select>
          </label>
          <label>
            Grup
            <select value={groupFilter} onChange={(event) => setGroupFilter(event.target.value)}>
              <option value="all">Semua grup</option>
              <option value="A">Grup A</option>
              <option value="B">Grup B</option>
              <option value="C">Grup C</option>
            </select>
          </label>
        </div>

        <div className="toolbar report-toolbar">
          <button type="button" onClick={exportPdf}>
            <FileText size={18} />
            PDF
          </button>
          <button type="button" onClick={exportExcel}>
            <FileSpreadsheet size={18} />
            Excel
          </button>
          <button type="button" onClick={printSelectedCharging} disabled={!selected}>
            <Printer size={18} />
            Print pilihan
          </button>
        </div>

        <div className="queue-list">
          {rows.map((row) => (
            <button
              className={selected?.id === row.id ? 'queue-item active' : 'queue-item'}
              key={row.id}
              type="button"
              onClick={() => setSelectedId(row.id)}
            >
              <div>
                <strong>{row.number}</strong>
                <span>
                  {row.productName} - Grup {row.groupCode} - {row.picName}
                </span>
                <span>
                  {row.itemCount} item - {formatKg(row.totalWeight)}
                </span>
              </div>
              <span className={`status-pill ${row.status}`}>{statusLabels[row.status]}</span>
            </button>
          ))}
          {rows.length === 0 && <div className="empty-state compact-empty">Belum ada data untuk filter ini.</div>}
        </div>
      </section>

      <section className="panel detail-panel">
        {selected ? (
          <>
            <div className="panel-heading">
              <div>
                <span className="eyebrow">Detail charging</span>
                <h2>{selected.number}</h2>
              </div>
              <div className="toolbar">
                <button type="button" onClick={printSelectedCharging}>
                  <Printer size={18} />
                  Print charging
                </button>
              </div>
            </div>
            <div className="detail-summary">
              <span>{selected.operatorName}</span>
              <span>{selectedItems.length} item</span>
              <strong>{formatKg(selectedTotal)}</strong>
            </div>
            <div className="confirm-summary chief-summary">
              <div>
                <span>Produk</span>
                <strong>{selected.productName}</strong>
              </div>
              <div>
                <span>Grup / PIC</span>
                <strong>
                  Grup {selected.groupCode} / {selected.picName}
                </strong>
              </div>
              <div>
                <span>Status</span>
                <strong>{statusLabels[selected.status]}</strong>
              </div>
              <div>
                <span>Waktu dibuat</span>
                <strong>{formatDate(selected.createdAt)}</strong>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>No</th>
                    <th>Operator</th>
                    <th>Catatan Operator</th>
                    <th>Final shipping</th>
                    <th>Catatan koreksi</th>
                  </tr>
                </thead>
                <tbody>
                  {selectedItems.map((item) => (
                    <tr key={item.id}>
                      <td>{item.sequence}</td>
                      <td>{formatKg(item.operatorWeight)}</td>
                      <td>{item.note || '-'}</td>
                      <td>{formatKg(item.finalWeight)}</td>
                      <td>{item.correctionNote || '-'}</td>
                    </tr>
                  ))}
                  {selectedItems.length === 0 && (
                    <tr>
                      <td colSpan={5}>Belum ada item timbang.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </>
        ) : (
          <div className="empty-state">Pilih charging untuk melihat rincian.</div>
        )}
      </section>
    </div>
  )
}

function AdminView({
  users,
  auditLogs,
  setUsers,
  addAudit,
  showToast,
}: {
  users: UserProfile[]
  auditLogs: AuditLog[]
  setUsers: React.Dispatch<React.SetStateAction<UserProfile[]>>
  addAudit: (action: string, target: string, actor?: string) => Promise<void>
  showToast: (title: string, description?: string, tone?: ToastTone) => void
}) {
  const accountForm = useForm<AccountForm>({
    resolver: zodResolver(accountSchema),
    defaultValues: { name: '', role: 'operator' },
  })

  const addUser = async (formValue: AccountForm) => {
    setUsers((list) => [
      { id: makeId('user'), active: true, email: `${formValue.name.toLowerCase().replace(/\s+/g, '.')}@demo.local`, ...formValue },
      ...list,
    ])
    await addAudit('Tambah akun demo', formValue.name, 'Admin Demo')
    accountForm.reset({ name: '', role: 'operator' })
    showToast('Akun demo ditambahkan', `${formValue.name} dibuat sebagai ${roleLabels[formValue.role]}.`)
  }

  return (
    <div className="content-grid two-columns">
      <section className="panel">
        <div className="panel-heading">
          <div>
            <span className="eyebrow">Admin</span>
            <h2>Master akun demo</h2>
          </div>
          <Lock size={20} />
        </div>

        <form className="admin-form" onSubmit={accountForm.handleSubmit(addUser)}>
          <label>
            Nama akun
            <input placeholder="Nama user" {...accountForm.register('name')} />
            {accountForm.formState.errors.name && <small>{accountForm.formState.errors.name.message}</small>}
          </label>
          <label>
            Role
            <select {...accountForm.register('role')}>
              <option value="operator">Operator</option>
              <option value="shipping">Shipping</option>
              <option value="chief">Chief</option>
              <option value="admin">Admin</option>
            </select>
          </label>
          <button className="primary-button" type="submit">
            <Users size={18} />
            Tambah akun
          </button>
        </form>

        <div className="master-grid single">
          <div>
            <h3>Akun</h3>
            {users.map((user) => (
              <div className="mini-row" key={user.id}>
                <span>{user.name}</span>
                <strong>{roleLabels[user.role]}</strong>
              </div>
            ))}
          </div>
        </div>
      </section>

      <section className="panel">
        <div className="panel-heading">
          <div>
            <span className="eyebrow">Audit log</span>
            <h2>Jejak aktivitas</h2>
          </div>
        </div>
        <div className="audit-list">
          {auditLogs.map((log) => (
            <div className="audit-item" key={log.id}>
              <div>
                <strong>{log.action}</strong>
                <span>
                  {log.target} oleh {log.actor}
                </span>
              </div>
              <time>{formatDate(log.createdAt)}</time>
            </div>
          ))}
        </div>
      </section>
    </div>
  )
}

function ChargingList({
  title,
  chargings,
  items,
}: {
  title: string
  chargings: Charging[]
  items: WeighingItem[]
}) {
  const rows = chargings.map((charging) => {
    const chargingItems = items.filter((item) => item.chargingId === charging.id)
    return {
      ...charging,
      itemCount: chargingItems.length,
      totalWeight: chargingItems.reduce((sum, item) => sum + item.finalWeight, 0),
    }
  })

  return (
    <section className="panel">
      <div className="panel-heading">
        <div>
          <span className="eyebrow">Monitoring</span>
          <h2>{title}</h2>
        </div>
      </div>
      <ReportTable rows={rows} />
    </section>
  )
}

function ReportTable({
  rows,
}: {
  rows: Array<Charging & { itemCount: number; totalWeight: number }>
}) {
  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Charging</th>
            <th>Produk</th>
            <th>Grup</th>
            <th>PIC</th>
            <th>Status</th>
            <th>Item</th>
            <th>Total</th>
            <th>Waktu</th>
          </tr>
        </thead>
        <tbody>
          {rows.map((row) => (
            <tr key={row.id}>
              <td>{row.number}</td>
              <td>{row.productName}</td>
              <td>{row.groupCode}</td>
              <td>{row.picName}</td>
              <td>
                <span className={`status-pill ${row.status}`}>{statusLabels[row.status]}</span>
              </td>
              <td>{row.itemCount}</td>
              <td>{formatKg(row.totalWeight)}</td>
              <td>{formatDate(row.createdAt)}</td>
            </tr>
          ))}
          {rows.length === 0 && (
            <tr>
              <td colSpan={7}>Belum ada data untuk filter ini.</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  )
}

export default App
