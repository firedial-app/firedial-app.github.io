// Throwaway: does sign-in, silent renewal and reading synced files work from a web page?
// Shows counts, sizes, hosts and errors only: no names, no URLs, no email address, no token.
// It only reads, and sends nothing to anyone but Google or Microsoft.

const PROVIDERS = {
  google: {
    authorize: 'https://accounts.google.com/o/oauth2/v2/auth',
    clientId: '1038355405247-4echthvrb5abpm3naqq5orti46i1e4t9.apps.googleusercontent.com',
    scope: 'https://www.googleapis.com/auth/drive.appdata'
  },
  microsoft: {
    authorize: 'https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize',
    clientId: 'f84b935e-2b29-4c4f-a85b-2cf30aebc9a0',
    scope: 'Files.ReadWrite.AppFolder User.Read'
  }
}
const REDIRECT = `${location.origin}/mobile/`
const RENEWAL = 15_000 // ms before a silent renewal counts as blocked
const GRAPH = 'https://graph.microsoft.com/v1.0'

const keep = sessionStorage
const log = (text) => {
  const line = document.createElement('li')
  line.textContent = text
  document.querySelector('#log').append(line)
}

function authUrl(name, prompt, state) {
  const { authorize, clientId, scope } = PROVIDERS[name]
  const hint = keep.getItem('hint') ?? ''
  const url = new URL(authorize)
  url.search = new URLSearchParams({
    client_id: clientId,
    response_type: 'token',
    redirect_uri: REDIRECT,
    scope,
    state,
    prompt,
    ...(hint && prompt === 'none' ? { login_hint: hint } : {})
  }).toString()
  return url.href
}

function signIn(name, prompt) {
  const state = crypto.randomUUID()
  keep.setItem('asked', JSON.stringify({ name, state, prompt }))
  location.assign(authUrl(name, prompt, state))
}

async function get(url, token, how = 'json') {
  const response = await fetch(url, token ? { headers: { Authorization: `Bearer ${token}` } } : {})
  if (!response.ok) throw new Error(`${response.status} ${(await response.text()).slice(0, 200)}`)
  return { body: await response[how](), host: new URL(response.url).host }
}

// One step: its result or its error, and the next ones go on.
async function step(what, task) {
  const start = performance.now()
  try {
    log(`OK ${what}: ${await task()} (${Math.round(performance.now() - start)} ms)`)
  } catch (error) {
    log(`FAILED ${what}: ${error}`)
  }
}

const summary = (names) => {
  const previews = names.filter((name) => name.startsWith('thumb-')).length
  return `${names.length} files, ${previews} previews, state.json ${names.includes('state.json') ? 'there' : 'missing'}, icons.json ${names.includes('icons.json') ? 'there' : 'missing'}`
}
const stateSummary = (text) => {
  const { version, doc } = JSON.parse(text)
  return `${text.length} characters, version ${version}, ${doc.sparks.length} sparks`
}

async function google(token) {
  const api = 'https://www.googleapis.com/drive/v3'
  let files = []
  await step('list', async () => {
    let page = ''
    do {
      const query = new URLSearchParams({ spaces: 'appDataFolder', pageSize: '1000', fields: 'nextPageToken,files(id,name)', ...(page ? { pageToken: page } : {}) })
      const { body } = await get(`${api}/files?${query}`, token)
      files.push(...body.files)
      page = body.nextPageToken ?? ''
    } while (page)
    return summary(files.map(({ name }) => name))
  })
  await step('account for renewal', async () => {
    const { body } = await get(`${api}/about?fields=user(emailAddress)`, token)
    keep.setItem('hint', body.user.emailAddress)
    return 'known'
  })
  const state = files.find(({ name }) => name === 'state.json')
  if (state) await step('state.json', async () => stateSummary((await get(`${api}/files/${state.id}?alt=media`, token, 'text')).body))
  const preview = files.find(({ name }) => name.startsWith('thumb-'))
  if (preview) await step('one preview', async () => `${(await get(`${api}/files/${preview.id}?alt=media`, token, 'text')).body.length} characters`)
}

async function microsoft(token) {
  let files = []
  await step('list', async () => {
    let url = `${GRAPH}/me/drive/special/approot:/Sync:/children?${new URLSearchParams({ $select: 'id,name,file', $top: '1000' })}`
    while (url) {
      const { body } = await get(url, token)
      files.push(...body.value)
      url = body['@odata.nextLink']
    }
    return summary(files.map(({ name }) => name))
  })
  await step('account for renewal', async () => {
    const { body } = await get(`${GRAPH}/me?$select=mail,userPrincipalName`, token)
    keep.setItem('hint', body.mail || body.userPrincipalName)
    return 'known'
  })
  const state = files.find(({ name }) => name === 'state.json')
  const preview = files.find(({ name }) => name.startsWith('thumb-'))
  for (const [what, file] of [['state.json', state], ['one preview', preview]]) {
    if (!file) continue
    const show = (text) => (file === state ? stateSummary(text) : `${text.length} characters`)
    await step(`${what} by /content`, async () => {
      const { body, host } = await get(`${GRAPH}/me/drive/items/${encodeURIComponent(file.id)}/content`, token, 'text')
      return `${show(body)}, from ${host}`
    })
    await step(`${what} by download URL`, async () => {
      const { body } = await get(`${GRAPH}/me/drive/items/${encodeURIComponent(file.id)}?$select=id,@microsoft.graph.downloadUrl`, token)
      const url = body['@microsoft.graph.downloadUrl']
      if (!url) throw new Error('no download URL')
      const { body: text, host } = await get(url, '', 'text')
      return `${show(text)}, from ${host}`
    })
  }
}

const read = (name, token) => (name === 'google' ? google(token) : microsoft(token))

// In a hidden frame: the answer comes back to this page inside it, which hands it up.
async function renewSilently() {
  const name = keep.getItem('name')
  if (!name) return log('Sign in first')
  const state = crypto.randomUUID()
  const frame = document.createElement('iframe')
  frame.hidden = true
  await step(`silent renewal in a frame, ${name}`, () =>
    new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('no answer: blocked')), RENEWAL)
      const listener = ({ origin, source, data }) => {
        if (origin !== location.origin || source !== frame.contentWindow) return
        clearTimeout(timer)
        removeEventListener('message', listener)
        const answer = new URLSearchParams(String(data))
        if (answer.get('state') !== state) reject(new Error('another state'))
        else if (!answer.get('access_token')) reject(new Error(`${answer.get('error')} ${(answer.get('error_description') ?? '').slice(0, 150)}`))
        else resolve(`new token, ${answer.get('expires_in')} s`)
      }
      addEventListener('message', listener)
      frame.src = authUrl(name, 'none', state)
      document.body.append(frame)
    })
  )
  frame.remove()
}

async function start() {
  const hash = location.hash.slice(1)
  if (parent !== window) {
    parent.postMessage(hash, location.origin)
    return
  }
  history.replaceState(null, '', location.pathname) // the token leaves the URL at once
  log(`Opened ${matchMedia('(display-mode: standalone)').matches ? 'from the Home screen' : 'in the browser'}`)
  for (const button of document.querySelectorAll('[data-sign-in]')) {
    button.addEventListener('click', () => {
      keep.removeItem('hint')
      signIn(button.dataset.signIn, 'select_account')
    })
  }
  document.querySelector('#renew').addEventListener('click', () => void renewSilently())
  document.querySelector('#again').addEventListener('click', () => {
    const name = keep.getItem('name')
    if (name) signIn(name, 'none')
    else log('Sign in first')
  })
  document.querySelector('#clear').addEventListener('click', () => {
    keep.clear()
    document.querySelector('#log').replaceChildren()
  })
  if (!hash) return
  const answer = new URLSearchParams(hash)
  const asked = JSON.parse(keep.getItem('asked') ?? '{}')
  keep.removeItem('asked')
  if (!asked.state || answer.get('state') !== asked.state) return log('FAILED sign-in: another state')
  const token = answer.get('access_token')
  if (!token) return log(`FAILED sign-in ${asked.name} (${asked.prompt}): ${answer.get('error')} ${(answer.get('error_description') ?? '').slice(0, 200)}`)
  keep.setItem('name', asked.name)
  log(`OK sign-in ${asked.name} (${asked.prompt}): token for ${answer.get('expires_in')} s`)
  await read(asked.name, token)
  await renewSilently()
  log('Done')
}

void start()
