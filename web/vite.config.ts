import { copyFileSync, mkdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { Connect, Plugin } from 'vite'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

const webRoot = dirname(fileURLToPath(import.meta.url))

/** Same-origin worker. GitHub Pages cannot run the pdf.js worker from unpkg. */
function pdfWorkerPlugin(): Plugin {
  const copy = () => {
    const dest = resolve(webRoot, 'public/pdf.worker.min.js')
    mkdirSync(dirname(dest), { recursive: true })
    copyFileSync(resolve(webRoot, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs'), dest)
  }
  return {
    name: 'pdf-worker',
    config: copy,
  }
}

const FREEDCAMP_BOUNDARY = '----geckoformboundarya5436b018dcf600688cc0244d5319984'

function readRequestBody(req: Connect.IncomingMessage): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = []
    req.on('data', (chunk: Buffer) => chunks.push(chunk))
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')))
    req.on('error', reject)
  })
}

async function postFreedcamp(cookie: string, path: string, json: object): Promise<{ http_code?: number; msg?: string; data?: unknown }> {
  const payload = JSON.stringify(json)
  const data = `------geckoformboundarya5436b018dcf600688cc0244d5319984\r\nContent-Disposition: form-data; name="data"\r\n\r\n${payload}\r\n------geckoformboundarya5436b018dcf600688cc0244d5319984--\r\n`
  const res = await fetch(`https://freedcamp.com${path}`, {
    method: 'POST',
    headers: {
      Cookie: cookie,
      'Content-Type': `multipart/form-data; boundary=${FREEDCAMP_BOUNDARY}`,
    },
    body: data,
  })
  const text = await res.text()
  try {
    const parsed = JSON.parse(text) as { http_code?: number; msg?: string; data?: unknown }
    if (!parsed.http_code || res.status >= 400) parsed.http_code = parsed.http_code && parsed.http_code >= 400 ? parsed.http_code : res.status
    return parsed
  } catch {
    return { http_code: res.status, msg: text.slice(0, 300) }
  }
}

type FreedcampCommentPayload = {
  id?: string
  description?: string
  f_liked?: boolean
  likes_count?: number
}

async function getFreedcamp(cookie: string, path: string): Promise<{ http_code?: number; msg?: string; data?: unknown; comments?: unknown; comment?: unknown }> {
  const res = await fetch(`https://freedcamp.com${path}`, { headers: { Cookie: cookie } })
  const text = await res.text()
  try {
    const parsed = JSON.parse(text) as { http_code?: number; msg?: string; data?: unknown; comments?: unknown; comment?: unknown }
    if (!parsed.http_code) parsed.http_code = res.status
    return parsed
  } catch {
    return { http_code: res.status, msg: text.slice(0, 300) }
  }
}

function findFreedcampComment(payload: { data?: unknown; comments?: unknown; comment?: unknown; id?: string }, commentId: string): FreedcampCommentPayload | null {
  const root = (payload.data && typeof payload.data === 'object' ? payload.data : payload) as { comments?: unknown; comment?: unknown; id?: string }
  const lists = [root.comments, payload.comments]
  for (const list of lists) {
    const rows = Array.isArray(list) ? list : (list && typeof list === 'object' ? Object.values(list) : [])
    const found = rows.find((row) => String((row as FreedcampCommentPayload).id) === commentId)
    if (found) return found as FreedcampCommentPayload
  }
  const one = root.comment || (String(root.id) === commentId ? root : null)
  return one && typeof one === 'object' ? one as FreedcampCommentPayload : null
}

async function readFreedcampComment(cookie: string, commentId: string): Promise<FreedcampCommentPayload | null> {
  const payload = await getFreedcamp(cookie, `/iapi/comments/${commentId}?f_react_app=1`)
  return findFreedcampComment(payload, commentId)
}

/** FreedCamp web app id used by `/iapi/likes/{appId}/{commentId}`. */
const FREEDCAMP_COMMENT_LIKE_APP_ID = '602'

function freedcampAjaxHeaders(cookie: string): Record<string, string> {
  return {
    Cookie: cookie,
    Accept: 'application/json',
    'X-Requested-With': 'XMLHttpRequest',
  }
}

async function postFreedcampEmpty(cookie: string, path: string): Promise<{ http_code?: number; msg?: string; data?: unknown }> {
  const res = await fetch(`https://freedcamp.com${path}`, {
    method: 'POST',
    headers: freedcampAjaxHeaders(cookie),
  })
  const text = await res.text()
  try {
    const parsed = JSON.parse(text) as { http_code?: number; msg?: string; data?: unknown }
    if (!parsed.http_code || res.status >= 400) parsed.http_code = parsed.http_code && parsed.http_code >= 400 ? parsed.http_code : res.status
    return parsed
  } catch {
    return { http_code: res.status, msg: text.slice(0, 300) }
  }
}

async function deleteFreedcamp(cookie: string, path: string): Promise<{ http_code?: number; msg?: string; data?: unknown }> {
  const res = await fetch(`https://freedcamp.com${path}`, {
    method: 'DELETE',
    headers: freedcampAjaxHeaders(cookie),
  })
  const text = await res.text()
  try {
    const parsed = JSON.parse(text) as { http_code?: number; msg?: string; data?: unknown }
    if (!parsed.http_code || res.status >= 400) parsed.http_code = parsed.http_code && parsed.http_code >= 400 ? parsed.http_code : res.status
    return parsed
  } catch {
    return { http_code: res.status, msg: text.slice(0, 300) }
  }
}

function taskFromPayload(payload: { data?: unknown; tasks?: unknown; task?: unknown }): { comments?: unknown } | null {
  const roots = [payload, payload.data]
  for (const root of roots) {
    if (!root || typeof root !== 'object') continue
    const record = root as { tasks?: unknown; task?: unknown; comments?: unknown }
    if (Array.isArray(record.tasks) && record.tasks[0]) return record.tasks[0] as { comments?: unknown }
    if (record.task && typeof record.task === 'object') return record.task as { comments?: unknown }
    if (record.comments) return record
  }
  return null
}

async function readTaskComment(cookie: string, taskId: string, commentId: string): Promise<FreedcampCommentPayload | null> {
  if (!taskId) return readFreedcampComment(cookie, commentId)
  const payload = await getFreedcamp(cookie, `/iapi/tasks/${taskId}?f_react_app=1`)
  const task = taskFromPayload(payload)
  if (!task) return readFreedcampComment(cookie, commentId)
  return findFreedcampComment({ comments: task.comments }, commentId) || readFreedcampComment(cookie, commentId)
}

async function likeFreedcampComment(cookie: string, commentId: string, taskId: string, liked: boolean): Promise<{ http_code?: number; msg?: string; comment?: FreedcampCommentPayload | null }> {
  const path = `/iapi/likes/${FREEDCAMP_COMMENT_LIKE_APP_ID}/${encodeURIComponent(commentId)}`
  const posted = liked ? await postFreedcampEmpty(cookie, path) : await deleteFreedcamp(cookie, path)
  const code = Number(posted.http_code)
  if (code && code >= 400) {
    return { http_code: code, msg: posted.msg || 'FreedCamp did not accept the like' }
  }
  const likes = posted.data && typeof posted.data === 'object' && 'likes' in posted.data
    ? (posted.data as { likes?: unknown }).likes
    : undefined
  const fresh = await readTaskComment(cookie, taskId, commentId)
  const likesCount = Array.isArray(likes) ? likes.length : Number(fresh?.likes_count || 0)
  return {
    http_code: 200,
    comment: {
      ...(fresh || {}),
      id: commentId,
      f_liked: liked,
      likes_count: likesCount,
    },
  }
}

async function unreadCommentTaskIds(cookie: string): Promise<string[]> {
  const res = await fetch('https://freedcamp.com/iapi/notifications?limit=200&offset=0&f_react_app=1', {
    headers: { Cookie: cookie },
  })
  const text = await res.text()
  let payload: { notifications?: unknown; data?: { notifications?: unknown } } = {}
  try {
    payload = JSON.parse(text)
  } catch {
    return []
  }
  const list = payload.notifications || payload.data?.notifications || []
  if (!Array.isArray(list)) return []
  const ids = new Set<string>()
  for (const note of list) {
    const item = note as { app_id?: string | number; item_id?: string | number; actions?: { action_type?: number }[] }
    if (String(item.app_id) !== '2' || !item.item_id) continue
    const actions = Array.isArray(item.actions) ? item.actions : []
    if (actions.some((action) => Number(action?.action_type) === 9)) ids.add(String(item.item_id))
  }
  return [...ids]
}

function localFreedcampDevApi(): Plugin {
  return {
    name: 'local-freedcamp-dev-api',
    configureServer(server) {
      server.middlewares.use(async (req, res, next) => {
        const url = req.url || ''
        if (req.method !== 'POST' || (!url.startsWith('/enyuauto/api/freedcamp') && !url.startsWith('/api/freedcamp'))) {
          next()
          return
        }
        try {
          const body = JSON.parse(await readRequestBody(req)) as { subAction?: string; cookies?: string; taskId?: string; description?: string; commentId?: string; liked?: string }
          const cookie = body.cookies || ''
          if (!cookie) {
            res.statusCode = 400
            res.setHeader('Content-Type', 'application/json')
            res.end(JSON.stringify({ error: 'Missing FreedCamp session' }))
            return
          }
          if (body.subAction === 'addComment') {
            if (!body.taskId || !body.description) {
              res.statusCode = 400
              res.setHeader('Content-Type', 'application/json')
              res.end(JSON.stringify({ error: 'taskId and description are required for addComment' }))
              return
            }
            const posted = await postFreedcamp(cookie, '/iapi/comments', {
              item_id: String(body.taskId),
              app_id: '2',
              description: body.description,
            })
            const code = Number(posted.http_code)
            if (code && code >= 400) {
              res.statusCode = 502
              res.setHeader('Content-Type', 'application/json')
              res.end(JSON.stringify({ error: posted.msg || 'FreedCamp did not accept the comment' }))
              return
            }
            res.statusCode = 200
            res.setHeader('Content-Type', 'application/json')
            res.end(JSON.stringify(posted))
            return
          }
          if (body.subAction === 'likeComment') {
            if (!body.commentId) {
              res.statusCode = 400
              res.setHeader('Content-Type', 'application/json')
              res.end(JSON.stringify({ error: 'commentId is required for likeComment' }))
              return
            }
            const liked = body.liked === '1' || body.liked === 'true'
            const posted = await likeFreedcampComment(cookie, String(body.commentId), String(body.taskId || ''), liked)
            const code = Number(posted.http_code)
            if (code && code >= 400) {
              res.statusCode = 502
              res.setHeader('Content-Type', 'application/json')
              res.end(JSON.stringify({ error: posted.msg || 'FreedCamp did not accept the like' }))
              return
            }
            res.statusCode = 200
            res.setHeader('Content-Type', 'application/json')
            res.end(JSON.stringify(posted))
            return
          }
          if (body.subAction === 'getUnreadCommentTaskIds') {
            const taskIds = await unreadCommentTaskIds(cookie)
            res.statusCode = 200
            res.setHeader('Content-Type', 'application/json')
            res.end(JSON.stringify({ taskIds }))
            return
          }
          res.statusCode = 400
          res.setHeader('Content-Type', 'application/json')
          res.end(JSON.stringify({ error: `This local API only posts comments. Unknown subAction: ${body.subAction || ''}` }))
        } catch (error) {
          res.statusCode = 500
          res.setHeader('Content-Type', 'application/json')
          res.end(JSON.stringify({ error: error instanceof Error ? error.message : String(error) }))
        }
      })
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), localFreedcampDevApi(), pdfWorkerPlugin()],
  base: '/enyuauto/',
  server: {
    proxy: {
      // Public enyu.acccn.org search RSS (the WP REST API is locked).
      '/enyu-search': {
        target: 'https://enyu.acccn.org',
        changeOrigin: true,
        rewrite: (path) => path.replace(/^\/enyu-search/, ''),
      },
    },
  },
})
