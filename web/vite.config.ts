import type { Connect, Plugin } from 'vite'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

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

function commentIsLiked(comment: FreedcampCommentPayload | null | undefined): boolean {
  const value = comment?.f_liked as unknown
  return value === true || value === 1 || value === '1'
}

async function postFreedcampJson(cookie: string, path: string, json: object): Promise<{ http_code?: number; msg?: string; data?: unknown }> {
  const res = await fetch(`https://freedcamp.com${path}`, {
    method: 'POST',
    headers: {
      Cookie: cookie,
      'Content-Type': 'application/json',
      'X-Requested-With': 'XMLHttpRequest',
    },
    body: JSON.stringify(json),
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
    headers: { Cookie: cookie },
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
  const flag = liked ? 1 : 0
  const attempts: Array<{ label: string; run: () => Promise<{ http_code?: number; msg?: string; data?: unknown }> }> = liked
    ? [
        { label: 'POST /iapi/likes (task item_id + comment_id)', run: () => postFreedcamp(cookie, '/iapi/likes', { comment_id: commentId, item_id: taskId, app_id: '2' }) },
        { label: 'POST /iapi/likes (comment_id only)', run: () => postFreedcamp(cookie, '/iapi/likes', { comment_id: commentId }) },
        { label: 'POST /iapi/likes/{commentId}', run: () => postFreedcamp(cookie, `/iapi/likes/${commentId}`, {}) },
        { label: 'POST /iapi/likes JSON (task item_id + comment_id)', run: () => postFreedcampJson(cookie, '/iapi/likes', { comment_id: commentId, item_id: taskId, app_id: '2', f_liked: flag }) },
      ]
    : [
        { label: 'DELETE /iapi/likes/{commentId}', run: () => deleteFreedcamp(cookie, `/iapi/likes/${commentId}`) },
        { label: 'DELETE /iapi/likes?comment_id', run: () => deleteFreedcamp(cookie, `/iapi/likes?comment_id=${encodeURIComponent(commentId)}`) },
        { label: 'POST /iapi/likes (unlike)', run: () => postFreedcamp(cookie, '/iapi/likes', { comment_id: commentId, item_id: taskId, app_id: '2', f_liked: 0 }) },
      ]
  const before = await readTaskComment(cookie, taskId, commentId)
  const beforeCount = Number(before?.likes_count || 0)
  console.log('[likeComment] before:', { taskId, commentId, liked, f_liked: before?.f_liked, likes_count: before?.likes_count })
  let lastMsg = 'FreedCamp did not save the like'
  for (const attempt of attempts) {
    const posted = await attempt.run()
    console.log('[likeComment] attempt:', attempt.label, '=>', { http_code: posted.http_code, msg: posted.msg, data: posted.data })
    const code = Number(posted.http_code)
    if (code && code >= 400) {
      const errDetail = posted.data && typeof posted.data === 'object' && 'errors' in posted.data
        ? ` ${JSON.stringify((posted.data as { errors?: unknown }).errors)}`
        : ''
      lastMsg = `${posted.msg || 'Error'}${errDetail}`.trim()
      continue
    }
    const comment = await readTaskComment(cookie, taskId, commentId)
    console.log('[likeComment] after:', attempt.label, '=>', { f_liked: comment?.f_liked, likes_count: comment?.likes_count })
    const count = Number(comment?.likes_count || 0)
    const countMoved = liked ? count > beforeCount : count < beforeCount
    if (comment && (commentIsLiked(comment) === liked || countMoved)) {
      return { http_code: 200, comment: { ...comment, f_liked: liked } }
    }
    lastMsg = posted.msg && posted.msg !== 'OK' ? posted.msg : 'FreedCamp did not save the like'
  }
  return { http_code: 502, msg: lastMsg }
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
  plugins: [react(), localFreedcampDevApi()],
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
