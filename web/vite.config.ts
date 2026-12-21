import { defineConfig, type Plugin, type ViteDevServer } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'
import { exec } from 'child_process'
import path from 'path'
import fs from 'fs'
import type { IncomingMessage, ServerResponse } from 'http'

const pythonApiPlugin = (): Plugin => ({
  name: 'python-api',
  configureServer(server: ViteDevServer) {
    server.middlewares.use((req: IncomingMessage, res: ServerResponse, next: () => void) => {
      if (req.url === '/api/build-python' && req.method === 'POST') {
        let body = ''
        req.on('data', (chunk: Buffer | string) => {
          body += chunk.toString()
        })

        req.on('end', () => {
          try {
            const slideData = JSON.parse(body)
            const tempJsonPath = path.resolve(__dirname, `temp_${Date.now()}.json`)
            fs.writeFileSync(tempJsonPath, JSON.stringify(slideData))

            const scriptPath = path.resolve(__dirname, 'build-from-json.py')
            exec(`python "${scriptPath}" "${tempJsonPath}"`, (error, stdout, stderr) => {
              if (fs.existsSync(tempJsonPath)) fs.unlinkSync(tempJsonPath)

              if (error) {
                console.error(`Python Error: ${stderr}`)
                res.statusCode = 500
                res.end(JSON.stringify({ error: 'Failed to build presentation via python-pptx' }))
                return
              }

              const outPath = stdout.trim()
              if (fs.existsSync(outPath)) {
                const fileBuffer = fs.readFileSync(outPath)
                res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
                res.setHeader('Content-Disposition', 'attachment; filename="presentation.pptx"')
                res.end(fileBuffer)
                fs.unlinkSync(outPath)
              } else {
                res.statusCode = 500
                res.end(JSON.stringify({ error: 'Generated file not found' }))
              }
            })
          } catch (e: unknown) {
            res.statusCode = 400
            res.end(JSON.stringify({ error: e instanceof Error ? e.message : 'Invalid JSON payload' }))
          }
        })
      } else {
        next()
      }
    })
  }
})

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), tailwindcss(), pythonApiPlugin()],
})
