// Run with node from a clean mermaid-guides npm ci, passing the npm root -g directory.
const fs = require('node:fs'), path = require('node:path')
const Arborist = require(path.join(process.argv[2], 'npm/node_modules/@npmcli/arborist'))
async function main() {
  const tree = await new Arborist().loadActual()
  const nodes = new Set([tree.edgesOut.get('mermaid-12.3.0').to])
  for (const n of nodes) for (const e of n.edgesOut.values()) if (e.to && !e.dev) nodes.add(e.to)
  const notices = new Map()
  for (const n of nodes) {
    const id = n.package.name + '@' + n.version
    const file = fs.readdirSync(n.path).find(f => /^(licen[cs]e|copying)(\.md|\.txt)?$/i.test(f))
    if (!file) { console.error(id,n.path); process.exitCode = 1; continue }
    notices.set(id, n.package.license + '\n' + fs.readFileSync(path.join(n.path,file),'utf8').trim())
  }
  if (process.exitCode) return
  console.log('Mermaid 12.3.0 and dependencies\nELK source: https://github.com/kieler/elkjs and https://github.com/eclipse-elk/elk')
  for (const id of [...notices.keys()].sort()) console.log('\n'+id+'\n'+notices.get(id))
}
main()
