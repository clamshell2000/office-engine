import { describe, expect, test } from 'bun:test'
import { renderDiagrams, type DiagramLang } from '../src/core/diagram'

const texts = (svg: string) =>
  [...svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'))

/** the words of the one drawing of `source`, and its note */
function drawn(lang: DiagramLang, source: string) {
  const [r, ...more] = renderDiagrams(lang, source)
  expect(more).toEqual([])
  return { words: texts(r.svg), note: r.note, svg: r.svg, w: r.w, h: r.h }
}
const uml = (s: string) => drawn('plantuml', `@startuml\n${s}\n@enduml`)
const mermaid = (s: string) => drawn('mermaid', s)

describe('a label in << >> (#1365)', () => {
  test('PlantUML: on the arrows of use cases and classes', () => {
    const cases = uml('(A) ..> (B) : <<include>>\n(C) ..> (A) : <<extend>>\n(D) ..> (A) : << use >>')
    for (const word of ['«include»', '«extend»', '«use»']) expect(cases.words).toContain(word)
    expect(cases.note).toBeUndefined()
    expect(uml('class X\nclass Y\nX ..> Y : <<use>>').words).toContain('«use»')
    expect(uml('[Web] --> [API] : <<HTTPS>> port 443').words).toContain('«HTTPS» port 443')
  })

  test('PlantUML: on messages, in states, actions and notes', () => {
    expect(uml('A -> B : <<create>>').words).toContain('«create»')
    const states = uml('[*] --> S : <<go>>\nS : <<in>> x').words
    expect(states).toContain('«go»')
    expect(states).toContain('«in» x')
    expect(uml('start\n:<<input>> Read;\nstop').words).toContain('«input» Read')
    expect(uml('class A\nnote right of A : see <<entity>>').words).toContain('see «entity»')
  })

  test('Mermaid: on the lines of every kind', () => {
    expect(mermaid('stateDiagram-v2\n  A --> B : <<go>>').words).toContain('«go»')
    expect(mermaid('classDiagram\n  A --> B : <<use>>').words).toContain('«use»')
    expect(mermaid('erDiagram\n  A ||--o{ B : "<<has>>"').words).toContain('«has»')
    expect(mermaid('sequenceDiagram\n  A->>B: <<create>>').words).toContain('«create»')
    expect(mermaid('flowchart LR\n  A["<<service>><br>Name"] -->|"<<uses>>"| B').words).toEqual(expect.arrayContaining(['«service»', 'Name', '«uses»']))
  })

  test('the way a label is read is no part of it, and shifts and generics are no such label', () => {
    const words = uml('class A\nA --> B : drives >\nA --> C : < owns\nA --> D : << use >> >\nA --> E : 1 << 2 and 3 >> 1').words
    for (const word of ['drives', 'owns', '«use»', '1 << 2 and 3 >> 1']) expect(words).toContain(word)
    expect(uml('A -> B : a < b and c > d').words).toContain('a < b and c > d')
  })

  test('a long line of brackets takes no time', () => {
    const began = performance.now()
    for (const label of ['<<'.repeat(1900), '<< a' + ' '.repeat(3800), '<<a '.repeat(900), '<<' + ' '.repeat(3800) + '>'])
      uml(`class A\nA --> B : ${label}`)
    expect(performance.now() - began).toBeLessThan(1500)
  })
})

describe('names that were left out (#1367)', () => {
  test('PlantUML: a box around participants, with its name and colour', () => {
    const r = uml('participant User\nbox "Back office" #LightBlue\nparticipant Orders\ndatabase Stock\nend box\nUser -> Orders : buy')
    expect(r.words).toContain('Back office')
    expect(r.svg).toContain('fill="lightblue"')
    expect(r.note).toBeUndefined()
    // a box without a name, and participants of its names
    expect(uml('box\nparticipant A\nend box\nA -> B : x').note).toBeUndefined()
    expect(uml('participant box\nbox -> A : in\nA -> box : out').words).toEqual(expect.arrayContaining(['in', 'out', 'box']))
  })

  test('PlantUML: a box that is not closed, closes nothing or stands in another is named', () => {
    expect(uml('box X\nparticipant A\nA -> B : x').note).toBe('Never closed: line 2 “box X”')
    expect(uml('participant A\nend box\nA -> B : x').note).toBe('Not drawn: line 3 “end box”')
    const r = uml('box X\nparticipant A\nbox Y\nparticipant B\nend box\nparticipant C\nend box\nA -> D : x')
    expect(r.note).toBe('Not drawn: line 4 “box Y”')
    expect(r.words).toContain('X')
  })

  test('a name longer than its box does not run into the participants beside it', () => {
    for (const r of [uml(`participant A\nbox "${'long '.repeat(12)}"\nparticipant B\nend box\nparticipant C\nA -> C : x`), mermaid(`sequenceDiagram\n  participant A\n  box ${'long '.repeat(12)}\n  participant B\n  end\n  participant C\n  A->>C: x`)]) {
      const rects = [...r.svg.matchAll(/<rect x="([\d.]+)" y="[\d.]+" width="([\d.]+)" height="([\d.]+)"/g)].map((m) => ({ x: Number(m[1]), w: Number(m[2]), h: Number(m[3]) }))
      const box = rects.filter((q) => q.x > 0 && q.h > 100)
      const heads = rects.filter((q) => q.h < 60)
      expect(box.length).toBe(1)
      expect(heads.length).toBe(6)
      const beside = heads.filter((q) => q.x + q.w <= box[0].x || q.x >= box[0].x + box[0].w)
      expect(beside.length).toBe(4)
    }
  })

  test('PlantUML: the order and the stereotypes of participants', () => {
    const { words } = uml('participant C order 30\nparticipant A <<(C,#ADD1B2) Testable>> order 10\nparticipant "The B" as B <<service>> order 20\nA -> C : x')
    expect(words.slice(0, 8)).toEqual(['x', '«Testable»', 'A', '«Testable»', 'A', '«service»', 'The B', '«service»'])
    expect(uml('participant A\nparticipant B order -1\nparticipant C\nA -> C : x').words).toEqual(['x', 'B', 'B', 'A', 'A', 'C', 'C'])
  })

  test('the name of a composite state given before it, after it, or with its brace on the next line', () => {
    for (const body of ['state "Waiting for approval" as W\n[*] --> W\nstate W {\nA --> B\n}', 'state W {\nA --> B\n}\nstate "Waiting for approval" as W\n[*] --> W', 'state "Waiting for approval" as W {\nA --> B\n}']) {
      for (const r of [mermaid(`stateDiagram-v2\n${body}`), uml(body)]) {
        expect(r.words.sort()).toEqual(['A', 'B', 'Waiting for approval'])
        expect(r.note).toBeUndefined()
      }
    }
    expect(mermaid('stateDiagram-v2\nstate "Waiting for approval" as W\nstate W\n{\nA --> B\n}').words).toContain('Waiting for approval')
    // no name of its own: its id
    expect(mermaid('stateDiagram-v2\n[*] --> W\nstate W {\nA --> B\n}').words.sort()).toEqual(['A', 'B', 'W'])
    // the colour said with the name
    expect(uml('state "Waiting" as W #pink\nstate W {\nA --> B\n}').svg).toContain('fill="pink"')
  })

  test('a composite state with a name and a description shows both', () => {
    for (const r of [mermaid('stateDiagram-v2\nstate "Long name" as W\nW : what it is\nstate W {\nA --> B\n}'), uml('state "Long name" as W\nW : what it is\nstate W {\nA --> B\n}')])
      expect(r.words).toEqual(expect.arrayContaining(['Long name', 'what it is']))
  })

  test('PlantUML: the name of an element that becomes a container, and the stereotype of a container', () => {
    const { words } = uml('component "Long name" as C\ncomponent C {\n[x]\n}\npackage P <<core>> {\n[y]\n}\npackage Q <<Cloud>> {\n[z]\n}')
    expect(words).toEqual(expect.arrayContaining(['Long name', '«core»', 'P', 'Q']))
    expect(words).not.toContain('«Cloud»')
    expect(uml('class K <<(S,#FF7700) Singleton>>\nclass L <<(S,#FF7700)>>').words).toEqual(['«Singleton»', 'K', 'L'])
  })

  test('PlantUML: the titles between the members of a class', () => {
    const r = uml('class Account {\n.. Getters ..\ngetName()\n== Setters ==\nsetName()\n--\n-hidden\n__ private data __\nint x\n}')
    expect(r.words).toEqual(['Account', 'Getters', 'getName()', 'Setters', 'setName()', '-hidden', 'private data', 'int x'])
    expect(r.note).toBeUndefined()
    // wide enough for the title, and higher by the room of it
    const plain = uml('class A {\na\n--\nb\n}')
    const titled = uml(`class A {\na\n-- ${'title '.repeat(8)}--\nb\n}`)
    expect(titled.h).toBeGreaterThan(plain.h)
    expect(titled.w).toBeGreaterThan(plain.w)
  })

  test('PlantUML: a member that begins as such a line does is a member', () => {
    expect(uml('class A {\n__init__()\n--x : int\n..\ny\n}').words).toEqual(['A', 'init()', '--x : int', 'y'])
  })

  test('Mermaid: regions of nothing are named', () => {
    expect(mermaid('stateDiagram-v2\nA --> B\n--\nC --> D').note).toBe('Not drawn: line 3 “--”')
  })
})
