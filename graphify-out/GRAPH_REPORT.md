# Graph Report - herograconciliacion  (2026-12-18)

## Corpus Check
- 5 files · ~24,236 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 4 file(s) not represented in the graph (top: (none) 2, .woff2 2)

## Summary
- 555 nodes · 2358 edges · 21 communities
- Extraction: 88% EXTRACTED · 12% INFERRED · 0% AMBIGUOUS · INFERRED: 277 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `4ba0eaf4`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- l
- kt
- ua
- make_xlsx_lib
- fd
- B
- gr
- dm
- em
- ha
- package.json
- es
- as
- cs
- Libro soportado (facturas de proveedor)
- yd
- dn
- is
- ka
- Conta
- ru

## God Nodes (most connected - your core abstractions)
1. `make_xlsx_lib()` - 515 edges
2. `ua()` - 106 edges
3. `l()` - 61 edges
4. `gr()` - 44 edges
5. `S()` - 42 edges
6. `da()` - 41 edges
7. `kt()` - 39 edges
8. `pa()` - 39 edges
9. `f()` - 38 edges
10. `cm()` - 36 edges

## Surprising Connections (you probably didn't know these)
- `make_xlsx_lib()` --indirect_call--> `ao()`  [INFERRED]
  app/lib/xlsx.full.min.js → app/lib/xlsx.full.min.js  _Bridges community 3 → community 9_
- `make_xlsx_lib()` --indirect_call--> `au()`  [INFERRED]
  app/lib/xlsx.full.min.js → app/lib/xlsx.full.min.js  _Bridges community 3 → community 20_
- `make_xlsx_lib()` --indirect_call--> `av()`  [INFERRED]
  app/lib/xlsx.full.min.js → app/lib/xlsx.full.min.js  _Bridges community 3 → community 15_
- `make_xlsx_lib()` --indirect_call--> `aw()`  [INFERRED]
  app/lib/xlsx.full.min.js → app/lib/xlsx.full.min.js  _Bridges community 3 → community 4_
- `make_xlsx_lib()` --indirect_call--> `Be()`  [INFERRED]
  app/lib/xlsx.full.min.js → app/lib/xlsx.full.min.js  _Bridges community 3 → community 0_

## Import Cycles
- None detected.

## Communities (21 total, 0 thin omitted)

### Community 0 - "l"
Cohesion: 0.10
Nodes (86): a(), ae(), ar(), Be(), bp(), c(), ca(), ce() (+78 more)

### Community 1 - "kt"
Cohesion: 0.07
Nodes (75): ai(), at(), bi(), br(), bt(), di(), Dr(), ei() (+67 more)

### Community 2 - "ua"
Cohesion: 0.08
Nodes (65): ac(), ag(), Ap(), bc(), bn(), bv(), cc(), cg() (+57 more)

### Community 3 - "make_xlsx_lib"
Cohesion: 0.05
Nodes (22): make_xlsx_lib(), Aa(), ba(), bf(), Bh(), fg(), ft(), hh() (+14 more)

### Community 4 - "fd"
Cohesion: 0.09
Nodes (45): aw(), bw(), Ci(), cw(), dw(), ep(), er(), ew() (+37 more)

### Community 5 - "B"
Cohesion: 0.20
Nodes (26): ab(), B(), bb(), cb(), db(), Eb(), el(), fb() (+18 more)

### Community 6 - "gr"
Cohesion: 0.13
Nodes (27): Ah(), bg(), bl(), ch(), eg(), eh(), gi(), Gl() (+19 more)

### Community 7 - "dm"
Cohesion: 0.15
Nodes (22): af(), bm(), dm(), fm(), fo(), hs(), im(), jm() (+14 more)

### Community 8 - "em"
Cohesion: 0.16
Nodes (21): al(), am(), em(), fl(), il(), kg(), km(), mo() (+13 more)

### Community 9 - "ha"
Cohesion: 0.14
Nodes (20): ao(), bu(), cd(), df(), ed(), gd(), ha(), hd() (+12 more)

### Community 10 - "package.json"
Cohesion: 0.12
Nodes (15): { app, BrowserWindow, Menu }, path, description, devDependencies, electron@^45.8.2, @electron/packager@^20.3.1, main, name (+7 more)

### Community 11 - "es"
Cohesion: 0.13
Nodes (15): ds(), eo(), es(), gf(), ks(), lf(), lu(), ou() (+7 more)

### Community 12 - "as"
Cohesion: 0.18
Nodes (14): as(), bs(), cf(), go(), gs(), Jf(), ko(), ls() (+6 more)

### Community 13 - "cs"
Cohesion: 0.15
Nodes (13): cs(), fs(), hf(), ji(), mu(), qs(), uo(), wf() (+5 more)

### Community 14 - "Libro soportado (facturas de proveedor)"
Cohesion: 0.15
Nodes (12): Catálogo, Catálogo de códigos, Contraste con el 303 presentado (HEROGRA FERTILIZANTES, 2026-03), Lectura del archivo, Libro soportado (facturas de proveedor), Libros SII y Modelo 303 (desde el SII), Reglas, Reglas (+4 more)

### Community 15 - "yd"
Cohesion: 0.22
Nodes (10): av(), cv(), fv(), Jd(), ln(), lp(), Md(), pg() (+2 more)

### Community 16 - "dn"
Cohesion: 0.22
Nodes (9): bo(), dn(), io(), pu(), tg(), ud(), vd(), vo() (+1 more)

### Community 17 - "is"
Cohesion: 0.22
Nodes (9): ff(), gu(), If(), is(), js(), ns(), pf(), sf() (+1 more)

### Community 18 - "ka"
Cohesion: 0.29
Nodes (8): Ea(), fn(), gv(), ka(), Kv(), Lv(), qv(), xv()

### Community 19 - "Conta"
Cohesion: 0.40
Nodes (4): Conta, Ejecutable de Windows, Módulos, Uso rápido (navegador)

### Community 20 - "ru"
Cohesion: 0.67
Nodes (4): au(), ru(), tu(), wh()

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `make_xlsx_lib()` connect `make_xlsx_lib` to `l`, `kt`, `ua`, `fd`, `B`, `gr`, `dm`, `em`, `ha`, `es`, `as`, `cs`, `yd`, `dn`, `is`, `ka`, `ru`?**
  _High betweenness centrality (0.790) - this node is a cross-community bridge._
- **Are the 167 inferred relationships involving `make_xlsx_lib()` (e.g. with `ao()` and `au()`) actually correct?**
  _`make_xlsx_lib()` has 167 INFERRED edges - model-reasoned connections that need verification._
- **Should `l` be split into smaller, more focused modules?**
  _Cohesion score 0.09685362517099863 - nodes in this community are weakly interconnected._
- **Why does `ua()` connect `ua` to `l`, `kt`, `make_xlsx_lib`, `fd`, `B`, `gr`, `dm`, `em`, `ha`, `es`, `as`, `cs`, `is`?**
  _High betweenness centrality (0.016) - this node is a cross-community bridge._
- **Are the 24 inferred relationships involving `l()` (e.g. with `ef()` and `g()`) actually correct?**
  _`l()` has 24 INFERRED edges - model-reasoned connections that need verification._
- **Should `kt` be split into smaller, more focused modules?**
  _Cohesion score 0.06774774774774775 - nodes in this community are weakly interconnected._
- **Why does `l()` connect `l` to `kt`, `ua`, `make_xlsx_lib`, `fd`, `B`, `gr`, `em`?**
  _High betweenness centrality (0.004) - this node is a cross-community bridge._