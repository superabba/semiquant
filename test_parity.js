// viewer_template.html의 스크립트를 가짜 화면에서 그대로 실행해, 화면에 써지는 내용을 돌려준다. test_parity.py가 호출한다.
const fs = require('fs'), vm = require('vm');
const job = JSON.parse(fs.readFileSync(0, 'utf8'));
const html = fs.readFileSync(job.template, 'utf8');
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const main = scripts.find(s => s.includes('/*__DATA__*/null'));

function element() {
  const attrs = {}, classes = {}, listeners = {};
  return {innerHTML: '', textContent: '', value: '', className: '', hidden: false, disabled: false, style: {}, scrollTop: 0,
    attrs, classes, listeners, setAttribute(k, v) { attrs[k] = String(v); },
    addEventListener(kind, fn) { (listeners[kind] = listeners[kind] || []).push(fn); }, querySelectorAll: () => [],
    classList: {toggle(k, v) { classes[k] = !!v; }}, focus() {}};
}

const out = {pages: [], lists: [], fn: {}, ui: [], restore: {}};
for (const set of job.sets) {
  const els = {};
  const get = id => els[id] || (els[id] = element());
  get('filter').value = 'all'; get('all').hidden = true;
  const context = vm.createContext({console,
    document: {getElementById: get, addEventListener() {},
      // 목록에서 현재 약물을 보이게 하는 스크롤이 실제로 호출되는지 센다
      querySelector: sel => (sel === '#list [aria-current=true]' && get('list').innerHTML.includes('aria-current="true"') ? {scrollIntoView() { context.__scrolled = (context.__scrolled || 0) + 1; }} : null)}});
  vm.runInContext(main.replace('/*__DATA__*/null', () => JSON.stringify({...set.data, live: false})), context);
  context.__get = get;
  vm.runInContext(`
    this.__page = function(c){
      cur=c.drug; isPref=c.isPref; stale=c.stale; logScale=c.log;
      dilution=c.dilution; dilutionTouched=!!c.touched; areas={...c.areas}; isMap={...c.isMap}; confirmed={}; for(const k of c.confirmed) confirmed[k]=true; picks={};
      for(const i of (c.toggles||[])) togglePoint(i);
      renderOne();
      const g=__get, t=id=>g(id).textContent, h=id=>g(id).innerHTML;
      return {name:t('name'), meta:t('meta'), res:t('res'), resnote:t('resnote'), unitHidden:g('unit').hidden,
        isInvalid:g('isa').attrs['aria-invalid'], areaInvalid:g('area').attrs['aria-invalid'],
        blockHidden:g('block').hidden, block:h('block'), flags:h('flags'), verdict:t('verdict'),
        verdictClass:g('verdict').className, position:t('position'), tiles:h('tiles'), refsource:t('refsource'),
        isNote:t('isNote'), isalabel:t('isalabel'), tbl:h('tbl'),
        isStatus:t('isStatus'), dilInvalid:g('dil').attrs['aria-invalid'], dilValue:g('dil').value, dilDefault:g('dil').attrs['data-default'],
        chips:h('chips'), custom:g('custom').hidden ? '' : h('custom'), customHidden:g('custom').hidden,
        trimi:[g('isTrimi').disabled, g('isTrimi').attrs['aria-pressed']],
        desi:[g('isDesi').disabled, g('isDesi').attrs['aria-pressed']],
        refHidden:g('ref').style.display==='none',
        refMark:(h('ref').match(/>(검체 [^<]*)<[/]text>/)||[])[1]||'',
        chartMarks:[...h('chart').matchAll(/font-size:13px">([^<]*)<[/]text>/g)].map(m=>m[1])};
    };
    this.__list = function(q,f){ cur=0; __get('q').value=q; __get('filter').value=f; renderList(); return [__get('count').textContent, __get('list').innerHTML]; };
  `, context);
  vm.runInContext(`
    this.__ui = function(){
      const res = {};
      const withDesi = D.items.findIndex(it=>curvesOf(it).desi), base = withDesi>=0 ? withDesi : 0;
      const other = D.items.findIndex((it,i)=>i!==base);
      // 약물을 옮기면 IS 선택은 유지하고 임시 검량점·IS 일치 확인은 해제한다
      if(withDesi>=0 && other>=0){
        cur=base; isPref='desi'; picks={'x|trimi':[0]}; confirmed={'x|trimi':true}; select(other);
        res.keepIs = isPref==='desi';
        res.releases = Object.keys(picks).length===0 && Object.keys(confirmed).length===0;
      }
      // Peak Area ✕(실제로 등록된 클릭 처리기를 호출): 화면의 입력칸과 결과가 함께 바뀐다
      cur = other>=0 ? other : base; isPref='trimi';
      const name = D.items[cur].name; areas['다른 약물']='777'; dilution='5';
      isMap[isKey(active())]='1000000'; areas[name]='5000'; renderOne();
      const before = __get('area').value;
      __get('areaClear').listeners.click[0]();
      res.clearArea = before==='5000' && areas[name]==='' && __get('area').value==='' && dilution==='5'
        && isMap[isKey(active())]==='1000000' && areas['다른 약물']==='777'
        && __get('block').innerHTML.includes('Peak Area가 비어 있습니다');
      // 검색 ✕: 검색어를 지우고, 상태 필터와 현재 약물은 그대로 두고, 현재 약물이 보이게 스크롤한다
      __get('filter').value='flag'; __get('q').value='zzz'; renderList();
      const scrolled = context_scrolled();
      __get('qClear').listeners.click[0]();
      res.clearSearch = __get('q').value==='' && __get('filter').value==='flag' && cur===(other>=0 ? other : base)
        && context_scrolled() > scrolled && __get('list').innerHTML.split('<button').length-1 === shown().length;
      __get('filter').value='all'; renderList();
      // 그 IS의 검량선이 없는 약물: 선택은 그대로 두고 사용 불가, 확인 버튼은 선택이 맞을 때까지 보이지 않는다
      const only = D.items.findIndex(it=>!curvesOf(it).desi);
      if(only>=0){
        isPref='desi'; select(only);
        res.mismatch = isPref==='desi' && problems(active()).some(p=>p.includes('검량선이 없어'));
        res.noConfirm = !__get('block').innerHTML.includes('id="confirmIs"');
      }
      const unmarked = D.items.findIndex(it=>it.istd==null && !curvesOf(it).desi);
      if(unmarked>=0){
        isPref='desi'; select(unmarked);
        const hidden = !__get('block').innerHTML.includes('id="confirmIs"') && !problems(active()).some(p=>p.startsWith('이 검량선은 IS 표기가 없습니다'));
        isPref='trimi'; select(unmarked);
        res.unmarkedConfirm = hidden && __get('block').innerHTML.includes('id="confirmIs"');
      }
      // [입력값 모두 지우기]는 IS 선택·희석배수를 기본으로 되돌린다
      isPref='desi'; dilution='7'; areas['a']='1'; __get('clear').onclick();
      res.clearAll = isPref==='trimi' && dilution===DEFAULT_DILUTION && Object.keys(areas).length===0;
      return res;
    };
    this.context_scrolled = () => globalThis.__scrolled || 0;
  `, context);
  out.ui.push(context.__ui());
  out.pages.push(set.cases.map(c => context.__page(c)));
  out.lists.push(set.lists.map(([q, f]) => context.__list(q, f)));
  if (!out.fn.fmt) {
    context.__fn = job.fn;
    out.fn = JSON.parse(vm.runInContext(`JSON.stringify({
      fmt: __fn.numbers.map(fmt), str: __fn.numbers.map(String), fixed1: __fn.numbers.map(v=>v.toFixed(1)),
      fixed4: __fn.numbers.map(v=>v.toFixed(4)),
      parseNum: __fn.inputs.map(s=>{const v=parseNum(s); return v===null?'null':String(v)}),
      judge: __fn.refs.map(t=>__fn.concs.map(c=>judge(t,c).state)),
      parseRef: __fn.refs.map(t=>{const r=parseRef(t); return r?r.map(String).join('|'):'null'}),
      ticks: __fn.ranges.map(([a,b,l])=>ticks(a,b,l).map(String))
    })`, context));
  }
}
// 브라우저 화면이 저장해 둔 상태를 복원하는 동작(live): 같은 입력이면 IS 선택을 복원하고, 입력이 달라졌으면 기본으로 돌아간다
function runLive(data, store) {
  const els = {};
  const get = id => els[id] || (els[id] = element());
  get('filter').value = 'all'; get('all').hidden = true;
  const context = vm.createContext({console, setTimeout: () => 0, fetch: () => new Promise(() => {}), addEventListener() {},
    sessionStorage: {getItem: k => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = v; }},
    document: {getElementById: get, querySelector: sel => (sel === 'main' ? {scrollTop: 0} : null), addEventListener() {}}});
  vm.runInContext(main.replace('/*__DATA__*/null', () => JSON.stringify({...data, live: true})), context);
  return context;
}
{
  const base = job.sets[0].data, store = {};
  vm.runInContext("isPref='desi'; saveState();", runLive(base, store));
  const saved = Object.values(store).map(v => JSON.parse(v));
  const same = runLive(base, {...store});
  const changed = runLive({...base, sourceId: base.sourceId + ' (다른 파일)'}, {...store});
  out.restore = {saved: saved.length === 1 && saved[0].isPref === 'desi',
    same: vm.runInContext('isPref', same), changed: vm.runInContext('isPref', changed)};
}
process.stdout.write(JSON.stringify(out));
