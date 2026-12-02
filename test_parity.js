// viewer_template.html의 스크립트를 가짜 화면에서 그대로 실행해, 화면에 써지는 내용을 돌려준다. test_parity.py가 호출한다.
const fs = require('fs'), vm = require('vm');
const job = JSON.parse(fs.readFileSync(0, 'utf8'));
const html = fs.readFileSync(job.template, 'utf8');
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const main = scripts.find(s => s.includes('/*__DATA__*/null'));

function element() {
  const attrs = {}, classes = {};
  return {innerHTML: '', textContent: '', value: '', className: '', hidden: false, disabled: false, style: {}, scrollTop: 0,
    attrs, classes, setAttribute(k, v) { attrs[k] = String(v); }, addEventListener() {}, querySelectorAll: () => [],
    classList: {toggle(k, v) { classes[k] = !!v; }}, focus() {}};
}

const out = {pages: [], lists: [], fn: {}};
for (const set of job.sets) {
  const els = {};
  const get = id => els[id] || (els[id] = element());
  get('filter').value = 'all'; get('all').hidden = true;
  const context = vm.createContext({console,
    document: {getElementById: get, querySelector: () => null, addEventListener() {}}});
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
        dilInvalid:g('dil').attrs['aria-invalid'], dilValue:g('dil').value, dilDefault:g('dil').attrs['data-default'],
        chips:h('chips'), custom:g('custom').hidden ? '' : h('custom'), customHidden:g('custom').hidden,
        trimi:[g('isTrimi').disabled, g('isTrimi').attrs['aria-pressed']],
        desi:[g('isDesi').disabled, g('isDesi').attrs['aria-pressed']],
        refHidden:g('ref').style.display==='none',
        refMark:(h('ref').match(/>(검체 [^<]*)<[/]text>/)||[])[1]||'',
        chartMarks:[...h('chart').matchAll(/font-size:13px">([^<]*)<[/]text>/g)].map(m=>m[1])};
    };
    this.__list = function(q,f){ cur=0; __get('q').value=q; __get('filter').value=f; renderList(); return [__get('count').textContent, __get('list').innerHTML]; };
  `, context);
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
process.stdout.write(JSON.stringify(out));
