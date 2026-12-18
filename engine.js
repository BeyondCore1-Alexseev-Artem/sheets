"use strict";

const Engine = (() => {
  const aliases = {СУММ:"SUM",СРЗНАЧ:"AVERAGE",МИН:"MIN",МАКС:"MAX",СЧЁТ:"COUNT",СЧЕТ:"COUNT",СЧЁТЗ:"COUNTA",СЧЕТЗ:"COUNTA",ЕСЛИ:"IF",ОКРУГЛ:"ROUND",СЕГОДНЯ:"TODAY",И:"AND",ИЛИ:"OR",НЕ:"NOT",ИСТИНА:"TRUE",ЛОЖЬ:"FALSE"};
  const error = code => { throw new Error(code); };
  function col(index) {
    let label = "";
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) label = String.fromCharCode(65 + (n - 1) % 26) + label;
    return label;
  }
  function position(address) {
    const match = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i.exec(address);
    if (!match) return null;
    return [Number(match[2]) - 1, [...match[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1];
  }
  const key = (r,c) => col(c) + (r+1);
  function range(a,b=a) {
    const first = position(a), last = position(b);
    if (!first || !last) error("#REF!");
    return [Math.min(first[0],last[0]),Math.min(first[1],last[1]),Math.max(first[0],last[0]),Math.max(first[1],last[1])];
  }
  function* cells([r1,c1,r2,c2]) {
    for(let r=r1;r<=r2;r++) for(let c=c1;c<=c2;c++) yield key(r,c);
  }
  function literal(raw) {
    const s = String(raw ?? ""), t = s.trim();
    if (s.startsWith("'")) return s.slice(1);
    if (/^(true|false|истина|ложь)$/i.test(t)) return /^(true|истина)$/i.test(t);
    if (/^[+-]?(?:\d+(?:[.,]\d+)?|[.,]\d+)(?:e[+-]?\d+)?%?$/i.test(t)) return Number(t.replace(",",".").replace("%","")) / (t.endsWith("%") ? 100 : 1);
    return s;
  }
  function formula(source) {
    const pattern = /\s+|"(?:""|[^"])*"|'(?:''|[^'])*'|#REF!|\$?[A-Za-z]{1,3}\$?[1-9]\d*(?![\p{L}\d_.])|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|[\p{L}_][\p{L}\d_.]*|<>|>=|<=|[()+*/^&%=<>;,:!\-]/giyu;
    const tokens = [];
    while (pattern.lastIndex < source.length) {
      const match = pattern.exec(source);
      if (!match) error("#FORMULA!");
      if (match[0].trim()) tokens.push(match[0]);
    }
    let i = 0;
    const take = () => tokens[i++];
    const accept = token => tokens[i] === token && (++i > 0);
    const need = token => { if (!accept(token)) error("#FORMULA!"); };
    function atom() {
      const token = take();
      if (!token) error("#FORMULA!");
      if (token === "(") { const result = expression(); need(")"); return result; }
      if (token[0] === '"') return ["value",token.slice(1,-1).replaceAll('""','"')];
      const isWord = /^[\p{L}_$]/u.test(token);
      if (isWord || token.startsWith("'")) {
        const name = aliases[token.toUpperCase()] || token.toUpperCase();
        if (accept("(")) {
          const args = [];
          if (!accept(")")) {
            do { args.push(expression()); } while (accept(",") || accept(";"));
            need(")");
          }
          return ["call",name,args];
        }
        let sheet = null, address = token;
        if (accept("!")) {
          sheet = token.startsWith("'") ? token.slice(1,-1).replaceAll("''","'") : token;
          address = take();
        }
        if (address && position(address)) {
          const end = accept(":") ? take() : address;
          if (!end || !position(end)) error("#REF!");
          return ["ref",sheet,address.replaceAll("$","").toUpperCase(),end.replaceAll("$","").toUpperCase()];
        }
        if (name === "TRUE" || name === "FALSE") return ["value",name === "TRUE"];
        return ["error",sheet ? "#REF!" : "#NAME?"];
      }
      if (token === "#REF!") return ["error",token];
      if (/^(\d|\.\d)/.test(token)) return ["value",Number(token)];
      error("#FORMULA!");
    }
    function unary() {
      if (accept("+")) return ["unary",1,unary()];
      if (accept("-")) return ["unary",-1,unary()];
      let result = atom();
      while (accept("%")) result = ["unary",0.01,result];
      return result;
    }
    function power() { const n = unary(); return accept("^") ? ["op","^",n,power()] : n; }
    function chain(next, ops) {
      let left = next();
      while (ops.includes(tokens[i])) { const op = take(); left = ["op",op,left,next()]; }
      return left;
    }
    const product = () => chain(power,["*","/"]);
    const sum = () => chain(product,["+","-"]);
    const concat = () => chain(sum,["&"]);
    const expression = () => chain(concat,["=","<>","<",">","<=",">="]);
    const tree = expression();
    if (i !== tokens.length) error("#FORMULA!");
    return tree;
  }
  const scalar = value => Array.isArray(value) ? value[0] ?? "" : value;
  function number(value) {
    const v = scalar(value);
    if (v === "") return 0;
    if (typeof v === "string" && v.startsWith("#")) error(v);
    const n = Number(v);
    if (!Number.isFinite(n)) error("#VALUE!");
    return n;
  }
  function evaluator(book) {
    const cache = new Map(), pending = new Set();
    function calc(sheet,address,depth=0) {
      const id = sheet.id + ":" + address;
      if (cache.has(id)) return cache.get(id);
      if (pending.has(id) || depth>200) error("#CYCLE!");
      const raw = sheet.cells[address]?.v ?? "";
      if (!raw.startsWith("=")) return literal(raw);
      if(raw.length>2048) error("#FORMULA!");
      pending.add(id);
      try {
        const v = scalar(evaluate(formula(raw.slice(1)),sheet,depth));
        if (typeof v==="number" && !Number.isFinite(v)) error("#NUM!");
        cache.set(id,v);
        return v;
      } finally { pending.delete(id); }
    }
    function evaluate([type,a,b,c],sheet,depth) {
      const run = node => evaluate(node,sheet,depth);
      if (type === "value") return a;
      if (type === "error") error(a);
      if (type === "unary") return a * number(run(b));
      if (type === "ref") {
        const target = a ? book.sheets.find(s => s.name.toLowerCase()===a.toLowerCase()) : sheet;
        if (!target) error("#REF!");
        if (b===c) return calc(target,b,depth+1);
        const box = range(b,c);
        if ((box[2]-box[0]+1)*(box[3]-box[1]+1)>100000) error("#NUM!");
        return Array.from(cells(box), address => calc(target,address,depth+1));
      }
      if (type === "op") {
        const x=scalar(run(b)), y=scalar(run(c));
        switch(a) {
          case "&": return String(x)+String(y);
          case "=": return x===y;
          case "<>": return x!==y;
          case "<": return x<y;
          case ">": return x>y;
          case "<=": return x<=y;
          case ">=": return x>=y;
          case "+": return number(x)+number(y);
          case "-": return number(x)-number(y);
          case "*": return number(x)*number(y);
          case "/": if (number(y)===0) error("#DIV/0!"); return number(x)/number(y);
          case "^": return number(x)**number(y);
        }
      }
      if (a==="IF") { if(b.length<2||b.length>3) error("#VALUE!"); return scalar(run(b[0])) ? run(b[1]) : b[2] ? run(b[2]) : false; }
      const args = b.map(run), flat = args.flat(), nums = flat.filter(v => typeof v==="number");
      switch(a) {
        case "SUM": return nums.reduce((x,y)=>x+y,0);
        case "AVERAGE": if(!nums.length) error("#DIV/0!"); return nums.reduce((x,y)=>x+y,0)/nums.length;
        case "MIN": return nums.length ? Math.min(...nums) : 0;
        case "MAX": return nums.length ? Math.max(...nums) : 0;
        case "COUNT": return nums.length;
        case "COUNTA": return flat.filter(v=>v!=="").length;
        case "ROUND": { const f=10**Math.trunc(number(args[1]??0)), n=number(args[0]); return Math.sign(n)*Math.round(Math.abs(n)*f+Number.EPSILON)/f; }
        case "ABS": return Math.abs(number(args[0]));
        case "TODAY": { const d=new Date(); return new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate())).getTime()/86400000+25569; }
        case "AND": return flat.every(Boolean);
        case "OR": return flat.some(Boolean);
        case "NOT": return !scalar(args[0]);
        case "TRUE": return true;
        case "FALSE": return false;
        default: error("#NAME?");
      }
    }
    return (sheet,address) => { try { return calc(sheet,address); } catch(e) { return /^[#]/.test(e.message) ? e.message : "#FORMULA!"; } };
  }
  function shiftFormula(source,dr,dc) {
    if (!source.startsWith("=")) return source;
    return source.replace(/"(?:""|[^"])*"|'(?:''|[^'])*'|(?<![\p{L}\d_])(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![\p{L}\d_.]|\s*[!(])/gu,(match,absC,column,absR,row)=>{
      if (!column) return match;
      const [r,c]=position(column+row)??[-1,-1], nr=r+(absR?0:dr), nc=c+(absC?0:dc);
      return nr<0 || nc<0 ? "#REF!" : absC+col(nc)+absR+(nr+1);
    });
  }
  function parseDelimited(text, separator) {
    text=text.replace(/^\uFEFF/,"");
    if (!separator) {
      const first=text.split(/\r?\n/,1)[0].replace(/"(?:[^"]|"")*"/g,"");
      separator=["\t",";",","].sort((a,b)=>first.split(b).length-first.split(a).length)[0];
    }
    const rows=[]; let row=[], field="", quoted=false;
    for(let i=0;i<text.length;i++) {
      const ch=text[i];
      if(quoted && ch==='"' && text[i+1]==='"') {field+='"'; i++;}
      else if(ch==='"' && (quoted || !field)) quoted=!quoted;
      else if(!quoted && ch===separator) {row.push(field);field="";}
      else if(!quoted && (ch==="\r" || ch==="\n")) { if(ch==="\r"&&text[i+1]==="\n")i++; rows.push([...row,field]);row=[];field=""; }
      else field+=ch;
    }
    if(field || row.length || !rows.length) rows.push([...row,field]);
    return rows;
  }
  return {col,position,key,range,cells,literal,evaluator,shiftFormula,parseDelimited};
})();
