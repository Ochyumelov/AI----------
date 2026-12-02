const fs = require('fs');

function parseCsv(text) {
  const [header, ...rows] = text.trim().split(/\r?\n/);
  const fields = header.split(',');
  return rows.map(row => {
    const values = row.split(',');
    const record = {};
    fields.forEach((field, i) => {
      const value = values[i] ?? '';
      record[field] = ['site', 'record_id', 'sex_label', 'disease_label'].includes(field) ? value : (value === '' ? null : Number(value));
    });
    return record;
  });
}

function mean(x) { return x.reduce((a, b) => a + b, 0) / x.length; }
function variance(x) { const m = mean(x); return x.reduce((s, v) => s + (v - m) ** 2, 0) / (x.length - 1); }
function sd(x) { return Math.sqrt(variance(x)); }
function median(x) { const y = [...x].sort((a,b) => a-b); const n = y.length; return n % 2 ? y[(n-1)/2] : (y[n/2-1]+y[n/2])/2; }
function quantile(x, p) { const y=[...x].sort((a,b)=>a-b); const h=(y.length-1)*p; const i=Math.floor(h); return y[i]+(y[Math.ceil(h)]-y[i])*(h-i); }
function lnGamma(z) { const c=[76.18009172947146,-86.50532032941677,24.01409824083091,-1.231739572450155,0.001208650973866179,-0.000005395239384953]; let x=z; let y=z; let t=x+5.5; t-=(x+0.5)*Math.log(t); let s=1.000000000190015; for(let j=0;j<6;j++)s+=c[j]/++y; return -t+Math.log(2.5066282746310005*s/x); }
function betaCF(a,b,x) { const MAX=200, EPS=3e-10, FPMIN=1e-30; let qab=a+b,qap=a+1,qam=a-1,c=1,d=1-qab*x/qap; if(Math.abs(d)<FPMIN)d=FPMIN; d=1/d; let h=d; for(let m=1;m<=MAX;m++){let m2=2*m; let aa=m*(b-m)*x/((qam+m2)*(a+m2)); d=1+aa*d; if(Math.abs(d)<FPMIN)d=FPMIN;c=1+aa/c;if(Math.abs(c)<FPMIN)c=FPMIN;d=1/d;h*=d*c;aa=-(a+m)*(qab+m)*x/((a+m2)*(qap+m2));d=1+aa*d;if(Math.abs(d)<FPMIN)d=FPMIN;c=1+aa/c;if(Math.abs(c)<FPMIN)c=FPMIN;d=1/d;let del=d*c;h*=del;if(Math.abs(del-1)<EPS)break;}return h; }
function incBeta(x,a,b) { if(x<=0)return 0;if(x>=1)return 1; const bt=Math.exp(lnGamma(a+b)-lnGamma(a)-lnGamma(b)+a*Math.log(x)+b*Math.log(1-x)); return x<(a+1)/(a+b+2) ? bt*betaCF(a,b,x)/a : 1-bt*betaCF(b,a,1-x)/b; }
function tCdf(t,df) { const x=df/(df+t*t); const ib=incBeta(x,df/2,0.5); return t>=0 ? 1-ib/2 : ib/2; }
function normalCdf(z) { const sign=z<0?-1:1, x=Math.abs(z)/Math.sqrt(2); const t=1/(1+0.3275911*x); const e=1-((((((1.061405429*t-1.453152027)*t+1.421413741)*t-0.284496736)*t+0.254829592)*t)*Math.exp(-x*x)); return (1+sign*e)/2; }
function inverse(a) { const n=a.length; const aug=a.map((r,i)=>[...r,...Array.from({length:n},(_,j)=>i===j?1:0)]); for(let i=0;i<n;i++){let p=i;for(let r=i+1;r<n;r++)if(Math.abs(aug[r][i])>Math.abs(aug[p][i]))p=r;[aug[i],aug[p]]=[aug[p],aug[i]];const v=aug[i][i];for(let j=0;j<2*n;j++)aug[i][j]/=v;for(let r=0;r<n;r++)if(r!==i){const f=aug[r][i];for(let j=0;j<2*n;j++)aug[r][j]-=f*aug[i][j];}}return aug.map(r=>r.slice(n)); }
function matMul(a,b) { return a.map(r=>b[0].map((_,j)=>r.reduce((s,v,k)=>s+v*b[k][j],0))); }
function transpose(a) { return a[0].map((_,i)=>a.map(r=>r[i])); }
function ols(rows) { const sites=[...new Set(rows.map(r=>r.site))].sort(); const ref=sites[0]; const x=rows.map(r=>[1,r.disease,r.age,r.sex,...sites.filter(s=>s!==ref).map(s=>r.site===s?1:0)]); const y=rows.map(r=>r.thalach); const xt=transpose(x), inv=inverse(matMul(xt,x)); const beta=matMul(matMul(inv,xt),y.map(v=>[v])).map(r=>r[0]); const residual=y.map((v,i)=>v-x[i].reduce((s,z,j)=>s+z*beta[j],0)); const mse=residual.reduce((s,v)=>s+v*v,0)/(y.length-beta.length); const ses=inv.map((r,i)=>Math.sqrt(mse*r[i])); return {sites,ref,beta,ses,n:y.length,df:y.length-beta.length}; }

const d=parseCsv(fs.readFileSync('data/heart-disease-hypothesis.csv','utf8'));
const a=d.filter(r=>r.thalach!==null && r.disease!==null);
const groups=[0,1].map(g=>a.filter(r=>r.disease===g).map(r=>r.thalach));
const [g0,g1]=groups; const diff=mean(g1)-mean(g0); const se=Math.sqrt(variance(g1)/g1.length+variance(g0)/g0.length); const df=(variance(g1)/g1.length+variance(g0)/g0.length)**2/((variance(g1)/g1.length)**2/(g1.length-1)+(variance(g0)/g0.length)**2/(g0.length-1)); const t=diff/se; const p=2*(1-tCdf(Math.abs(t),df)); const crit=1.9628; const pooled=Math.sqrt(((g1.length-1)*variance(g1)+(g0.length-1)*variance(g0))/(g1.length+g0.length-2)); const dstd=diff/pooled; const reg=ols(a.filter(r=>r.age!==null&&r.sex!==null&&r.site)); const z=reg.beta[1]/reg.ses[1];
const out={n_total:d.length,n_analysis:a.length,missing_by_group:[0,1].map(g=>d.filter(r=>r.disease===g&&r.thalach===null).length),groups:[g0,g1].map(x=>({n:x.length,mean:mean(x),sd:sd(x),median:median(x),q1:quantile(x,.25),q3:quantile(x,.75),min:Math.min(...x),max:Math.max(...x)})),welch:{diff,se,df,t,p,ci:[diff-crit*se,diff+crit*se],cohen_d:dstd},adjusted:{n:reg.n,df:reg.df,beta:reg.beta[1],se:reg.ses[1],ci:[reg.beta[1]-crit*reg.ses[1],reg.beta[1]+crit*reg.ses[1]],z,p:2*(1-normalCdf(Math.abs(z))),sites:reg.sites,ref:reg.ref},site_groups:Object.fromEntries([...new Set(a.map(r=>r.site))].sort().map(site=>[site,[0,1].map(g=>{const x=a.filter(r=>r.site===site&&r.disease===g).map(r=>r.thalach);return {n:x.length,mean:mean(x),sd:sd(x)};})]))};
fs.writeFileSync('analysis-results.json',JSON.stringify(out,null,2));
console.log(JSON.stringify(out,null,2));
