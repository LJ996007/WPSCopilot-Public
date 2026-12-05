export function renderConsistencyReport(parent, report, links) {
  const card=document.createElement('details');card.className='consistency-report';
  const summary=document.createElement('summary');summary.textContent='一致性审核证据与报告';card.append(summary);
  for(const f of report.findings.filter(f=>f.verdict!=='consistent')){
    const item=document.createElement('div');item.className='consistency-finding';
    const title=document.createElement('strong');title.textContent=(f.verdict==='conflict'?'不一致':'待核实')+' · '+f.a.topic;
    const reason=document.createElement('p');reason.textContent=f.reason;item.append(title,reason);
    // Each quote is a jump link; the block number and capture-time start only steer the search among quote hits.
    for(const source of [f.a,f.b]){const p=document.createElement('p');p.className='consistency-evidence';const link=document.createElement('a');link.href='#';link.className='cite-link';link.title='点击跳转到文档原文';link.textContent='“'+source.quote+'”';link.dataset.quote=source.quote;const n=/^P(\d+)$/.exec(String(source.block||''));if(n)link.dataset.paragraph=n[1];if(Number.isFinite(source.start))link.dataset.start=String(source.start);p.append(source.location+'\n',link);item.append(p);}
    card.append(item);
  }
  if(links){const row=document.createElement('div');row.className='preset-actions';for(const [label,url]of [['打开完整报告',links.htmlUrl],['下载JSON',links.jsonUrl]]){const a=document.createElement('a');a.textContent=label;a.href=url;a.target='_blank';a.rel='noopener';if(label==='下载JSON')a.download=report.id+'.json';row.append(a);}card.append(row);}
  else{const p=document.createElement('p');p.textContent='报告文件未保存，当前结果仍保留在对话中。';card.append(p);}
  parent.append(card);return card;
}
