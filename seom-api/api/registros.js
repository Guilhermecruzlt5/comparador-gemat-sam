const repo = 'Guilhermecruzlt5/comparador-gemat-sam';
const origin = 'https://guilhermecruzlt5.github.io';
const limits = {
  Demanda: { subject:180, school:180, crm:80, sei:100, status:32, priority:16, assignee:120, lastFollowup:10, nextFollowup:10, nextStep:1000, officialLink:1000, localId:100 },
  Limpeza: { ticket:80, school:180, occurrence:180 }
};
function validated(input) {
  if (!input || !Object.hasOwn(limits,input.kind)) return null;
  const record={kind:input.kind};
  for(const [key,max] of Object.entries(limits[input.kind])){
    const value=input[key] ?? '';
    if(typeof value!=='string'||value.length>max)return null;
    record[key]=value.trim();
  }
  if(!record.school)return null;
  if(record.kind==='Limpeza')return record.ticket && record.occurrence ? record : null;
  if(!record.subject || !record.assignee || !record.nextStep || !/^\d{4}-\d{2}-\d{2}$/.test(record.lastFollowup))return null;
  if(!['Nova','Em andamento','Aguardando retorno','Concluída'].includes(record.status) || !['Crítica','Alta','Média','Baixa'].includes(record.priority))return null;
  if(record.officialLink && !/^https?:\/\//i.test(record.officialLink))return null;
  return record;
}
module.exports=async function handler(req,res){
  res.setHeader('Cache-Control','no-store');
  res.setHeader('Vary','Origin');
  if(req.headers.origin && req.headers.origin!==origin)return res.status(403).end();
  res.setHeader('Access-Control-Allow-Origin',origin);
  res.setHeader('Access-Control-Allow-Methods','GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers','Content-Type');
  if(req.method==='OPTIONS')return res.status(204).end();
  const rawToken=process.env.SEOM_GITHUB_ISSUES_TOKEN;
  const token=rawToken?.trim();
  if(req.method==='GET')return res.status(200).json({enabled:Boolean(token), credential:token?'configured':rawToken===undefined?'missing':'empty'});
  if(req.method!=='POST')return res.status(405).end();
  if(!token)return res.status(503).json({error:'O envio automático aguarda a autorização do administrador.'});
  if(req.headers.origin!==origin || !(req.headers['content-type']||'').startsWith('application/json'))return res.status(400).end();
  const record=validated(req.body);
  if(!record)return res.status(422).json({error:'Confira os campos obrigatórios e os limites de tamanho.'});
  const title=record.kind==='Limpeza'?record.ticket+' · '+record.school:record.subject;
  const body='<!-- central-seom-sefisc-v1 -->\n\n```json\n'+JSON.stringify(record,null,2)+'\n```';
  try {
    const response=await fetch('https://api.github.com/repos/'+repo+'/issues',{method:'POST',headers:{Authorization:'Bearer '+token,Accept:'application/vnd.github+json','Content-Type':'application/json','User-Agent':'Central-SEOM-SEFISC'},body:JSON.stringify({title:'['+record.kind+'] '+title,body})});
    if(response.status!==201)return res.status(502).json({error:'O GitHub recusou o cadastro. Consulte a equipe SEOM/SEFISC.'});
    const issue=await response.json();
    return res.status(201).json({number:issue.number});
  } catch {
    return res.status(502).json({error:'Não foi possível confirmar o cadastro. Atualize o painel antes de tentar novamente.'});
  }
};