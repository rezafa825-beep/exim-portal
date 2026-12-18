const master = [
  {customer_name:'CHINLI PLASTIC MATERIALS INDONESIA',npwp_nitku:'0929190064455000000000',skep_kb_number:'334/MK/WBC.09/2026',skep_kb_date:'2026-12-03',status:'ACTIVE'},
  {customer_name:'PT.SHOETOWN LIGUNG INDONESIA',npwp_nitku:'0769849761451000000000',skep_kb_number:'KEP-602/WBC.09/2018',skep_kb_date:'2018-07-12',status:'ACTIVE'},
  {customer_name:'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA',npwp_nitku:'0763045507452000000000',skep_kb_number:'142/MK/WBC.07/2025',skep_kb_date:'2025-08-14',status:'ACTIVE'},
  {customer_name:'ADONIA FOOTWEAR INDONESIA',npwp_nitku:'0415709740508000000000',skep_kb_number:'159/KM.4/WBC.10/2024',skep_kb_date:'2024-10-23',status:'ACTIVE'},
  {customer_name:'PT. YIH QUAN FOOTWEAR INDONESIA',npwp_nitku:'0433722683501000000000',skep_kb_number:'42/KM.4/WBC.10/2024',skep_kb_date:'2024-03-26',status:'ACTIVE'}
];
const normalize = value => String(value||'').toUpperCase().replace(/^PT\.?\s*/,'').replace(/[^A-Z0-9]/g,'');
export function getCustomerIdentityMaster(){return master.map(row=>({...row}));}
export function findCustomerIdentity(name){
  const key=normalize(name);
  if(!key)return null;
  return master.find(row=>normalize(row.customer_name)===key)||null;
}
