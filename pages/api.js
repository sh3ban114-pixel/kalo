async function kaloRequest(path,body,token){
 if(!/^https:\/\/[a-z0-9-]+\.supabase\.co$/.test(projectURL)||!publishableKey.startsWith('sb_publishable_')||publishableKey.includes('REPLACE'))throw Error('لم يكتمل ربط الدعوة بقاعدة البيانات.');
 const headers={'Content-Type':'application/json',apikey:publishableKey};
 if(token)headers.Authorization='Bearer '+token;
 const res=await fetch(projectURL+path,{method:'POST',headers,body:JSON.stringify(body),cache:'no-store'});
 if(!res.ok)throw Error(res.status===401||res.status===403?'تحقق من حساب العريس وصلاحياته أو سجّل الدخول مجددًا.':'تعذّر إتمام الطلب. راجع البيانات والاتصال.');
 return res.status===204?null:res.json();
}
function kaloRPC(name,data={},token){return kaloRequest('/rest/v1/rpc/kalo_'+name,data,token)}
