// Reuse only an official DeepSeek profile. Never send a third-party provider's key to DeepSeek.
export function selectSearchKey(state){
 const profiles=state?.profiles||[],eligible=p=>p?.provider==='DeepSeek'&&typeof p.apiKey==='string'&&p.apiKey.trim()&&/^https:\/\/api\.deepseek\.com(?:\/v1)?\/?$/.test(p.baseUrl);
 return [profiles.find(p=>p.id===state?.use?.agent),profiles.find(p=>p.id===state?.use?.chat),...profiles].find(eligible)?.apiKey.trim()||'';
}
export async function searchCredentials(store,{testMode=false}={}){
 // Test services must not even read the user's model-settings file.
 if(testMode)return {apiKey:'',credentialStatus:'test_mode'};
 try{const apiKey=selectSearchKey(await store.read());return {apiKey,credentialStatus:apiKey?'configured':'not_configured'};}
 catch{return {apiKey:'',credentialStatus:'settings_unavailable'};}
}
