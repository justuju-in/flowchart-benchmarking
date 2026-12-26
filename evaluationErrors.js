/** Safe user-facing errors. Never expose request bodies or credentials. */
function sanitizeEvaluationError_(value) {
  var message=String(value||'Processing failed.');
  message=message.replace(/([?&](?:key|token|api_key)=)[^&\s]+/gi,'$1[redacted]').replace(/Bearer\s+[^\s"']+/gi,'Bearer [redacted]').replace(/\bsk-[A-Za-z0-9_-]{8,}/g,'[redacted]').replace(/AIza[A-Za-z0-9_-]{8,}/g,'[redacted]');
  var props=PropertiesService.getScriptProperties();
  var names=['GEMINI_API_KEY','OPENAI_API_KEY'];
  try{var cfg=getConfig();names.push(cfg.geminiApiKeyProperty,cfg.openaiApiKeyProperty);}catch(_){}
  names.filter(Boolean).forEach(function(name){var key=props.getProperty(name);if(key)message=message.split(key).join('[redacted]');});
  return message;
}

function evaluationProviderHttpError_(provider,status,body) {
  var name=provider==='openai'?'OpenAI':'Gemini',kind='',text='';
  try{var parsed=JSON.parse(body||'{}');kind=String((parsed.error||{}).code||'')+' '+String((parsed.error||{}).status||'');text=String((parsed.error||{}).message||'');}catch(_){}
  var identity=(kind+' '+text).toLowerCase(),reason;
  if(status===401||/api[_ ]?key[_ ]?(invalid|expired)|invalid[_ ]api[_ ]key|incorrect api key|api key not valid/.test(identity))reason='API key is invalid or expired. Ask the administrator to replace the saved key.';
  else if(status===403)reason='API key has no permission for this model/service. Check account access and enabled APIs.';
  else if(status===429&&/quota|credit|billing|insufficient/.test(identity))reason='Account credit or quota is exhausted. Check billing/quota before retrying.';
  else if(status===429)reason='Rate limit reached. Retry later; this request has stopped.';
  else if(status===404)reason='Selected model is unavailable or this API key cannot access it.';
  else if(status>=500)reason='Provider service is temporarily unavailable. This request has stopped.';
  else reason='Provider rejected the request. Check the selected model and supported settings.';
  return name+' HTTP '+status+': '+reason+' No other provider was used.';
}
