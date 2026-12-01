/* Independent PurposeBuilt office-workflow prototype. No DOT/CCAI code, no Graph,
 * hosting, patient data or customer access. Not production authorization. */
"use strict";
function need(v,n){if(typeof v!=="string"||!v.trim()||v.length>250)throw Error("Invalid "+n);return v.trim()}
function iso(s){if(typeof s!=="string"||!/^\d{4}-\d\d-\d\dT/.test(s)||!Number.isFinite(Date.parse(s))||new Date(s).toISOString()!==s)throw Error("Timestamp must be canonical UTC ISO 8601");return s}
function plus(s,d){return new Date(Date.parse(s)+d*86400000).toISOString()}
function validateTemplate(raw){
 if(!raw||typeof raw!=="object"||Array.isArray(raw))throw Error("Template required");
 const t={id:need(raw.id,"template id"),version:Number(raw.version),documentType:need(raw.documentType,"document type"),department:raw.department?need(raw.department,"department"):"*",stages:[]};
 if(!Number.isSafeInteger(t.version)||t.version<=0)throw Error("Positive template version required");
 if(!Array.isArray(raw.stages)||!raw.stages.length||raw.stages.length>20)throw Error("1–20 stages required");
 const seen=new Set();
 for(const s of raw.stages){
  const id=need(s?.id,"stage id");
  if(seen.has(id))throw Error("Duplicate stage id");
  seen.add(id);
  if(!Array.isArray(s.reviewerGroups)||!s.reviewerGroups.length||s.reviewerGroups.length>20)throw Error("Reviewer groups required");
  const reviewerGroups=s.reviewerGroups.map(g=>need(g,"reviewer group"));
  if(new Set(reviewerGroups).size!==reviewerGroups.length)throw Error("Duplicate reviewer group");
  const dueDays=s.dueDays===undefined?5:Number(s.dueDays);
  if(!Number.isSafeInteger(dueDays)||dueDays<1||dueDays>365)throw Error("Invalid dueDays");
  t.stages.push({id,reviewerGroups,dueDays})
 }
 return t
}
function selectTemplate(templates,{documentType,department}){
 const type=need(documentType,"document type"),dept=need(department,"department");
 const m=templates.map(validateTemplate).filter(t=>t.documentType===type&&(t.department===dept||t.department==="*"));
 const exact=m.filter(t=>t.department===dept),pool=exact.length?exact:m;
 if(pool.length!==1)throw Error("Template routing must match exactly one configuration");
 return pool[0]
}
function createReview({template,tenantId,documentId,submitterId,documentType,department,documentDigest,at}){
 const t=validateTemplate(template);
 const p={tenantId:need(tenantId,"tenant id"),documentId:need(documentId,"document id"),submitterId:need(submitterId,"submitter id"),documentType:need(documentType,"document type"),department:need(department,"department"),documentDigest:need(documentDigest,"document digest")};
 if(p.documentType!==t.documentType||(t.department!=="*"&&p.department!==t.department))throw Error("Document is not eligible for template");
 const now=iso(at);
 return {...p,workflowId:t.id,workflowVersion:t.version,revision:1,stageIndex:0,status:"in_review",openedAt:now,updatedAt:now,dueAt:plus(now,t.stages[0].dueDays),events:[{seq:1,type:"submitted",at:now,actorId:p.submitterId,revision:1,stageId:t.stages[0].id}]}
}
function stage(r,t){
 const cfg=validateTemplate(t);
 if(r.workflowId!==cfg.id||r.workflowVersion!==cfg.version)throw Error("Immutable workflow version mismatch");
 return r.stageIndex<cfg.stages.length?cfg.stages[r.stageIndex]:null
}
function transition(r,t,c){
 if(!r||!Array.isArray(r.events)||!c||typeof c!=="object")throw Error("Invalid state or command");
 if(!c.actor||!Array.isArray(c.actor.groups))throw Error("Validated actor context required");
 const actorId=need(c.actor.id,"actor id"),at=iso(c.at);
 if(c.expectedSequence!==r.events.length)throw Error("Stale workflow revision; reload before retry");
 if(Date.parse(at)<Date.parse(r.updatedAt))throw Error("Events cannot go backward in time");
 if(c.tenantId!==r.tenantId)throw Error("Tenant mismatch");
 const s=stage(r,t),next=JSON.parse(JSON.stringify(r)),action=need(c.type,"command type");
 const reviewer=!!s&&c.actor.groups.some(g=>s.reviewerGroups.includes(g)),submitter=actorId===r.submitterId;
 let comment="";
 if(c.comment!==undefined){if(typeof c.comment!=="string"||c.comment.length>2000)throw Error("Invalid comment");comment=c.comment.trim()}
 if(action==="comment"){
  if(r.status==="approved"||r.status==="cancelled"||!(reviewer||submitter))throw Error("Not permitted to comment");
  if(!comment)throw Error("Comment required")
 }else if(action==="approve"){
  if(r.status!=="in_review"||!reviewer||submitter)throw Error("Approval not permitted");
  next.stageIndex++;
  const n=stage(next,t);
  next.status=n?"in_review":"approved";next.dueAt=n?plus(at,n.dueDays):null
 }else if(action==="request_changes"){
  if(r.status!=="in_review"||!reviewer||submitter||!comment)throw Error("Changes request not permitted");
  next.status="changes_requested";next.dueAt=null
 }else if(action==="resubmit"){
  if(r.status!=="changes_requested"||!submitter)throw Error("Resubmission not permitted");
  const digest=need(c.documentDigest,"new document digest");
  if(digest===r.documentDigest)throw Error("New document version must have a different digest");
  next.documentDigest=digest;next.revision++;next.stageIndex=0;next.status="in_review";next.dueAt=plus(at,validateTemplate(t).stages[0].dueDays)
 }else if(action==="cancel"){
  if(!submitter||(r.status!=="in_review"&&r.status!=="changes_requested"))throw Error("Cancellation not permitted");
  next.status="cancelled";next.dueAt=null
 }else throw Error("Unsupported action");
 next.updatedAt=at;
 next.events.push({seq:next.events.length+1,type:action,at,actorId,revision:next.revision,stageId:s?.id||null,...(comment?{comment}:{})});
 return next
}
function summary(reviews,at){
 const now=Date.parse(iso(at));
 if(!Array.isArray(reviews))throw Error("Review collection required");
 const out={total:reviews.length,inReview:0,changesRequested:0,approved:0,cancelled:0,overdue:0};
 for(const r of reviews){
  if(r.status==="in_review")out.inReview++;
  else if(r.status==="changes_requested")out.changesRequested++;
  else if(r.status==="approved")out.approved++;
  else if(r.status==="cancelled")out.cancelled++;
  else throw Error("Unknown workflow status");
  if(r.status==="in_review"&&r.dueAt&&Date.parse(r.dueAt)<now)out.overdue++
 }
 return out
}
module.exports={validateTemplate,selectTemplate,createReview,transition,summary};
