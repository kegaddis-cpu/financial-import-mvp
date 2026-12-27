module.exports=function installLedgerDelete(app,pool){
 app.delete('/api/ledger/:id',(req,res,next)=>(async()=>{
  const id=Number(req.params.id);
  const explanation=String((req.body&&req.body.explanation)||'').replace(/\s+/g,' ').trim();
  if(!Number.isSafeInteger(id)||id<1)return res.status(400).json({error:'Invalid transaction ID'});
  if(!explanation||explanation.length>1000)return res.status(400).json({error:'A deletion explanation is required.'});
  const c=await pool.connect();
  try{
   await c.query('BEGIN');await c.query('SELECT pg_advisory_xact_lock(7642301)');
   const before=(await c.query('SELECT * FROM transactions WHERE id=$1 FOR UPDATE',[id])).rows[0];
   if(!before){await c.query('ROLLBACK');return res.status(404).json({error:'Transaction not found'});}
   if(Number(req.body.revision)!==before.revision){await c.query('ROLLBACK');return res.status(409).json({error:'This entry changed. Reload before deleting it.'});}
   await c.query('INSERT INTO ledger_changes(transaction_id,action,before_data,after_data,explanation) VALUES($1,$2,$3,NULL,$4)',[id,'delete',JSON.stringify(before),explanation]);
   await c.query('DELETE FROM transactions WHERE id=$1',[id]);
   await c.query('COMMIT');res.json({deleted:id});
  }catch(e){try{await c.query('ROLLBACK');}catch(_){}throw e;}finally{c.release();}
 })().catch(next));
};
