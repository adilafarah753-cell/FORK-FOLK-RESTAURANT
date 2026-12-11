const PRICES={"Steamed White Rice": 2.5, "Prawn Fried Rice": 17.0, "Nasi Lemak with Fried Chicken": 18.0, "Nasi Kerabu": 18.0, "Chicken Rice": 16.0, "Mee Goreng": 12.0, "Char Kway Teow": 12.0, "Curry Laksa": 13.0, "Asam Laksa": 13.0, "Prawn Masak Lemak": 14.0, "Sambal Petai Siakap": 17.0, "Fried Tilapia": 15.0, "Beef Rendang": 13.0, "Asam Pedas Fish": 14.0, "Patin Tempoyak": 18.0, "Ayam Masak Merah": 10.0, "Ayam Goreng Berempah": 10.0, "Ayam Masak Kicap": 10.0, "Pucuk Paku Masak Lemak": 7.0, "Ulam Platter": 7.0, "Kangkung Belacan": 5.0, "Bayam Tumis": 5.0, "Balado Eggplant": 5.0, "Sawi Coconut Milk Gravy": 6.0, "Bandung Cincau": 6, "Teh Tarik": 6, "Kopi O": 4, "Milo Dinosaur": 7, "Teh O Ais Limau (iced lemon tea)": 5, "Teh Halia": 5, "Air Kelapa": 7, "Sugarcane Juice": 7, "Fresh Lime Juice": 5};
const PIN = 'CHANGE-ME';
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function sheet(){const s=SpreadsheetApp.getActive();return s.getSheetByName('Orders')||s.insertSheet('Orders')}
function clean(v,n){v=String(v||'').slice(0,n);return /^[=+\-@]/.test(v)?"'"+v:v}
function doPost(e){
  const q=JSON.parse(e.postData.contents), props=PropertiesService.getScriptProperties();
  const sold=JSON.parse(props.getProperty('sold')||'[]');
  if(q.action==='menu') return out({ok:true,sold});
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh=sheet();
    const rows=sh.getLastRow()?sh.getRange(1,1,sh.getLastRow(),9).getValues():[];
    if(q.action==='order'){
      if(rows.some(r=>r[0]===q.id)) return out({ok:true});
      let total=0;
      const items=q.items.map(i=>{
        const n=Math.floor(i.qty);
        if(!PRICES.hasOwnProperty(i.name)||!(n>0&&n<=50)||sold.includes(i.name)) throw Error('Item unavailable: '+i.name);
        total+=PRICES[i.name]*n; return n+' x '+i.name;
      });
      if(!items.length) throw Error('Empty order');
      sh.appendRow([clean(q.id,40),new Date(),clean(q.type,10),clean(q.table,10),clean(q.name,60),clean(q.phone,20),items.join(', ')+(q.note?' | Note: '+String(q.note).slice(0,200):''),total,'New']);
      return out({ok:true});
    }
    if(q.pin!==PIN) return out({ok:false,error:'Wrong PIN'});
    if(q.action==='status') rows.forEach((r,k)=>{if(r[0]===q.id) sh.getRange(k+1,9).setValue(clean(q.status,12))});
    if(q.action==='sold') props.setProperty('sold',JSON.stringify(q.sold));
    return out({ok:true,sold,orders:rows.slice(-60).reverse()});
  }catch(err){return out({ok:false,error:err.message})}
  finally{lock.releaseLock()}
}
