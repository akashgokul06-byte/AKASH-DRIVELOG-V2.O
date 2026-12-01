/**
 * AKASH DRIVELOG — REBUILT BACKEND
 * Spreadsheet-backed API. Deploy as Web App: Execute as Me; Access Anyone.
 * Uses JSONP for GET and doPost for writes. Existing Journeys sheet is preserved.
 */
const DL = {
  journeys: ["Date","Vehicle","Start","Destination","Trip Name","Start Odo","End Odo","Distance (KM)","Notes","Logged At","Round Trip","Via / Stops","Journey ID"],
  fuel: ["Date","Vehicle","Liters","Rate / L","Total Cost","Odometer","Logged At"],
  maintenance: ["Date","Vehicle","Service","Cost (INR)","Odometer","Notes","Logged At","Service Interval (KM)"],
  fleet: ["Vehicle","Type","Active","Created At"]
};
function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try {
    if (p.action === "health") result = {status:"success", app:"AKASH DRIVELOG", version:"2.0", time:new Date().toISOString()};
    else result = readAll_();
  } catch (err) { result = {status:"error", message:String(err && err.message || err)}; }
  const body = JSON.stringify(result);
  const cb = String(p.callback || "");
  if (cb) {
    if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(cb)) {
      return ContentService.createTextOutput("/* invalid callback */").setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(cb + "(" + body + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  let result;
  try {
    const raw = e && e.postData && e.postData.contents || "{}";
    const req = JSON.parse(raw);
    result = write_(req);
  } catch (err) { result = {status:"error", message:String(err && err.message || err)}; }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}
function db_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Bind this Apps Script project to the DriveLog Google Sheet.");
  ensure_(ss,"Journeys",DL.journeys);
  ensure_(ss,"Fuel_Logs",DL.fuel);
  ensure_(ss,"Maintenance_Logs",DL.maintenance);
  ensure_(ss,"Fleet",DL.fleet);
  return ss;
}
function ensure_(ss,name,headers) {
  let sh=ss.getSheetByName(name);
  if(!sh) sh=ss.insertSheet(name);
  if(sh.getLastRow()===0) sh.appendRow(headers);
  else {
    const have=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0];
    headers.forEach((h,i)=>{if(have.indexOf(h)<0) sh.getRange(1,sh.getLastColumn()+1).setValue(h);});
  }
  return sh;
}
function rows_(sh) {
  if(sh.getLastRow()<2) return [];
  const vals=sh.getDataRange().getValues(), heads=vals[0];
  return vals.slice(1).map((r,i)=>{
    const o={rowIndex:i+2};
    heads.forEach((h,j)=>o[h]=r[j] instanceof Date ? Utilities.formatDate(r[j],Session.getScriptTimeZone(),"yyyy-MM-dd") : r[j]);
    return o;
  });
}
function readAll_() {
  const ss=db_();
  return {status:"success", journeys:rows_(ss.getSheetByName("Journeys")).map(r=>({
    id:String(r["Journey ID"]||r.rowIndex),rowIndex:r.rowIndex,date:String(r.Date||""),
    vehicle:String(r.Vehicle||"Car Mode"),startPlace:String(r.Start||""),destination:String(r.Destination||""),
    tripName:String(r["Trip Name"]||""),startOdo:r["Start Odo"]||"",endOdo:r["End Odo"]||"",
    distance:Number(r["Distance (KM)"])||0,notes:String(r.Notes||""),roundTrip:truth_(r["Round Trip"]),
    stops:String(r["Via / Stops"]||"").split("||").filter(Boolean)
  })), fuel:rows_(ss.getSheetByName("Fuel_Logs")), maintenance:rows_(ss.getSheetByName("Maintenance_Logs")),
  fleet:rows_(ss.getSheetByName("Fleet"))};
}
function truth_(v){return v===true||v===1||["true","yes","1","y"].indexOf(String(v).toLowerCase())>=0;}
function write_(req) {
  const ss=db_(), type=String(req.type||""), p=req.payload||{};
  if(type==="journey_add") {
    const sh=ss.getSheetByName("Journeys");
    const id=String(p.id||Date.now());
    sh.appendRow([p.date||"",p.vehicle||"Car Mode",p.startPlace||"",p.destination||"",p.tripName||"",
      p.startOdo||"",p.endOdo||"",Number(p.distance)||0,p.notes||"",new Date(),!!p.roundTrip,
      Array.isArray(p.stops)?p.stops.join("||"):(p.stops||""),id]);
    return {status:"success",id:id};
  }
  if(type==="journey_update") {
    const sh=ss.getSheetByName("Journeys"), row=Number(p.rowIndex);
    if(row<2||row>sh.getLastRow()) throw new Error("Journey row not found.");
    const vals=[p.date||"",p.vehicle||"Car Mode",p.startPlace||"",p.destination||"",p.tripName||"",
      p.startOdo||"",p.endOdo||"",Number(p.distance)||0,p.notes||"",new Date(),!!p.roundTrip,
      Array.isArray(p.stops)?p.stops.join("||"):(p.stops||""),p.id||""];
    sh.getRange(row,1,1,13).setValues([vals]); return {status:"success"};
  }
  if(type==="journey_delete") {
    const row=Number(p.rowIndex); if(row<2) throw new Error("Invalid row.");
    ss.getSheetByName("Journeys").deleteRow(row); return {status:"success"};
  }
  if(type==="fuel_add") {
    ss.getSheetByName("Fuel_Logs").appendRow([p.date||"",p.vehicle||"",Number(p.liters)||0,Number(p.rate)||0,Number(p.cost)||0,p.odo||"",new Date()]);
    return {status:"success"};
  }
  if(type==="maintenance_add") {
    ss.getSheetByName("Maintenance_Logs").appendRow([p.date||"",p.vehicle||"",p.service||"",Number(p.cost)||0,p.odo||"",p.notes||"",new Date(),Number(p.interval)||0]);
    return {status:"success"};
  }
  if(type==="fleet_add") {
    ss.getSheetByName("Fleet").appendRow([p.name||"",p.type||"Bike",true,new Date()]);
    return {status:"success"};
  }
  throw new Error("Unsupported operation: "+type);
}
