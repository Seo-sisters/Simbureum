/**
 * 우리 동네 심부름 - 구글 시트 연결 스크립트
 * 1) 아래 두 값을 바꿔 주세요.
 *    KEY       : 아무도 모를 비밀 단어 (config.js 의 KEY 와 똑같이)
 *    FOLDER_ID : 카드 그림을 넣은 드라이브 폴더 주소의 마지막 부분
 *                (예: https://drive.google.com/drive/folders/1AbC...xyz  →  1AbC...xyz)
 * 2) 배포 > 새 배포 > 유형: 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 배포
 */
const KEY = '여기에-비밀단어';
const FOLDER_ID = '여기에-드라이브-폴더-ID';

function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(name, header){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); if(header) sh.appendRow(header); }
  return sh;
}
function state_(){
  const sh = sheet_('설정');
  if(sh.getRange('A1').getValue() === ''){
    sh.getRange('A1:C1').setValues([['게임','켜짐', 0]]);
    sh.getRange('A3').setValue('B1 칸을 "꺼짐"으로 바꾸면 게임이 꺼져요. 다시 "켜짐"으로 바꾸면 켜져요.');
  }
  return sh;
}
function readState_(){
  const sh = state_(), v = String(sh.getRange('B1').getValue()).trim();
  let t = Number(sh.getRange('C1').getValue()) || 0;
  // 시트에서 직접 바꾼 경우: 값이 바뀌었는데 시각이 그대로면 지금 시각으로 기록
  const props = PropertiesService.getScriptProperties();
  if(props.getProperty('lastV') !== v){ if(props.getProperty('lastV') !== null) { t = Date.now(); sh.getRange('C1').setValue(t); } props.setProperty('lastV', v); }
  return { off: v === '꺼짐', t: t };
}
function onEdit(e){
  // 시트에서 B1을 직접 바꾸면 바꾼 시각을 기록해요
  if(e && e.range && e.range.getSheet().getName()==='설정' && e.range.getA1Notation()==='B1'){
    e.range.getSheet().getRange('C1').setValue(Date.now());
    PropertiesService.getScriptProperties().setProperty('lastV', String(e.value||'').trim());
  }
}

function doGet(e){
  const p = e.parameter || {};
  if(p.key !== KEY) return out_({error:'key'});
  try{
    if(p.action === 'state') return out_(readState_());
    if(p.action === 'cards'){
      const files = [], it = DriveApp.getFolderById(FOLDER_ID).getFiles();
      while(it.hasNext()){ const f = it.next(); if(/^image\//.test(f.getMimeType())) files.push({id:f.getId(), name:f.getName(), updated:f.getLastUpdated().getTime()}); }
      return out_({files: files});
    }
    if(p.action === 'img'){
      // 게임용 작은 크기(가로 600px)로 받아와요
      const f = DriveApp.getFileById(p.id);
      if(f.getParents().next().getId() !== FOLDER_ID) return out_({error:'folder'});
      let blob;
      try{
        blob = UrlFetchApp.fetch('https://drive.google.com/thumbnail?sz=w600&id=' + p.id,
          {headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}}).getBlob();
      }catch(err){ blob = f.getBlob(); }
      return out_({data: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes())});
    }
    return out_({error:'action'});
  }catch(err){ return out_({error:String(err)}); }
}

function doPost(e){
  const p = e.parameter || {};
  if(p.key !== KEY) return out_({error:'key'});
  const body = JSON.parse(e.postData.contents || '{}');
  try{
    if(p.action === 'setOff'){
      const sh = state_(), cur = readState_();
      if(Number(body.t) > cur.t){
        const v = body.off ? '꺼짐' : '켜짐';
        sh.getRange('B1:C1').setValues([[v, Number(body.t)]]);
        PropertiesService.getScriptProperties().setProperty('lastV', v);
      }
      return out_(readState_());
    }
    if(p.action === 'log'){
      const sh = sheet_('놀이 기록', ['날짜','시각','종류','내용']);
      const rows = (body.rows || []).map(r => [r[0], r[1], r[2], r[3]]);
      if(rows.length) sh.getRange(sh.getLastRow()+1, 1, rows.length, 4).setValues(rows);
      return out_({ok:true, n:rows.length});
    }
    return out_({error:'action'});
  }catch(err){ return out_({error:String(err)}); }
}

/** 처음 한 번: 위 메뉴에서 setup 을 골라 실행하고 권한을 허용해 주세요 (드라이브·시트·외부 요청) */
function setup(){ state_(); DriveApp.getFolderById(FOLDER_ID).getName(); UrlFetchApp.fetch('https://www.google.com'); }
