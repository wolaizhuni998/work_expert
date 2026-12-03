import { randomBytes, scryptSync, timingSafeEqual } from 'node:crypto';
import type { DatabaseSync } from 'node:sqlite';

interface AccountRow {
 username:string;
 displayName:string;
 salt:string;
 digest:string;
 createdAt:string;
}

export class LocalAccount {
 private signedIn=false;
 private failures=0;
 private lockedUntil=0;

 constructor(private db:DatabaseSync){
  db.exec('CREATE TABLE IF NOT EXISTS local_account (id INTEGER PRIMARY KEY CHECK(id=1), username TEXT NOT NULL, displayName TEXT NOT NULL, salt TEXT NOT NULL, digest TEXT NOT NULL, createdAt TEXT NOT NULL)');
 }

 private record(){
  return this.db.prepare('SELECT username,displayName,salt,digest,createdAt FROM local_account WHERE id=1').get() as AccountRow|undefined;
 }

 status(){
  const row=this.record();
  return {
   registered:!!row,
   signedIn:this.signedIn,
   profile:this.signedIn&&row?{username:row.username,displayName:row.displayName,createdAt:row.createdAt}:null,
  };
 }

 canAccess(){return this.signedIn||!this.record();}

 register(username:unknown,displayName:unknown,password:unknown){
  if(this.record())throw new Error('此工作区已有本地账号');
  if(typeof username!=='string'||!/^[a-zA-Z0-9_.-]{3,32}$/.test(username.trim()))throw new Error('用户名需为 3–32 位字母、数字、点、下划线或连字符');
  const name=this.validName(displayName);
  if(typeof password!=='string'||password.length<8||password.length>128)throw new Error('密码需为 8–128 个字符');
  const salt=randomBytes(16).toString('hex');
  const digest=scryptSync(password,salt,64).toString('hex');
  this.db.prepare('INSERT INTO local_account VALUES(1,?,?,?,?,?)').run(username.trim().toLowerCase(),name,salt,digest,new Date().toISOString());
  this.signedIn=true;
  return this.status();
 }

 login(username:unknown,password:unknown){
  if(Date.now()<this.lockedUntil)throw new Error('尝试次数过多，请稍等 30 秒再登录');
  const row=this.record();
  if(!row||typeof username!=='string'||typeof password!=='string'||password.length>128)throw new Error('用户名或密码错误');
  const digest=scryptSync(password,row.salt,64);
  if(!timingSafeEqual(digest,Buffer.from(row.digest,'hex'))||row.username!==username.trim().toLowerCase()){
   if(++this.failures>=5){this.lockedUntil=Date.now()+30000;this.failures=0;}
   throw new Error('用户名或密码错误');
  }
  this.failures=0;
  this.signedIn=true;
  return this.status();
 }

 updateName(displayName:unknown){
  if(!this.signedIn)throw new Error('请先登录');
  this.db.prepare('UPDATE local_account SET displayName=? WHERE id=1').run(this.validName(displayName));
  return this.status();
 }

 logout(){this.signedIn=false;return this.status();}

 private validName(value:unknown){
  if(typeof value!=='string'||!value.trim()||value.trim().length>40)throw new Error('昵称需为 1–40 个字符');
  return value.trim();
 }
}
