const fs=require('fs');
const plan={
 'src/encryption.ts':[
  ['encryption: 未対応のハッシュアルゴリズムです: ${algorithm}','encryption: unsupported hash algorithm: ${algorithm}',1],
  ['encryption: <${tag}> に ${name} 属性がありません','encryption: <${tag}> is missing the ${name} attribute',2],
  ['encryption: ${name} が数値ではありません: ${raw}','encryption: ${name} is not a number: ${raw}',1],
  ["encryption: CFB シグネチャが不正です","encryption: invalid CFB signature",1],
  ["encryption: セクタが範囲外です","encryption: sector out of range",1],
  ["encryption: FAT セクタ数が不足しています","encryption: not enough FAT sectors",1],
  ["encryption: FAT チェーンが循環しています","encryption: FAT chain is circular",1],
  ["encryption: FAT チェーンが範囲外です","encryption: FAT chain out of range",1],
  ["encryption: ルートディレクトリがありません","encryption: missing root directory",1],
  ["encryption: ミニ FAT チェーンが循環しています","encryption: mini FAT chain is circular",1],
  ["encryption: ミニストリームが範囲外です","encryption: mini stream out of range",1],
  ["encryption: EncryptedPackage が短すぎます","encryption: EncryptedPackage too short",1],
  ["encryption: EncryptedPackage の長さが不正です","encryption: invalid EncryptedPackage length",1],
  ["encryption: EncryptedPackage が途中で切れています","encryption: EncryptedPackage is truncated",1],
  ["encryption: 暗号化された Office ファイル (CFB) ではありません","encryption: not an encrypted Office file (CFB)",1],
  ["encryption: EncryptionInfo ストリームがありません","encryption: missing EncryptionInfo stream",1],
  ["encryption: EncryptedPackage ストリームがありません","encryption: missing EncryptedPackage stream",1],
  ["encryption: EncryptionInfo が短すぎます","encryption: EncryptionInfo too short",1],
  ['encryption: 未対応の暗号化方式です (version ${major}.${minor}, flags 0x${flags.toString(16)})','encryption: unsupported encryption scheme (version ${major}.${minor}, flags 0x${flags.toString(16)})',1],
  ["encryption: パスワードが違います (またはファイルが破損しています)","encryption: wrong password (or corrupted file)",1],
  ["encryption: データ整合性の検証に失敗しました (パスワード不一致または改ざん)","encryption: data integrity check failed (wrong password or tampering)",1],
 ],
 'src/xls-reader.ts':[
  ["xls: CFB シグネチャが不正です","xls: invalid CFB signature",1],
  ["xls: セクタが範囲外です","xls: sector out of range",1],
  ["xls: FAT セクタ数が不足しています","xls: not enough FAT sectors",1],
  ["xls: FAT チェーンが循環しています","xls: FAT chain is circular",1],
  ["xls: FAT チェーンが範囲外です","xls: FAT chain out of range",1],
  ["xls: ルートディレクトリがありません","xls: missing root directory",1],
  ["xls: ミニ FAT チェーンが循環しています","xls: mini FAT chain is circular",1],
  ["xls: ミニストリームが範囲外です","xls: mini stream out of range",1],
  ["xls: レコードが途中で切れています","xls: record is truncated",1],
  ["xls: 文字列データが途中で切れています","xls: string data is truncated",2],
  ["xls: シートがありません","xls: no sheets",1],
  ["xls: Workbook ストリームが見つかりません","xls: Workbook stream not found",1],
 ],
 'src/signature.ts':[
  ["signature: [Content_Types].xml に </Types> がありません","signature: missing </Types> in [Content_Types].xml",1],
  ["signature: _rels/.rels に </Relationships> がありません","signature: missing </Relationships> in _rels/.rels",1],
  ["signature: [Content_Types].xml がありません","signature: missing [Content_Types].xml",1],
 ],
 'src/xls-ptg.ts':[
  ['未知の Ptg: 0x${id.toString(16)}','unknown Ptg: 0x${id.toString(16)}',1],
 ],
 'test/encryption.test.ts':[
  ['/パスワード/','/password/i',2],
 ],
};
let bad=0;
for(const [file,list] of Object.entries(plan)){
  let s=fs.readFileSync(file,'utf8');
  for(const [a,b,n] of list){
    const c=s.split(a).length-1;
    if(c!==n){ console.log('COUNT MISMATCH',file,JSON.stringify(a),'expected',n,'got',c); bad++; continue; }
    s=s.split(a).join(b);
  }
  fs.writeFileSync(file,s);
}
console.log(bad? 'FAILED':'OK: all replacements applied');
