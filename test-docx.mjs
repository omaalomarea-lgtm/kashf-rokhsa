import { Packer } from 'docx';
import { buildDocument } from './src/docxBuilder.js';
import fs from 'fs';
const rows = Array.from({length:40},(_,i)=>({name:i<20?`محمد بن عبدالله بن سعد القحطاني ${i+1}`:'',idNo:i<20?'10'+String(12345678+i):'',job:i<20?'معلم رياضيات':'',status:i<20?['licensed','registered','not'][i%3]:'',date:i<20?'15/06/1449':'',notes:i%3==2&&i<20?'لم يتمكن من التسجيل بسبب انتهاء فترة التسجيل':''}));
const state={school:{name:'ابتدائية الملك فهد',stage:'ابتدائي',principal:'خالد بن محمد العتيبي',hijri:{day:'29',month:'06',year:'1448'}},rows,signatures:{vice:'سعد الدوسري',principal:'خالد بن محمد العتيبي'}};
const buf = await Packer.toBuffer(buildDocument(state,{scope:process.argv[2]||'all',padTo15:true}));
fs.writeFileSync('/tmp/test.docx',buf); console.log('ok',buf.length);
