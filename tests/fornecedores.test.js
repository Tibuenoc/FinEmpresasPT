const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

class Sheet {
  constructor(){this.rows=[['ID','Fornecedor','Categoria','Dia_Vencimento','Tipo','Valor_Padrao','Ativo'],[4,'Fornecedor A','Internet',31,'fixo',40,true]];}
  getDataRange(){return {getValues:()=>this.rows.map(r=>r.slice())};}
  getLastRow(){return this.rows.length;}
  getRange(r,c){return {setValue:v=>{
    if(c===5 && !['fixo','budget'].includes(v)) throw new Error('violates data validation');
    this.rows[r-1][c-1]=v;
  }};}
}

test('supplier default value accepts Portuguese decimal input',()=>{
  const sheet=new Sheet();
  const c=vm.createContext({console,Date,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'),c);
  c._sheet=()=>sheet;
  c._sheetData=()=>sheet.rows.slice(1).map(r=>Object.fromEntries(sheet.rows[0].map((h,i)=>[h,r[i]])));
  const result=c.guardarPagamento({id:4,fornecedor:'Fornecedor A',categoria:'Internet',dia:31,tipo:'fixo',valorPadrao:'77,77'});
  assert.equal(sheet.rows[1][5],77.77);
  assert.equal(result.pagamentos[0].valorPadrao,77.77);
});

test('variable supplier remains compatible with legacy budget validation',()=>{
  const sheet=new Sheet();
  const c=vm.createContext({console,Date,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'),c);
  c._sheet=()=>sheet;
  c._sheetData=()=>sheet.rows.slice(1).map(r=>Object.fromEntries(sheet.rows[0].map((h,i)=>[h,r[i]])));
  c.guardarPagamento({id:4,fornecedor:'Fornecedor A',categoria:'Internet',dia:31,tipo:'variavel',valorPadrao:77.77});
  assert.equal(sheet.rows[1][4],'budget');
});
