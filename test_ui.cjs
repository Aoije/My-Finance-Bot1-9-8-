const fs = require("node:fs"), assert = require("node:assert/strict");
const source = fs.readFileSync("webapp_ui.py","utf8");
const fmt = source.match(/const fmt = .*;/)[0];
const progress = source.split("function progress(")[1].split("function recent(")[0];
const el = (tag, attrs, ...kids) => ({tag,attrs,kids,append(x){kids.push(x)}});
// Run the production formatter and progress renderer against a minimal element tree.
const render = new Function("el",fmt+"\nreturn function progress("+progress)(el);
for (const [spent,status] of [[4000,"порог 80%"],[5000,"достигнут"],[5000.01,"превышен"]]) {
 const tree = render(([]).concat({name:"Еда",spent,limit:5000,warn:true,status}),"₽","");
 const row = tree.kids[0], caption = row.kids[0].kids[1].kids[0];
 assert.ok(caption.endsWith(status));
 assert.equal(row.kids[1].kids[0].attrs.class.includes("over"),spent>5000);
 if(spent>5000) assert.ok(caption.includes(",01"));
 console.log(caption);
}
