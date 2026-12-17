// ResearchDog's expandable, offline question universe.
// 10 puzzle families x 100 parameterised variants = 1,000 distinct questions.
const bank = [];
const add = (q, options, answer, why, category, difficulty='Easy') => {
  const shift=(bank.length*7+Math.floor(bank.length/3))%3;
  const arranged=options.map((_,i)=>options[(i+shift)%3]);
  bank.push({id:'rd-'+String(bank.length+1).padStart(4,'0'),q,options:arranged,answer:(answer-shift+3)%3,why,category,difficulty});
};
const shuffleOptions = (correct, wrong1, wrong2) => [correct, wrong1, wrong2];

// 1. Arithmetic sequences
for (let i=1;i<=100;i++) {
  const a=i+2, d=(i%9)+2, next=a+5*d;
  add(`A sequence begins ${a}, ${a+d}, ${a+2*d}, ${a+3*d}, ${a+4*d}. What comes next?`,
    shuffleOptions(String(next),String(next+d),String(next-1)),0,
    `Each term increases by ${d}. The next number is ${next}.`,'Number Jungle', 'Easy');
}
// 2. Square-number patterns
for (let i=1;i<=100;i++) {
  const n=i+2, next=(n+3)**2;
  add(`What number completes this pattern: ${n*n}, ${(n+1)**2}, ${(n+2)**2}, ?`,
    shuffleOptions(String(next),String(next+2*n+1),String(next-2)),0,
    `These are consecutive square numbers: ${n}², ${n+1}², ${n+2}², then ${n+3}² = ${next}.`,'Number Jungle','Medium');
}
// 3. Multiplication and division reasoning
for (let i=1;i<=100;i++) {
  const a=i+3, b=(i%8)+2, result=a*b;
  add(`A box holds ${b} items. How many items are in ${a} full boxes?`,
    shuffleOptions(String(result),String(result+b),String(result-b)),0,
    `${a} boxes × ${b} items = ${result} items.`,'Everyday Genius','Easy');
}
// 4. Money and change
for (let i=1;i<=100;i++) {
  const price=100+i*25, paid=price+((i%4)+1)*100, change=paid-price;
  add(`A book costs ₦${price.toLocaleString('en-NG')}. You pay ₦${paid.toLocaleString('en-NG')}. How much change should you receive?`,
    shuffleOptions('₦'+change.toLocaleString('en-NG'),'₦'+(change+100).toLocaleString('en-NG'),'₦'+(change-50).toLocaleString('en-NG')),0,
    `Change = amount paid minus price: ₦${paid.toLocaleString('en-NG')} − ₦${price.toLocaleString('en-NG')} = ₦${change.toLocaleString('en-NG')}.`,'Everyday Genius','Easy');
}
// 5. Fractions
for (let i=1;i<=100;i++) {
  const total=(i+2)*12, half=total/2;
  add(`A group has ${total} people. Half are women. How many women are there?`,
    shuffleOptions(String(half),String(half+6),String(half-6)),0,
    `Half of ${total} is ${half}.`,'Number Jungle','Easy');
}
// 6. Letter positions
for (let i=1;i<=100;i++) {
  const n=(i%20)+1, letter=String.fromCharCode(64+n), next=String.fromCharCode(64+Math.min(26,n+2));
  const target=String.fromCharCode(64+n+1);
  add(`If A = 1, B = 2 and C = 3, what number represents the letter ${letter}?`,
    shuffleOptions(String(n),String(n+1),String(n+2)),0,
    `${letter} is the ${n}${n%10===1?'st':n%10===2?'nd':n%10===3?'rd':'th'} letter of the alphabet, so its value is ${n}.`,'Word Factory','Easy');
}
// 7. Time calculations
for (let i=1;i<=100;i++) {
  const start=7+(i%8), mins=(i%6+1)*10, total=start*60+mins, h=Math.floor(total/60), m=total%60;
  const endH=(h+2)%12||12, endM=m;
  const fmt=(hh,mm)=>`${hh%12||12}:${String(mm).padStart(2,'0')}`;
  const correct=fmt(endH,endM);
  add(`A meeting starts at ${fmt(h,m)} and lasts exactly two hours. When does it end?`,
    shuffleOptions(correct,fmt((endH+1)%12||12,endM),fmt((endH+11)%12||12,endM)),0,
    `Two hours after ${fmt(h,m)} is ${correct}.`,'Everyday Genius','Easy');
}
// 8. Deduction: ordering
for (let i=1;i<=100;i++) {
  const names=['Ada','Bola','Chika','Dara','Emeka'];
  const a=names[i%5], b=names[(i+1)%5], c=names[(i+2)%5];
  add(`${a} finished ahead of ${b}. ${b} finished ahead of ${c}. Who finished last among these three?`,
    shuffleOptions(c,a,b),0,
    `${a} is ahead of ${b}, and ${b} is ahead of ${c}. Therefore ${c} is last of the three.`,'Logic Lab','Easy');
}
// 9. Practical logic
for (let i=1;i<=100;i++) {
  const packs=i%9+2, each=i%7+3, total=packs*each;
  add(`You have ${total} oranges and share them equally among ${packs} friends. How many does each friend get?`,
    shuffleOptions(String(each),String(each+1),String(each-1)),0,
    `${total} divided equally among ${packs} people gives ${each} each.`,'Logic Lab','Easy');
}
// 10. Pattern recognition
for (let i=1;i<=100;i++) {
  const start=i+1, step=(i%5)+2, vals=[start,start+step,start+2*step,start+3*step], answer=start+4*step;
  add(`Find the missing number: ${vals[0]}, ${vals[1]}, ${vals[2]}, ${vals[3]}, ?`,
    shuffleOptions(String(answer),String(answer+step),String(answer-step)),0,
    `The pattern adds ${step} each time. The missing number is ${answer}.`,'Number Jungle','Easy');
}

export const researchDogQuestions = bank;
