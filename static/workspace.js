// Shared, local-only interaction helpers.
document.querySelectorAll('.result-tab').forEach((button,index,buttons)=>{
 function activate(){buttons.forEach(tab=>{const selected=tab===button;tab.setAttribute('aria-selected',String(selected));tab.tabIndex=selected?0:-1;document.getElementById(tab.dataset.panel).hidden=!selected;});}
 button.addEventListener('click',activate);
 button.addEventListener('keydown',event=>{let target;if(event.key==='ArrowRight')target=(index+1)%buttons.length;if(event.key==='ArrowLeft')target=(index-1+buttons.length)%buttons.length;if(event.key==='Home')target=0;if(event.key==='End')target=buttons.length-1;if(target!==undefined){event.preventDefault();buttons[target].click();buttons[target].focus();}});
});
// Give an explicit empty result when filtering existing tables.
document.querySelectorAll('input[type=search]').forEach(input=>{
 const map={refFilter:'refTable',foundFilter:'foundTable',failedFilter:'failedTable'};const table=document.getElementById(map[input.id]);if(!table)return;
 const empty=document.createElement('p');empty.className='search-empty';empty.textContent='没有匹配结果，试试其他关键词。';empty.hidden=true;table.parentElement.after(empty);
 input.addEventListener('input',()=>{queueMicrotask(()=>{empty.hidden=[...table.querySelectorAll('tbody tr')].some(row=>row.style.display!=='none'&&!row.hidden);});});
});
const task=document.querySelector('[data-task-running]');
if(task){let failed=0;const poll=async()=>{try{const response=await fetch('/api/task-status');if(!response.ok)throw new Error();const state=await response.json();if(!state.running){location.reload();return;}task.querySelector('[data-progress]').textContent=state.progress||'请稍候';failed=0;}catch{if(++failed>=3)task.querySelector('[data-progress]').textContent='暂时无法获取进度，请稍后刷新页面。';}setTimeout(poll,3000);};setTimeout(poll,3000);}
