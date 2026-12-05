const ready=async p=>{
  try{await p.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Live document',null,{timeout:60000});}
  catch(e){console.log('Editor status',await p.locator('.office-notice').textContent(),p.frames().map(f=>f.url().split('?')[0]));
    const f=p.frames().find(f=>f.url().includes('/cool.html')) || p.mainFrame();console.log((await f.locator('body').innerText({timeout:5000}).catch(()=>'' )).slice(-1200));throw e;}
  await p.waitForFunction(()=>document.querySelector('.office-frame')?.getBoundingClientRect().height>=window.innerHeight/2,null,{timeout:5000});
  return p.frames().find(f=>f.url().includes('/cool.html'));
};

async function dismissIntro(f){
  const welcome=f.frameLocator('iframe.iframe-welcome-modal');
  const tour=f.locator('#modal-dialog-onboarding-tour-overlay');
  await f.locator('iframe.iframe-welcome-modal').or(tour).first().waitFor({state:'visible',timeout:3500}).catch(()=>{});
  if(await f.locator('iframe.iframe-welcome-modal').isVisible()){
    await welcome.locator('#slide-1-button').click();
    await welcome.locator('#slide-2-button').click();
    await welcome.locator('#slide-3-button').click();
  }
  if(await tour.waitFor({state:'visible',timeout:2500}).then(()=>true,()=>false)){
    await tour.getByRole('button',{name:'Skip',exact:true}).click();
  }
}
async function insert(p,f,text){
  await dismissIntro(f);
  try{await f.locator('#document-container').click({position:{x:400,y:180}});}
  catch(error){
    console.log('Workspace editor dimensions',await p.locator('.office-frame').boundingBox());
    console.log('Native editor dimensions',await f.locator('#document-container').boundingBox());
    console.log('Editor status',await p.locator('.office-status').textContent());
    if(process.env.BETA_TEST_SCREENSHOT)await p.screenshot({path:process.env.BETA_TEST_SCREENSHOT});
    throw error;
  }
  if(process.env.BETA_TEST_SCREENSHOT)await p.screenshot({path:process.env.BETA_TEST_SCREENSHOT});
  await p.keyboard.press('Control+End');await p.keyboard.press('Enter');await p.keyboard.type(text,{delay:15});
}

module.exports={ready,dismissIntro,insert};
