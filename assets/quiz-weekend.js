/* The weekly issue is promoted only after release, and only for its London weekend. */
(function(root,factory){
  'use strict';
  var api=factory();
  if(typeof module==='object'&&module.exports){module.exports=api;}
  else{api.mount(root);}
})(typeof window!=='undefined'?window:null,function(){
  'use strict';
  var SITE='https://equityandmarketsinsight.com';
  var ZONE='Europe/London';
  var format=new Intl.DateTimeFormat('en-GB',{timeZone:ZONE,year:'numeric',month:'2-digit',day:'2-digit',weekday:'short',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'});

  function londonParts(date){
    var p={};format.formatToParts(date).forEach(function(item){p[item.type]=item.value;});
    p.date=p.year+'-'+p.month+'-'+p.day;
    return p;
  }
  function addDays(date,days){
    var d=new Date(date+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+days);return d.toISOString().slice(0,10);
  }
  function text(value,max){return typeof value==='string'&&value.trim().length>0&&value.length<=max;}
  function instant(value){return typeof value==='string'&&/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/.test(value)&&Number.isFinite(Date.parse(value));}
  function resolveIssue(manifest,now,baseUrl){
    try{
      var p=londonParts(now),issue=manifest&&manifest.issue;
      if((p.weekday!=='Sat'&&p.weekday!=='Sun')||manifest.schema_version!==1||!issue||issue.status!=='published')return null;
      var friday=addDays(p.date,p.weekday==='Sat'?-1:-2);
      if(issue.week_ending!==friday||issue.id!=='week-'+friday)return null;
      if(!instant(issue.release_at)||!instant(issue.feature_until))return null;
      var release=new Date(issue.release_at),until=new Date(issue.feature_until),r=londonParts(release),u=londonParts(until);
      if(r.date!==addDays(friday,1)||r.hour!=='08'||r.minute!=='00'||r.second!=='00'||u.date!==addDays(friday,3)||u.hour!=='00'||u.minute!=='00'||u.second!=='00')return null;
      if(now<release||now>=until)return null;
      if(!text(issue.title,160)||!text(issue.summary,500)||issue.question_count!==10)return null;
      var quiz=new URL(issue.quiz_url);
      if(quiz.origin!==SITE||quiz.username||quiz.password||quiz.pathname!=='/KnowledgeQuizzes'||quiz.searchParams.get('quiz')!==issue.id||quiz.hash)return null;
      if(Array.from(quiz.searchParams.keys()).join(',')!=='quiz')return null;
      if(!issue.cover||!text(issue.cover.src,1000)||!text(issue.cover.alt,500))return null;
      var base=new URL('.',baseUrl),cover=new URL(issue.cover.src,base);
      if(cover.protocol!=='https:'||cover.username||cover.password||cover.hash||cover.origin!==base.origin||!cover.pathname.startsWith(base.pathname))return null;
      if(!/\.(?:png|jpe?g|webp|avif)$/i.test(cover.pathname))return null;
      cover.searchParams.set('issue',issue.id);
      return {id:issue.id,title:issue.title.trim(),summary:issue.summary.trim(),quizUrl:quiz.href,coverUrl:cover.href,coverAlt:issue.cover.alt.trim(),questionCount:issue.question_count};
    }catch(e){return null;}
  }

  function mount(win){
    if(!win||!win.document)return null;
    var doc=win.document,section=doc.getElementById('weekly-quiz'),weather=doc.getElementById('weather');
    if(!section||!weather)return null;
    var cover=doc.getElementById('wq-cover'),footer=doc.getElementById('weekend-section-link');
    var manifest=null,activeKey='',loadingKey='',request=0,imageRequest=0,stopped=false;
    function showWeather(){
      section.hidden=true;weather.hidden=false;activeKey='';loadingKey='';imageRequest++;
      if(footer){footer.href='#weather';footer.textContent="Today's Weather";}
      if(win.wxSync)win.wxSync();
    }
    function current(){return resolveIssue(manifest,new win.Date(),doc.baseURI);}
    function render(){
      var issue=current();
      if(!issue){showWeather();return;}
      var key=JSON.stringify(issue);
      if(key===activeKey||key===loadingKey)return;
      showWeather();loadingKey=key;
      var token=++imageRequest;
      cover.onload=function(){
        if(stopped||token!==imageRequest)return;
        var latest=current();
        if(!cover.naturalWidth||!latest||JSON.stringify(latest)!==key){showWeather();return;}
        doc.getElementById('wq-link').href=issue.quizUrl;
        doc.getElementById('wq-title').textContent=issue.title;
        doc.getElementById('wq-summary').textContent=issue.summary;
        doc.getElementById('wq-meta').textContent=issue.questionCount+' questions · Untimed · Free for everyone';
        cover.alt=issue.coverAlt;
        section.hidden=false;weather.hidden=true;activeKey=key;loadingKey='';
        if(footer){footer.href='#weekly-quiz';footer.textContent='Quiz of the week';}
        if(win.wxSync)win.wxSync();
      };
      cover.onerror=function(){if(!stopped&&token===imageRequest)showWeather();};
      cover.src=issue.coverUrl;
    }
    function refresh(){
      if(stopped)return Promise.resolve();
      render();
      var p=londonParts(new win.Date());
      if(p.weekday!=='Sat'&&p.weekday!=='Sun'){manifest=null;return Promise.resolve();}
      var token=++request;
      var url=new URL('knowledge-quizzes/weekly.json',doc.baseURI);
      url.searchParams.set('t',String(Math.floor(new win.Date().getTime()/60000)));
      return win.fetch(url.href,{cache:'no-store',credentials:'omit'}).then(function(response){
        if(!response.ok)throw new Error('Weekly issue unavailable');return response.json();
      }).then(function(data){
        if(stopped||token!==request)return;
        manifest=data;render();
      }).catch(function(){
        if(stopped||token!==request)return;
        manifest=null;showWeather();
      });
    }
    function onVisibility(){if(!doc.hidden)refresh();}
    var interval=win.setInterval(function(){if(!doc.hidden)refresh();},60000);
    doc.addEventListener('visibilitychange',onVisibility);
    refresh();
    return {refresh:refresh,stop:function(){stopped=true;win.clearInterval(interval);doc.removeEventListener('visibilitychange',onVisibility);cover.onload=null;cover.onerror=null;}};
  }
  return {resolveIssue:resolveIssue,mount:mount};
});
