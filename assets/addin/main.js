// WPS ET only. Fixed operations derived from lc2panda/wps-skills (MIT).
// Fixed demo or authenticated, bounded local tasks. No code execution protocol.
var swarmBusy = false, swarmStarted = false, attempted = {};
function SwarmStatus() {
    alert(swarmBusy ? "正在工作。切换工作簿即可停止。" :
        "加载项已就绪。请在 DSH 中输入 /wps-mouse-swarm 或在 Codex 中输入 $wps-mouse-swarm，后面加上你的填表需求。");
    return true;
}
function SwarmLoad() {
    if (!swarmStarted) { swarmStarted = true; setTimeout(checkSwarm, 400); }
    return true;
}
function activeDemo(expected) {
    var book = Application.ActiveWorkbook;
    if (!book || (expected && book.Name !== expected)) return null;
    var hit = /^WPS-(?:Swarm|Job|Convert)-([0-9]{4,5})-([a-f0-9]{32})\.(?:xlsx|xls|et)$/.exec(book.Name);
    if (!hit || +hit[1] < 1024 || +hit[1] > 65535) return null;
    var full = String(book.FullName).replace(/^file:\/\//,"");
    var wanted = SWARM_ROOT + "/" + book.Name;
    if (full !== wanted && decodeURI(full) !== wanted) return null;
    var sheet = book.ActiveSheet;
    var mode=book.Name.split("-")[1];
    if ((mode==="Convert") !== /\.(xls|et)$/.test(book.Name)) return null;
    if (mode==="Swarm" && (sheet.Name !== "经营概览" || sheet.Range("B2").Value2 !== "经营数据动态分析")) return null;
    return {mode:mode,book:book, sheet:sheet, name:book.Name, port:hit[1], token:hit[2]};
}
function checkSwarm() {
    try {
        var book = Application.ActiveWorkbook;
        if (book && /^WPS-(?:Swarm|Job|Convert)-/.test(book.Name) && !attempted[book.Name]) {
            var demo = activeDemo();
            if (demo) { attempted[demo.name] = true; startDemo(demo); return; }
        }
    } catch(e) {}
    setTimeout(checkSwarm, 1200);
}
function startDemo(demo) {
    swarmBusy = true;
    var seq = 0, nextPage = 0, nextRow = 0, phase = "begin", stopped = false;
    var url = "http://127.0.0.1:" + demo.port + "/" + demo.token;
    var task = {}, offset = 1, count = 0, zoom = 100;
    function stop() {
        if (stopped) return;
        stopped = true; swarmBusy = false; setTimeout(checkSwarm, 1200);
    }
    function fail(e) { post({error:String(e).slice(0,160)}, true); }
    function post(data, terminal) {
        if (stopped) return;
        try {
            var q = new XMLHttpRequest();
            q.open("POST", url, true);
            q.timeout = 25000;
            q.onerror = q.ontimeout = stop;
            q.onload = function(){
                if (terminal || q.status !== 200) { stop(); return; }
                try {
                    var m = JSON.parse(q.responseText);
                    if (m.end) { stop(); return; }
                    if (m.seq !== seq) throw Error("流程编号不匹配");
                    seq++;
                    // Yield to WPS so that its grid and native charts can repaint.
                    setTimeout(function(){
                        try { post(step(m), false); } catch(e) { fail(e); }
                    }, 6);
                } catch(e) { fail(e); }
            };
            q.send(JSON.stringify({seq:seq,data:data}));
        } catch(e) { stop(); }
    }
    function blank(v) { return v === null || v === undefined || v === ""; }
    function geometry(w,s) {
        return {x:w.PointsToScreenPixelsX(0),y:w.PointsToScreenPixelsY(0),
            zoom:w.Zoom,charts:s.ChartObjects().Count};
    }
    function step(m) {
        var ctx = activeDemo(demo.name);
        if (!ctx) throw Error("工作簿或工作表已切换");
        if (ctx.mode!=="Swarm") return taskStep(ctx,m,task);
        var s = ctx.sheet, w = Application.ActiveWindow;
        if (phase === "begin" && m.op === "prepare") {
            if (s.ChartObjects().Count !== 7 || !blank(s.Range("C6").Value2) || !blank(s.Range("AH91").Value2))
                throw Error("模板已被修改");
            w.ScrollColumn=1; w.ScrollRow=1; w.Zoom=100; phase="measure";
            return geometry(w,s);
        }
        if (phase === "measure" && m.op === "measure" && Number.isInteger(m.zoom) && m.zoom>=55 && m.zoom<=100) {
            zoom=m.zoom; w.Zoom=zoom; phase="play"; return geometry(w,s);
        }
        if (phase !== "play" || w.Zoom !== zoom || w.ScrollRow !== offset || w.ScrollColumn !== 1)
            throw Error("演示中发生了滚动或缩放");
        if (m.op === "scroll" && nextRow === 0 && (nextPage === 1 || nextPage === 2) &&
            Number.isInteger(m.to) && m.to > offset && m.to <= 1+41*nextPage) {
            offset=m.to; w.ScrollRow=offset;
            return {scroll:w.ScrollRow};
        }
        if (m.op === "write" && nextPage<3 && m.page === nextPage && m.row === nextRow && offset === 1+41*nextPage) {
            var batch=SWARM_PLAN[nextPage][nextRow], done=[];
            for (var i=0; i<batch.length; ++i) {
                var a=batch[i][1], value=batch[i][2], cell=s.Range(a);
                if (!blank(cell.Value2) || cell.HasFormula === true) throw Error(a+" 已有内容");
                if (typeof value === "string" && value.charAt(0) === "=") cell.Formula=value;
                else cell.Value2=value;
                var got=cell.Value2;
                if (blank(got)) throw Error(a+" 写入后仍为空");
                done.push(a); count++;
            }
            if (++nextRow === SWARM_PLAN[nextPage].length) {nextPage++; nextRow=0;}
            return {done:done};
        }
        if (m.op === "save" && nextPage === 3 && count === 503) {
            var totals=["C37","E37","G37","I37","AH90","AH91"].map(function(a){return s.Range(a).Value2});
            if (totals[3]!==58733 || totals[4]!==58733) throw Error("利润合计不符");
            ctx.book.Save(); phase="saved";
            return {saved:!!ctx.book.Saved, totals:totals, count:count};
        }
        throw Error("演示步骤异常，已停止");
    }
    post({ready:true,version:SWARM_VERSION}, false);
}

// Authenticated job protocol. Active path is rechecked by step() on every request.
function taskStep(ctx,m,state) {
    var book=ctx.book, s=ctx.sheet, w=Application.ActiveWindow;
    function need(ok,why) { if (!ok) throw Error(why); }
    function view() {
        var r=w.VisibleRange;
        state.row=w.ScrollRow; state.col=w.ScrollColumn;
        var px=w.PointsToScreenPixelsX(0),py=w.PointsToScreenPixelsY(0);
        // Use viewport-relative coordinates so fractional point rounding does
        // not accumulate across thousands of offscreen rows and columns.
        if (m.op==="sheet" || m.op==="init") {
            state.base=(state.row===1 && state.col===1) ? [px,py] : null;
        }
        var a=state.col,letters="";
        while (a>0) { a--; letters=String.fromCharCode(65+(a%26))+letters; a=Math.floor(a/26); }
        if (state.base && (state.col>1 || state.row>1)) {
            var start=s.Range(letters+state.row);
            px=state.base[0]-start.Left*1.2; py=state.base[1]-start.Top*1.2;
        }
        return {x:px,y:py,row:state.row,col:state.col,z:w.Zoom,visible:[r.Row,r.Column,r.Rows.Count,r.Columns.Count]};
    }
    function valid(a) { return typeof a==="string" && /^[A-Z]{1,3}[1-9]\d{0,6}(:[A-Z]{1,3}[1-9]\d{0,6})?$/.test(a); }
    function rgb(v) {
        need(/^#[0-9a-fA-F]{6}$/.test(v),"颜色格式错误");
        return parseInt(v.slice(1,3),16)+256*parseInt(v.slice(3,5),16)+65536*parseInt(v.slice(5),16);
    }
    function style(r,o) {
        if (o.fill) r.Interior.Color=rgb(o.fill);
        if (o.color) r.Font.Color=rgb(o.color);
        if (o.bold!==undefined) r.Font.Bold=o.bold;
        if (o.size) r.Font.Size=o.size;
        if (o.format) r.NumberFormat=o.format;
        if (o.align) r.HorizontalAlignment=({left:-4131,center:-4108,right:-4152})[o.align];
        if (o.wrap!==undefined) r.WrapText=o.wrap;
        if (o.width) r.ColumnWidth=o.width;
        if (o.height) r.RowHeight=o.height;
    }
    function perform(op) {
        need(valid(op.a),"非法单元格");
        var r=s.Range(op.a),c=op.chart;
        if(c) {
            var t=({column:51,bar:57,line:4,pie:5,area:1,doughnut:-4120,scatter:-4169})[c.type];
            need(typeof t==="number" && valid(c.source) && r.Width>0 && r.Height>0,"图表参数无效");
            var chart=s.ChartObjects().Add(r.Left,r.Top,r.Width,r.Height).Chart;
            chart.SetSourceData(s.Range(c.source)); chart.ChartType=t;
            if(c.title) { chart.HasTitle=true; chart.ChartTitle.Text=c.title; }
        } else {
            if(op.f!==undefined || op.v!==undefined || op.clear) {
                need(op.a.indexOf(":")<0,"只允许单个写入目标");
                need(op.replace===true || ((r.Value2===null||r.Value2===undefined||r.Value2==="") && !r.HasFormula),op.a+" 已有内容");
                if(op.f!==undefined) {
                    need(/^=/.test(op.f) && !/[\[\]|\\\x00-\x1f]/.test(op.f) && !/(?:DDE|WEBSERVICE|HYPERLINK|CALL|EXEC|REGISTER|RTD|INDIRECT)\s*\(/i.test(op.f),"公式不受支持");
                    r.Formula=op.f;
                    need(!!r.HasFormula || String(r.Formula).charAt(0)==="=",op.a+" 公式写入失败");
                } else if(op.clear) {
                    need(op.replace===true,"未指定清空权限"); r.ClearContents();
                } else {
                    need(["number","string","boolean"].indexOf(typeof op.v)>=0,"无效值");
                    if(typeof op.v==="string") {
                        // The leading apostrophe is the worksheet literal-text escape.
                        r.Value2=/^[=+@\-\d'\s]/.test(op.v) ? "'"+op.v : op.v;
                        need(!r.HasFormula,op.a+" 文字被识别为公式");
                    } else r.Value2=op.v;
                }
            } else need(!!op.style,"缺少操作");
            if(op.style) style(r,op.style);
        }
        return op.a;
    }
    if(!state.started) {
        need(SWARM_AUTH && m.auth===SWARM_AUTH,"任务来源未确认");
        state.started=true; state.total=0;
        if(ctx.mode==="Convert") {
            need(m.op==="convert","转换模式不允许编辑");
            var path=SWARM_ROOT+"/"+ctx.name+".xlsx";
            book.SaveAs(path,51); state.finished=true;
            return {saved:!!book.Saved};
        }
        need(m.op==="init" && Number.isInteger(m.total) && m.total>0 && m.total<=50000,"任务初始化错误");
        state.expected=m.total; state.name=s.Name;
        w.Zoom=100; w.ScrollColumn=1; w.ScrollRow=1;
        return view();
    }
    need(!state.finished && state.name===s.Name && w.Zoom===100 && w.ScrollRow===state.row && w.ScrollColumn===state.col,
        "工作表、滚动位置或缩放已变化");
    if(m.op==="sheet") {
        need(typeof m.sheet==="string" && m.sheet.length>0 && m.sheet.length<=31,"表名无效");
        if(m.create) { s=book.Sheets.Add(); s.Name=m.sheet; } else s=book.Sheets.Item(m.sheet);
        s.Activate();
        need(book.ActiveSheet.Name===m.sheet,"无法切换到目标工作表");
        state.name=m.sheet; state.selected=true; w=Application.ActiveWindow;
        w.Zoom=100; w.ScrollColumn=1; w.ScrollRow=1;
        return view();
    }
    need(state.selected,"未选择工作表");
    if(m.op==="move") {
        need(Number.isInteger(m.row)&&Number.isInteger(m.col)&&m.row>=1&&m.row<=1048576&&m.col>=1&&m.col<=16384,"滚动目标超出范围");
        w.ScrollRow=m.row; w.ScrollColumn=m.col;
        return view();
    }
    if(m.op==="batch") {
        need(Array.isArray(m.ops)&&m.ops.length>0&&m.ops.length<=16&&state.total+m.ops.length<=state.expected,"任务数量异常");
        var done=m.ops.map(perform);
        state.total+=done.length;
        var reply=view();
        reply.done=done;
        reply.boxes=m.ops.map(function(op){
            var r=s.Range(op.a);
            if (op.a.indexOf(":")<0 && r.MergeCells) r=r.MergeArea;
            return [r.Left,r.Top,r.Width,r.Height];
        });
        return reply;
    }
    if(m.op==="finish" && state.total===state.expected) {
        state.finished=true;
        book.Save();
        return {saved:!!book.Saved,count:state.total};
    }
    throw Error("不支持的任务类型或任务未全部完成");
}
