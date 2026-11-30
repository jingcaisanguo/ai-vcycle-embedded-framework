# AI 接口调用：兼容 OpenAI 风格的 Chat Completions（含 Azure OpenAI、企业内部大模型网关）
Add-Type -AssemblyName System.Net.Http

function AiSettings($cfg){
    $a=$cfg.ai
    function Opt($name,$default){if($a -and $null -ne $a.$name -and "$($a.$name)" -ne ''){$a.$name}else{$default}}
    $s=[ordered]@{
        mode=[string](Opt 'mode' 'manual');url=[string](Opt 'url' '');model=[string](Opt 'model' '')
        api_key_env=[string](Opt 'api_key_env' '');auth_header=[string](Opt 'auth_header' 'Authorization');auth_prefix=[string](Opt 'auth_prefix' 'Bearer ')
        proxy=[string](Opt 'proxy' 'system');temperature=[double](Opt 'temperature' 0);json_mode=[bool](Opt 'json_mode' $false)
        timeout_sec=[int](Opt 'timeout_sec' 600);max_repair=[int](Opt 'max_repair' 2)
        split=[string](Opt 'split' 'auto');split_threshold_chars=[int](Opt 'split_threshold_chars' 80000)
    }
    if(@('manual','api') -cnotcontains $s.mode){throw 'config\project.json 的 ai.mode 只能是 manual（人工粘贴）或 api（自动调用）'}
    if(@('auto','always','never') -cnotcontains $s.split){throw 'ai.split 只能是 auto、always 或 never'}
    if($s.max_repair -lt 0 -or $s.max_repair -gt 5){throw 'ai.max_repair 应为 0–5'}
    $s
}
function AiKey($s){
    if(!$s.api_key_env){return ''}
    $k=[Environment]::GetEnvironmentVariable($s.api_key_env)
    if(!$k){throw "未设置环境变量 $($s.api_key_env)。请把 AI 接口密钥放在该环境变量中（不要写进配置文件）。"}
    $k
}
# 发送一次对话请求，返回 @{content;finish;model}；限流、服务端错误与超时自动重试 2 次
function InvokeChat($s,$messages){
    if(!$s.url){throw 'config\project.json 的 ai.url 未填写'}
    [Net.ServicePointManager]::SecurityProtocol=[Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $key=AiKey $s
    $body=[ordered]@{}
    if($s.model){$body.model=$s.model}
    $body.messages=@($messages);$body.temperature=$s.temperature
    if($s.json_mode){$body.response_format=@{type='json_object'}}
    $json=ConvertTo-Json -InputObject $body -Depth 8 -Compress
    for($attempt=1;;$attempt++){
        $h=New-Object System.Net.Http.HttpClientHandler
        $wps=$null
        if($s.proxy -eq 'none'){$h.UseProxy=$false}
        else{
            if($s.proxy -ne 'system'){$wps=New-Object System.Net.WebProxy($s.proxy);$wps.UseDefaultCredentials=$true;$h.Proxy=$wps;$h.UseProxy=$true}
            # 公司代理多要求 Windows 集成认证：使用当前登录身份
            try{$h.DefaultProxyCredentials=[Net.CredentialCache]::DefaultCredentials}catch{}
        }
        $c=New-Object System.Net.Http.HttpClient($h);$c.Timeout=[TimeSpan]::FromSeconds($s.timeout_sec)
        $retry=$null
        try{
            $req=New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::Post,$s.url)
            $req.Headers.ExpectContinue=$false
            $req.Content=New-Object System.Net.Http.StringContent($json,[Text.Encoding]::UTF8,'application/json')
            if($key){$null=$req.Headers.TryAddWithoutValidation($s.auth_header,$s.auth_prefix+$key)}
            try{$resp=$c.SendAsync($req).GetAwaiter().GetResult()}catch{$retry="网络错误或超时：$($_.Exception.Message)"}
            if(!$retry){
                $text=[Text.Encoding]::UTF8.GetString($resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult())
                $code=[int]$resp.StatusCode
                if($code -eq 429 -or $code -ge 500){$retry="接口返回 $code"}
                elseif($code -ge 400){throw "AI 接口返回 $code：$(if($text.Length -gt 500){$text.Substring(0,500)}else{$text})"}
                else{
                    $o=ConvertFrom-Json -InputObject $text
                    $ch=@($o.choices)[0]
                    if(!$ch){throw "AI 接口返回内容无法识别：$(if($text.Length -gt 300){$text.Substring(0,300)}else{$text})"}
                    $content=$ch.message.content
                    if($content -is [array]){$content=(@($content|ForEach-Object {$_.text}) -join '')}
                    return @{content=[string]$content;finish=[string]$ch.finish_reason;model=[string]$o.model}
                }
            }
        }finally{$c.Dispose()}
        if($attempt -gt 2){throw "调用 AI 接口失败（已重试 2 次）：$retry"}
        Write-Host "  AI 接口暂不可用（$retry），$(5*$attempt) 秒后重试…"
        Start-Sleep -Seconds (5*$attempt)
    }
}
# 从 AI 回复中取出 JSON：去掉代码围栏和前后说明文字
function ExtractJson($text){
    $t=([string]$text).Trim()
    if($t.StartsWith('```')){$t=($t -replace '^```[A-Za-z]*\s*','') -replace '\s*```$',''}
    $a=$t.IndexOf('{');$b=$t.LastIndexOf('}')
    if($a -lt 0 -or $b -le $a){throw '回复中没有 JSON 对象'}
    $t.Substring($a,$b-$a+1)
}
