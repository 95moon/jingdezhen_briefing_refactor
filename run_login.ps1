# =====================================================================
# 脚本 run_login.ps1 —— 空气质量平台登录的"密码保险柜管理员"
#   语言：PowerShell（微软的 Windows 系统管理脚本语言，不是 Python）
#   谁调用：briefing_launcher.py 的 run_air_login() 用 subprocess 启动：
#           powershell.exe -File run_login.ps1 -ForceLogin
#   干什么：它自己不做登录（登录是 login_portal.py 用 Playwright 干的），
#           只负责三件事：① 准备密码（读加密凭据 / 问用户，不回显）
#           ② 把密码放进环境变量，再调 login_portal.py 真正登录
#           ③ 登录完擦掉明文密码；必要时用 Windows DPAPI 加密保存
#   为什么不用 Python 干：加密(DPAPI)、密码不回显、内存清零是 Windows
#           原生能力，PowerShell 天生会做，Python 做起来别扭
#   返回值：末尾 exit $ExitCode，把 login_portal.py 的退出码向上透传，
#           最终由 run_air_login() 的 .returncode 拿到
# =====================================================================

param(                                                              # 定义本脚本可接收的命令行参数（类似 Python 的函数参数定义）
    [string]$Username = "",                                          # 登录账号（字符串，默认空）
    [switch]$ForceLogin,                                             # 开关参数：命令行出现 -ForceLogin 即为"开"（强制登录）
    [switch]$DiagnosticScreenshot,                                   # 开关：登录失败时额外保存诊断截图
    [ValidateSet("auto", "manual")]                                  # 限制下面参数只能取 auto 或 manual
    [string]$CaptchaMode = "auto",                                   # 验证码模式：auto=自动OCR，manual=人工输入
    [ValidateRange(0.0, 1.0)]                                        # 限制下面参数必须在 0~1 之间
    [double]$CaptchaConfidence = 0.90,                               # 小数：OCR置信度≥0.90 才敢自动提交验证码
    [switch]$ProbeCaptcha,                                           # 开关：只测验证码识别、不真正登录（调试用）
    [switch]$SaveCredentials,                                        # 开关：登录成功后加密保存密码
    [switch]$ForgetCredentials,                                      # 开关：删除本机已保存的账号密码
    [switch]$PauseOnExit                                             # 开关：结束前停在"按 Enter 关闭"（双击不闪退）
)

$ErrorActionPreference = "Stop"                                      # 出错即停：任何命令失败就终止脚本，不继续往下走
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)             # 创建"UTF-8 且不带 BOM"的编码对象（$false=不生成BOM）
$OutputEncoding = $Utf8NoBom                                         # 设输出编码为 UTF8，防止中文乱码
[Console]::OutputEncoding = $Utf8NoBom                               # 再设控制台窗口编码，进一步防乱码
$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path       # 取本脚本所在目录（即项目根目录）
$Python = [Environment]::GetEnvironmentVariable("JDZ_PYTHON", "Process")  # 读环境变量 JDZ_PYTHON（指定的 Python 路径）
if ([string]::IsNullOrWhiteSpace($Python) -or -not (Test-Path -LiteralPath $Python)) {   # 若路径为空或文件不存在
    $Python = Join-Path $ProjectRoot ".venv\Scripts\python.exe"      # 则退回用项目虚拟环境里的 Python
}
$PrivateDir = Join-Path $ProjectRoot "private"                       # 拼出 private 目录路径（放凭据/会话文件）
$CredentialFile = Join-Path $PrivateDir "login_credentials.json"     # 拼出加密凭据文件路径

if (-not (Test-Path -LiteralPath $Python)) {                         # 再确认 Python 是否真的存在
    throw "未找到可用 Python 运行环境。请完成首次安装，或从便携版启动入口运行。"   # 不存在则抛异常终止
}

$Arguments = @(                                                      # 开始组装传给 login_portal.py 的参数数组
    (Join-Path $ProjectRoot "login_portal.py"),                      # 参数1：login_portal.py 的完整路径（要运行的脚本）
    "--captcha-mode", $CaptchaMode,                                  # 验证码模式参数
    "--captcha-confidence",                                          # 验证码置信度参数名
    $CaptchaConfidence.ToString([Globalization.CultureInfo]::InvariantCulture)   # 0.90 转成用点号的字符串
)

if ($ProbeCaptcha) {                                                 # 若只测验证码、不登录
    $Arguments += "--probe-captcha"                                  # 追加 --probe-captcha 参数
    & $Python -X utf8 @Arguments                                     # & = 调用操作符；执行 python 跑脚本
    $ExitCode = $LASTEXITCODE                                        # $LASTEXITCODE = 上一个外部程序的退出码
    if ($PauseOnExit) {                                              # 若要求结束前暂停
        Read-Host "运行结束，按 Enter 关闭窗口"                       # 停住等用户回车
    }
    exit $ExitCode                                                   # 以该退出码结束脚本
}

if ($ForgetCredentials) {                                            # 若要求"忘记凭据"（删除已保存密码）
    Remove-Item -LiteralPath $CredentialFile -Force -ErrorAction SilentlyContinue   # 删凭据文件（不存在也不报错）
    Write-Host "已删除本机保存的登录账号和密码。"                      # 提示已删除
    if (-not $ForceLogin) {                                          # 若只是删凭据、没要求立即登录
        if ($PauseOnExit) {                                          # 若要求暂停
            Read-Host "运行结束，按 Enter 关闭窗口"                   # 停住等回车
        }
        exit 0                                                       # 删完即结束，返回 0
    }
}

$UsingSavedCredentials = $false                                      # 是否在用"加密保存的旧凭据"，初始 false
$ShouldSaveCredentials = [bool]$SaveCredentials                      # 是否要保存密码，先用命令行开关值初始化
$SecurePassword = $null                                              # 密码（安全字符串）先置空

if (([string]::IsNullOrWhiteSpace($Username)) -and (Test-Path -LiteralPath $CredentialFile)) {   # 用户名空 且 凭据文件存在
    try {                                                            # 尝试读文件+解密，出错走 catch
        $Saved = Get-Content -Raw -Encoding UTF8 -LiteralPath $CredentialFile | ConvertFrom-Json   # 读文件并解析 JSON（对应 Python json.load）
        if (([string]::IsNullOrWhiteSpace([string]$Saved.username)) -or                       # 若用户名空
            ([string]::IsNullOrWhiteSpace([string]$Saved.encrypted_password))) {              # 或加密密码空
            throw "凭据文件内容不完整。"                              # 抛异常（文件损坏）
        }
        $Username = [string]$Saved.username                          # 取出用户名
        $SecurePassword = ConvertTo-SecureString ([string]$Saved.encrypted_password)          # DPAPI 解密还原成安全字符串
        $UsingSavedCredentials = $true                                # 标记：正在用保存的旧凭据
        Write-Host "已读取本机加密保存的账号：$Username"              # 提示已读取
    }
    catch {                                                          # 读/解密失败时
        Write-Warning "无法读取已保存的登录信息，将重新询问账号和密码。"  # 警告
        $Username = ""                                               # 清空用户名，转走手动输入
        $SecurePassword = $null                                      # 清空密码
    }
}

if ([string]::IsNullOrWhiteSpace($Username)) {                       # 若用户名仍为空
    $Username = Read-Host "请输入登录账号"                            # 交互式询问账号
}

if ($null -eq $SecurePassword) {                                     # 若密码仍为空
    $SecurePassword = Read-Host "请输入登录密码（输入时不会显示）" -AsSecureString   # 问密码，-AsSecureString=输入不回显
    if (-not $SaveCredentials) {                                     # 若命令行没明确要求保存
        $Answer = Read-Host "是否在本机加密保存账号和密码，供以后自动登录？(Y/n)"   # 询问是否保存
        $NormalizedAnswer = $Answer.Trim().ToLowerInvariant()        # 去空格+转小写，便于统一判断
        $ShouldSaveCredentials = (                                   # 是否保存：空(回车)或 y/yes/是 任一 → 保存
            [string]::IsNullOrWhiteSpace($Answer) -or                #   -or = 或
            (@("y", "yes", "是") -contains $NormalizedAnswer)        #   -contains = 数组是否包含
        )
    }
}

$PasswordPtr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecurePassword)    # 安全字符串转内存指针（安全读明文的标准手法）
$OriginalUsername = [Environment]::GetEnvironmentVariable("JDZ_PORTAL_USERNAME", "Process")  # 备份原环境变量(用户名)
$OriginalPassword = [Environment]::GetEnvironmentVariable("JDZ_PORTAL_PASSWORD", "Process")  # 备份原环境变量(密码)
$HadOriginalUsername = $null -ne $OriginalUsername                   # 原本是否有用户名环境变量(true/false)
$HadOriginalPassword = $null -ne $OriginalPassword                   # 原本是否有密码环境变量(true/false)

$ExitCode = 1                                                        # 预置退出码为 1（失败），成功后会被覆盖为 0
try {                                                                # 包裹真正的登录调用
    $PlainPassword = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($PasswordPtr)   # 从指针读出明文密码（唯一一次明文化）
    $env:JDZ_PORTAL_USERNAME = $Username                             # 把账号写入环境变量，供 login_portal.py 读
    $env:JDZ_PORTAL_PASSWORD = $PlainPassword                        # 把明文密码写入环境变量（比命令行参数隐蔽）

    if ($ForceLogin -or ($ShouldSaveCredentials -and -not $UsingSavedCredentials)) {   # 强制登录，或"首次保存凭据"
        $Arguments += "--force-login"                                # 追加 --force-login（首次保存必须真登录一次验证密码）
    }
    if ($DiagnosticScreenshot) {                                     # 若要求诊断截图
        $Arguments += "--diagnostic-screenshot"                      # 追加诊断截图参数
    }

    & $Python -X utf8 @Arguments                                     # 真正执行登录：调 python 跑 login_portal.py
    $ExitCode = $LASTEXITCODE                                        # 取 python 退出码（0=成功，非0=失败）

    if ($ExitCode -eq 0 -and $ShouldSaveCredentials -and -not $UsingSavedCredentials) {   # 登录成功 且 要保存 且 非旧凭据
        New-Item -ItemType Directory -Path $PrivateDir -Force | Out-Null               # 确保 private 目录存在
        $CredentialRecord = [ordered]@{                              # 构造要保存的凭据对象（字段顺序固定）
            username = $Username                                     #   用户名（明文）
            encrypted_password = ConvertFrom-SecureString $SecurePassword   #   密码用 DPAPI 加密（仅本机本用户可解）
            protection = "Windows DPAPI - current user"              #   标明加密方式
        }
        $CredentialRecord | ConvertTo-Json | Set-Content -Encoding UTF8 -LiteralPath $CredentialFile   # 转 JSON 并写入凭据文件
        Write-Host "账号和密码已在本机加密保存；以后无需再次输入。"   # 提示保存成功
    }
}
finally {                                                            # 无论成功失败都执行，专门清理密码
    if ($HadOriginalUsername) {                                      # 若原本有用户名环境变量
        $env:JDZ_PORTAL_USERNAME = $OriginalUsername                 #   还原为原值
    }
    else {                                                           # 原本没有
        Remove-Item Env:JDZ_PORTAL_USERNAME -ErrorAction SilentlyContinue   #   删掉它
    }
    if ($HadOriginalPassword) {                                      # 若原本有密码环境变量
        $env:JDZ_PORTAL_PASSWORD = $OriginalPassword                 #   还原为原值
    }
    else {                                                           # 原本没有
        Remove-Item Env:JDZ_PORTAL_PASSWORD -ErrorAction SilentlyContinue   #   删掉它
    }
    $PlainPassword = $null                                           # 清空明文密码变量
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($PasswordPtr)    # 把存过密码的内存覆盖为 0，防止被扫描读出
}

if ($PauseOnExit) {                                                  # 若要求结束前暂停
    Read-Host "运行结束，按 Enter 关闭窗口"                          # 停住等回车（双击运行不闪退）
}
exit $ExitCode                                                       # 返回退出码给调用者 run_air_login()
