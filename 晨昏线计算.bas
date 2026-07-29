<<<<<<< HEAD
Attribute VB_Name = "模块1"
' 模块代码
Option Explicit

''''''''''''''''''系数录入
Public Const PI As Double = 3.14159265358979        '定义pi常量
Public Const MAX_TIMES As Long = 1440 * 2#     '* 6    '定义最大计算次数，常量
Public Const TIME_STEP As Double = 1# / 2#    '/ 6#    '定义间隔时间，单位：Min，常量


'   ====== VBA中缺失的公共函数定义 ======

' VBA 缺失的 Atan2 函数实现（atan2(y, x)）
Private Function Atan2(y As Double, x As Double) As Double
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 And y >= 0 Then
        Atan2 = Atn(y / x) + Application.PI
    ElseIf x < 0 And y < 0 Then
        Atan2 = Atn(y / x) - Application.PI
    ElseIf x = 0 And y > 0 Then
        Atan2 = Application.PI / 2
    ElseIf x = 0 And y < 0 Then
        Atan2 = -Application.PI / 2
    Else
        Atan2 = 0  ' x=0,y=0 未定义
    End If
End Function

' VBA 缺失的 Acos 函数（确保输入在 [-1,1] 避免溢出）
Private Function Acos(x As Double) As Double
    If x > 1 Then x = 1
    If x < -1 Then x = -1
    Acos = Atn(-x / Sqr(-x * x + 1)) + 2 * Atn(1)
End Function
'   ====== 公共函数定义结束 ======

'===========时区信息函数==========
' 获取本地时区偏移（UTC+小时数）
Function GetLocalTimezoneOffset() As Double
    Dim tzi As TIME_ZONE_INFORMATION
    Dim result As Long
    
    result = GetTimeZoneInformation(tzi)        '提取时区信息，result=0，标准时间；=2，夏时制
    
    ' 计算总偏移量（分钟转小时）
    Dim totalBias As Long
    totalBias = tzi.Bias
    If result = 2 Then  ' 夏令时生效
        totalBias = totalBias + tzi.DaylightBias
    Else                ' 标准时间
        totalBias = totalBias + tzi.StandardBias
    End If
    
    GetLocalTimezoneOffset = -totalBias / 60  ' 转换为小时（东区为正）
End Function
'===================================

'  ====== 公用函数 ======
'   将角度转换为弧度
'       输入：Deg——待转换角度
'       输出：对应的弧度
Function Deg2Rad(Deg As Double) As Double
    Deg2Rad = Deg * PI / 180#
End Function

'   将弧度转换为角度
'       输入：Rad——待转换弧度
'       输出：对应的角度
Function Rad2Deg(Rad As Double) As Double
    Rad2Deg = Rad * 180# / PI
End Function


'   ==========根据给定日期，求儒略日==========
'   输入：nowValue As Date，日期和时间
'   输出：给定日期和时间的儒略日

Function CalcJulianDay(nowValue As Date) As Double
    Dim Yr As Integer, Mon As Integer, Dy As Double
'    Dim Hr As Integer, Min As Integer, Sec As Double    '秒定义成Double是为了获取毫秒数据
    Dim A As Double, B As Double
'    1、提取年、月、日，将时分秒并入日中
    Yr = year(nowValue)
    Mon = month(nowValue)
    Dy = day(nowValue) + nowValue - Int(nowValue)       '提取本月天数和当前时间

'    Dy = Dy + nowValue - Int(nowValue)    '将当前时间并入天中
    
'    Hr = Hour(nowValue)
'    Min = Minute(nowValue)
'    Sec = Second(nowValue)
'    Dy = Dy + Hr / 24# + Min / 1440# + Sec / 86400#
    
'   2、调整日期
    If Mon <= 2 Then
        Yr = Yr - 1
        Mon = Mon + 12
    End If
    
'   3、计算儒略日，参考《天文算法》第七章的式7.1
    A = Int(Yr / 100)
    B = 2 - A + Int(A / 4)
    CalcJulianDay = Int(365.25 * (Yr + 4716)) + Int(30.6001 * (Mon + 1)) + Dy + B - 1524.5
    
'    Dim bCnt As Integer
'    bCnt = -2
'   判断是否是启用格里历以后的日期
'   1582年，罗马教皇将1582年10月4日指定为1582年10月15日，从此废止了凯撒大帝制定的儒略历，改用格里历
'    If Yr > 1582 Then       '这里只做简单判断，因此1582年10月15日到12月31日的计算是不准的，本函数未处理，忽略
'       bCnt = Yr / 400 - Yr / 100
'    End If
'    a = 365.25 * Yr
'    b = 30.6001 * (Mon + 1)
'    CalcJulianDay = Int(a) + Int(b) + bCnt + 1720996.5 + Dy + Hr / 24# + Min / 1440# + Sec / 86400#
End Function
'  ==============函数结束=================

'====== 计算太阳位置 ======
Function getSun(ByVal jdMll As Double, ByRef RA As Double, ByRef Dec As Double) As Double
    ' 基于 VSOP87 截断版，计算太阳 J2000 平赤道坐标（弧度）
    ' 输入：jdMll = 儒略千年数
    ' 输出：RA, Dec, 单位：弧度；
    ' 返回值：r，为天文单位 AU
    ' 原作者：Greg Miller (gmiller@gregmiller.net) 2024，公共领域
    ' VBA 转换版本
    
'    Dim jdMll As Double
'    jdMll = (jd - 2451545#) / 365250#  ' 儒略世纪数（相对于 J2000）
    
    Dim y As Double, x As Double, z As Double
    
    ' 计算 y 分量（VSOP87 截断级数）
    y = 0.00010466965 * Cos(0.09641690558 + 18849.2275499742 * jdMll)
    y = y + 0.008352929314 * Cos(0.13952878991 + 12566.1516999828 * jdMll) - 0.02442699036
    y = y + 0.9998921103 * Cos(0.18265890456 + 6283.0758499914 * jdMll)
    y = y + (0.00093046324 + 0.00051506609 * Cos(4.43180499286 + 12566.1516999828 * jdMll)) * jdMll
    
    ' 计算 x 分量（VSOP87 截断级数）
    x = 0.00561144206 + 0.00010466628 * Cos(1.66722645223 + 18849.2275499742 * jdMll)
    x = x + 0.008352573 * Cos(1.7103453945 + 12566.1516999828 * jdMll)
    x = x + 0.99982928844 * Cos(1.75348568475 + 6283.0758499914 * jdMll)
    x = x + (0.00123403056 + 0.00051500156 * Cos(6.00266267204 + 12566.1516999828 * jdMll)) * jdMll
    
    ' 计算 z 分量（VSOP87 截断级数）
    z = 0.00227822442 * Cos(3.41372504278 + 6283.0758499914 * jdMll) * jdMll
    
    ' 旋转到 J2000 平赤道坐标系
    Dim tx As Double, ty As Double, tz As Double
    tx = -(x + y * 0.00000044036 + z * -0.000000190919)
    ty = -(x * -0.000000479966 + y * 0.917482137087 + z * -0.397776982902)
    tz = -(y * 0.397776982902 + z * 0.917482137087)
    
    ' 极坐标转换：计算 r, 赤经 RA, 赤纬 Dec
    Dim r As Double     ', RA As Double, Dec As Double
    r = Sqr(tx * tx + ty * ty + tz * tz)
    
'    RA = WorksheetFunction.Atan2(ty, tx)   ’内置的函数Atan2（）有错误，不可用。改用下面自主定义的函数。2026.3.26
    RA = Atan2(ty, tx)                      '已验证正确
'    Dec = WorksheetFunction.Acos(tz / r)
    Dec = Acos(tz / r)                      '改用自定义的Acos，已验证正确
    
    ' 修正赤经范围到 [0, 2π)
    If RA < 0 Then RA = RA + 2 * PI
    ' 修正赤纬范围到 [-π/2, π/2]
    Dec = 0.5 * PI - Dec
    
    getSun = r
End Function

'====== 函数结束 ======

'==============计算格林威治平恒星时 IAU2000===============
'   参考来源：https://celestialprogramming.com/snippets/greenwichMeanSiderealTime.html
'   原算法用到两个时间——世界时1（UT1)和地球时（TT)，常规民用时间是UTC，它与TAI通过闰秒严格保持一致，
'   而两者之间的差值（DUT1）不确定，只能通过天文观测实测与发布，使用不方便，鉴于晨昏线绘制要求不高，算法做如下调整：
'       1、 因为，UT1=UTC+DUT1，而abs（DUT1）<0.97s，对于晨昏线影响很小，
'           所以，令UT1=UTC
'       2、 因为，TT=TAI+32.184s，TAI=UTC，
'           所以，令TT=UT1+32.184s=UTC+32.184s

'   ====== 辅助函数计算地球自转角ERA（Earth Rotation Angle）======
'   输入：jdUT1 - UT1对应的儒略日   （算法调整后用jdUTC替代）
'   输出：地球自转角ERA（弧度）
'   参考：《Explanatory Supplement》eq 6.59

Function CalcEAR(ByVal jdUT1 As Double) As Double
'    Const JD_J2000 As Double = 2451545#        ’已在公共常数里定义过，这里删除
    Const TwoPI As Double = 2 * PI
    
    ' 从 J2000.0 起的天数
    Dim t As Double
    t = jdUT1 - JD2000
    
    ' 获取 JD 的小数部分
    Dim frac As Double
    frac = jdUT1 - Int(jdUT1)
    
    ' 地球自转角公式（弧度）
    Dim era As Double
    era = TwoPI * (0.779057273264 + 2.73781191135448E-03 * t + frac)
    
    ' 归一化到 [0, 2π)
    era = era - TwoPI * Int(era / TwoPI)
    If era < 0 Then era = era + TwoPI
    
    CalcEAR = era
End Function

'   ====== 格林尼治平恒星时 GMST（Greenwich Mean Sidereal Time）计算函数 ======
' 输入：jdUT1 - UT1 儒略日  （算法调整后，原输入的jdUT1和jdTT,合并为jdUTC输入）
' 输出：GMST（弧度）
' 参考：USNO Circular 179, Eq 2.12

Function GetGMST(ByVal jdUT1 As Double) As Double
'    Const JD_J2000 As Double = 2451545#
    Const TwoPI As Double = 2 * PI
    Const ARCSEC2RAD As Double = 4.84813681109536E-06       '定义角秒转弧度常量：π / (180 * 3600)
    
    ' 0. 计算TT对应的儒略日
    Dim jdTT As Double
    jdTT = jdUT1 + 32.184 / 86400
    
    ' 1. 计算儒略世纪数 t（基于 TT）
    Dim t As Double
    t = (jdTT - JD2000) / 36525#
    
    ' 2. 地球自转角
    Dim era As Double
    era = CalcEAR(jdUT1)
    
    ' 3. EO（Equation of the Origins）修正项（单位：角秒）
    Dim eo_arcsec As Double
'    eo_arcsec = 0.014506 + 4612.15739966 * t + 1.39667721 * t * t - 0.00009344 * t * t * t + 0.00001882 * t * t * t * t
    eo_arcsec = 0.014506 + (4612.15739966 + (1.39667721 - (0.00009344 + 0.00001882 * t) * t) * t) * t   'vba是单精度浮点，此方法可提高精度
    
    ' 4. EO 转换为弧度
    Dim eo_rad As Double
    eo_rad = eo_arcsec * ARCSEC2RAD
    
    ' 5. GMST = ERA + EO
    Dim gmst As Double
    gmst = era + eo_rad
    
    ' 6. 归一化到 [0, 2π)
    gmst = gmst - TwoPI * Int(gmst / TwoPI)
    If gmst < 0 Then gmst = gmst + TwoPI
    
    Dim tmp As Date
    tmp = Rad2Deg(gmst)
    
    GetGMST = gmst
End Function

'==============函数结束===============

'   ====== 对于给定的经度θ和太阳赤经、赤纬，计算当前时刻对应的晨昏线纬度 ======
'输入：
    '经度(θ),单位：°
    '太阳赤经(α)，单位：rad
    '太阳赤纬(δ)，单位：rad
    '格林尼治恒星时(GST)，单位：rad
'输出：随本地时间变化的晨昏线纬度（°）

Function TerminatorLat(θ As Double, α As Double, δ As Double, Gst As Double) As Double
    Dim h As Double         '太阳时角（太阳时角=地方恒星时-太阳赤经，其中，地方恒星时=格林尼治恒星时+经度<东经为正>）
    
'    Const Omega As Double = 360# / 86164.09 * 3600   '定义地球自传角速度常数（≈15.0410687329257°/h），单位：°/h
    h = Gst + Deg2Rad(θ) - α   '计算太阳时角(rad)。
'   定义晨昏线阈值
'       民用暮光太阳高度角h0=-0.833°，即该时太阳中心视升降的几何地平纬度。h0=34′（平均大气折射角）+16′（太阳视半径）=50′≈0.833°
'       航海暮光太阳高度角h0=-6°
'       天文暮光太阳高度角h0=-12°

'    Dim h0 As Double: h0 = Deg2Rad(-6)     '定义航海暮光阈值，海平面可看见最亮的恒星
'    Dim h0 As Double: h0 = Deg2Rad(-12)    '定义天文暮光阈值，可进行天文观测
    Dim h0 As Double: h0 = Deg2Rad(-0.833)   '定义民用暮光阈值，户外活动不需要人工照明。数据来源：《天文算法》第14章
    
'   ======求解晨昏线方程(牛顿迭代法)======
    Dim φ As Double, φ_prev As Double
    Dim f As Double, df As Double
    Dim TOLERANCE As Double: TOLERANCE = 0.00000001 '定义门限
    Dim maxIter As Integer: maxIter = 20            '定义最大循环次数
    Dim iter As Integer
    
'   初始猜测值
    φ = Atan2(-Cos(h), Tan(δ))
'   叠代求解
    For iter = 1 To maxIter
        f = Sin(h0) - Sin(δ) * Sin(φ) - Cos(δ) * Cos(φ) * Cos(h)
        df = -Sin(δ) * Cos(φ) + Cos(δ) * Sin(φ) * Cos(h)
        φ_prev = φ
        φ = φ - f / df
        If Abs(φ - φ_prev) < TOLERANCE Then Exit For
    Next iter
    
    TerminatorLat = Rad2Deg(φ)         '返回晨昏线纬度（°）
'  ====== 解算结束 ======
    
End Function


'   ====== 生成晨昏线点集 ======
'   输入: Interval，给定的经度间隔
'   输出：TerLine（0,360）晨昏线经纬度点集(通过公共区域传递参数）

Sub GenerateTerminatorPoints(ByVal Interval As Integer)
    Dim CelLong As Double, CelLat As Double     '定义黄经，黄纬
    Dim RA As Double, Dec As Double             '定义赤经、赤纬变量
    Dim jMll As Double, jCnt As Double         '定义儒略千年数和儒略世纪数变量
    Dim GrnJd As Double     '定义格林尼治儒略日
    Dim tmp As Double       '定义测试变量

'   1、计算格林尼治时间儒略日及儒略千年数、世纪数
    GrnJd = CalcJulianDay(Now - GetLocalTimezoneOffset / 24#)   '计算当前日期的格林尼治儒略日，最后一项是时区修正项
    jMll = (GrnJd - JD2000) / 365250#   '计算相对于JD2000儒略千年数
    tmp = getSun(jMll, RA, Dec)
    
'   2、计算平恒星时GMST
    Dim Gst As Double       '定义格林尼治恒星时变量（这里取视恒星时）
    Gst = GetGMST(GrnJd)    '计算当前日期的和时间的格林威治恒星时（rad），因精度要求不高，这里用平恒星时替代真恒星时

'   3、计算晨昏线
    Dim i As Integer        '定义循环计数器
    Dim ha As Double        '定义太阳时角
    
    For i = LBound(TerLine) To 360 / Interval
        TerLine(i).TrmLong = -180 + i * Interval                                '填充晨昏线经度(°）
        '==============晨昏线常规算法=================
        '参考：https://celestialprogramming.com/snippets/terminator.html
        '注意：网页公式中的λ是指地方恒星时=TrmLong+GST，这样，指定经度的时角ha=GST+TrmLong-RA
'        ha = Deg2Rad(TerLine(i).TrmLong) + Gst - RA
'        TerLine(i).TrmLat = Rad2Deg(Atan2(-Cos(ha), Tan(Dec)))     '常规算法正确，仅验证。仍使用下面的高精度函数
        '===========================================
        TerLine(i).TrmLat = TerminatorLat(TerLine(i).TrmLong, RA, Dec, Gst)     '计算并填充晨昏线纬度(°）
    Next i
End Sub
=======
Attribute VB_Name = "模块1"
' 模块代码
Option Explicit

''''''''''''''''''系数录入
Public Const PI As Double = 3.14159265358979        '定义pi常量
Public Const MAX_TIMES As Long = 1440 * 2#     '* 6    '定义最大计算次数，常量
Public Const TIME_STEP As Double = 1# / 2#    '/ 6#    '定义间隔时间，单位：Min，常量


'   ====== VBA中缺失的公共函数定义 ======

' VBA 缺失的 Atan2 函数实现（atan2(y, x)）
Private Function Atan2(y As Double, x As Double) As Double
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 And y >= 0 Then
        Atan2 = Atn(y / x) + Application.PI
    ElseIf x < 0 And y < 0 Then
        Atan2 = Atn(y / x) - Application.PI
    ElseIf x = 0 And y > 0 Then
        Atan2 = Application.PI / 2
    ElseIf x = 0 And y < 0 Then
        Atan2 = -Application.PI / 2
    Else
        Atan2 = 0  ' x=0,y=0 未定义
    End If
End Function

' VBA 缺失的 Acos 函数（确保输入在 [-1,1] 避免溢出）
Private Function Acos(x As Double) As Double
    If x > 1 Then x = 1
    If x < -1 Then x = -1
    Acos = Atn(-x / Sqr(-x * x + 1)) + 2 * Atn(1)
End Function
'   ====== 公共函数定义结束 ======

'===========时区信息函数==========
' 获取本地时区偏移（UTC+小时数）
Function GetLocalTimezoneOffset() As Double
    Dim tzi As TIME_ZONE_INFORMATION
    Dim result As Long
    
    result = GetTimeZoneInformation(tzi)        '提取时区信息，result=0，标准时间；=2，夏时制
    
    ' 计算总偏移量（分钟转小时）
    Dim totalBias As Long
    totalBias = tzi.Bias
    If result = 2 Then  ' 夏令时生效
        totalBias = totalBias + tzi.DaylightBias
    Else                ' 标准时间
        totalBias = totalBias + tzi.StandardBias
    End If
    
    GetLocalTimezoneOffset = -totalBias / 60  ' 转换为小时（东区为正）
End Function
'===================================

'  ====== 公用函数 ======
'   将角度转换为弧度
'       输入：Deg——待转换角度
'       输出：对应的弧度
Function Deg2Rad(Deg As Double) As Double
    Deg2Rad = Deg * PI / 180#
End Function

'   将弧度转换为角度
'       输入：Rad——待转换弧度
'       输出：对应的角度
Function Rad2Deg(Rad As Double) As Double
    Rad2Deg = Rad * 180# / PI
End Function


'   ==========根据给定日期，求儒略日==========
'   输入：nowValue As Date，日期和时间
'   输出：给定日期和时间的儒略日

Function CalcJulianDay(nowValue As Date) As Double
    Dim Yr As Integer, Mon As Integer, Dy As Double
'    Dim Hr As Integer, Min As Integer, Sec As Double    '秒定义成Double是为了获取毫秒数据
    Dim A As Double, B As Double
'    1、提取年、月、日，将时分秒并入日中
    Yr = year(nowValue)
    Mon = month(nowValue)
    Dy = day(nowValue) + nowValue - Int(nowValue)       '提取本月天数和当前时间

'    Dy = Dy + nowValue - Int(nowValue)    '将当前时间并入天中
    
'    Hr = Hour(nowValue)
'    Min = Minute(nowValue)
'    Sec = Second(nowValue)
'    Dy = Dy + Hr / 24# + Min / 1440# + Sec / 86400#
    
'   2、调整日期
    If Mon <= 2 Then
        Yr = Yr - 1
        Mon = Mon + 12
    End If
    
'   3、计算儒略日，参考《天文算法》第七章的式7.1
    A = Int(Yr / 100)
    B = 2 - A + Int(A / 4)
    CalcJulianDay = Int(365.25 * (Yr + 4716)) + Int(30.6001 * (Mon + 1)) + Dy + B - 1524.5
    
'    Dim bCnt As Integer
'    bCnt = -2
'   判断是否是启用格里历以后的日期
'   1582年，罗马教皇将1582年10月4日指定为1582年10月15日，从此废止了凯撒大帝制定的儒略历，改用格里历
'    If Yr > 1582 Then       '这里只做简单判断，因此1582年10月15日到12月31日的计算是不准的，本函数未处理，忽略
'       bCnt = Yr / 400 - Yr / 100
'    End If
'    a = 365.25 * Yr
'    b = 30.6001 * (Mon + 1)
'    CalcJulianDay = Int(a) + Int(b) + bCnt + 1720996.5 + Dy + Hr / 24# + Min / 1440# + Sec / 86400#
End Function
'  ==============函数结束=================

'====== 计算太阳位置 ======
Function getSun(ByVal jdMll As Double, ByRef RA As Double, ByRef Dec As Double) As Double
    ' 基于 VSOP87 截断版，计算太阳 J2000 平赤道坐标（弧度）
    ' 输入：jdMll = 儒略千年数
    ' 输出：RA, Dec, 单位：弧度；
    ' 返回值：r，为天文单位 AU
    ' 原作者：Greg Miller (gmiller@gregmiller.net) 2024，公共领域
    ' VBA 转换版本
    
'    Dim jdMll As Double
'    jdMll = (jd - 2451545#) / 365250#  ' 儒略世纪数（相对于 J2000）
    
    Dim y As Double, x As Double, z As Double
    
    ' 计算 y 分量（VSOP87 截断级数）
    y = 0.00010466965 * Cos(0.09641690558 + 18849.2275499742 * jdMll)
    y = y + 0.008352929314 * Cos(0.13952878991 + 12566.1516999828 * jdMll) - 0.02442699036
    y = y + 0.9998921103 * Cos(0.18265890456 + 6283.0758499914 * jdMll)
    y = y + (0.00093046324 + 0.00051506609 * Cos(4.43180499286 + 12566.1516999828 * jdMll)) * jdMll
    
    ' 计算 x 分量（VSOP87 截断级数）
    x = 0.00561144206 + 0.00010466628 * Cos(1.66722645223 + 18849.2275499742 * jdMll)
    x = x + 0.008352573 * Cos(1.7103453945 + 12566.1516999828 * jdMll)
    x = x + 0.99982928844 * Cos(1.75348568475 + 6283.0758499914 * jdMll)
    x = x + (0.00123403056 + 0.00051500156 * Cos(6.00266267204 + 12566.1516999828 * jdMll)) * jdMll
    
    ' 计算 z 分量（VSOP87 截断级数）
    z = 0.00227822442 * Cos(3.41372504278 + 6283.0758499914 * jdMll) * jdMll
    
    ' 旋转到 J2000 平赤道坐标系
    Dim tx As Double, ty As Double, tz As Double
    tx = -(x + y * 0.00000044036 + z * -0.000000190919)
    ty = -(x * -0.000000479966 + y * 0.917482137087 + z * -0.397776982902)
    tz = -(y * 0.397776982902 + z * 0.917482137087)
    
    ' 极坐标转换：计算 r, 赤经 RA, 赤纬 Dec
    Dim r As Double     ', RA As Double, Dec As Double
    r = Sqr(tx * tx + ty * ty + tz * tz)
    
'    RA = WorksheetFunction.Atan2(ty, tx)   ’内置的函数Atan2（）有错误，不可用。改用下面自主定义的函数。2026.3.26
    RA = Atan2(ty, tx)                      '已验证正确
'    Dec = WorksheetFunction.Acos(tz / r)
    Dec = Acos(tz / r)                      '改用自定义的Acos，已验证正确
    
    ' 修正赤经范围到 [0, 2π)
    If RA < 0 Then RA = RA + 2 * PI
    ' 修正赤纬范围到 [-π/2, π/2]
    Dec = 0.5 * PI - Dec
    
    getSun = r
End Function

'====== 函数结束 ======

'==============计算格林威治平恒星时 IAU2000===============
'   参考来源：https://celestialprogramming.com/snippets/greenwichMeanSiderealTime.html
'   原算法用到两个时间——世界时1（UT1)和地球时（TT)，常规民用时间是UTC，它与TAI通过闰秒严格保持一致，
'   而两者之间的差值（DUT1）不确定，只能通过天文观测实测与发布，使用不方便，鉴于晨昏线绘制要求不高，算法做如下调整：
'       1、 因为，UT1=UTC+DUT1，而abs（DUT1）<0.97s，对于晨昏线影响很小，
'           所以，令UT1=UTC
'       2、 因为，TT=TAI+32.184s，TAI=UTC，
'           所以，令TT=UT1+32.184s=UTC+32.184s

'   ====== 辅助函数计算地球自转角ERA（Earth Rotation Angle）======
'   输入：jdUT1 - UT1对应的儒略日   （算法调整后用jdUTC替代）
'   输出：地球自转角ERA（弧度）
'   参考：《Explanatory Supplement》eq 6.59

Function CalcEAR(ByVal jdUT1 As Double) As Double
'    Const JD_J2000 As Double = 2451545#        ’已在公共常数里定义过，这里删除
    Const TwoPI As Double = 2 * PI
    
    ' 从 J2000.0 起的天数
    Dim t As Double
    t = jdUT1 - JD2000
    
    ' 获取 JD 的小数部分
    Dim frac As Double
    frac = jdUT1 - Int(jdUT1)
    
    ' 地球自转角公式（弧度）
    Dim era As Double
    era = TwoPI * (0.779057273264 + 2.73781191135448E-03 * t + frac)
    
    ' 归一化到 [0, 2π)
    era = era - TwoPI * Int(era / TwoPI)
    If era < 0 Then era = era + TwoPI
    
    CalcEAR = era
End Function

'   ====== 格林尼治平恒星时 GMST（Greenwich Mean Sidereal Time）计算函数 ======
' 输入：jdUT1 - UT1 儒略日  （算法调整后，原输入的jdUT1和jdTT,合并为jdUTC输入）
' 输出：GMST（弧度）
' 参考：USNO Circular 179, Eq 2.12

Function GetGMST(ByVal jdUT1 As Double) As Double
'    Const JD_J2000 As Double = 2451545#
    Const TwoPI As Double = 2 * PI
    Const ARCSEC2RAD As Double = 4.84813681109536E-06       '定义角秒转弧度常量：π / (180 * 3600)
    
    ' 0. 计算TT对应的儒略日
    Dim jdTT As Double
    jdTT = jdUT1 + 32.184 / 86400
    
    ' 1. 计算儒略世纪数 t（基于 TT）
    Dim t As Double
    t = (jdTT - JD2000) / 36525#
    
    ' 2. 地球自转角
    Dim era As Double
    era = CalcEAR(jdUT1)
    
    ' 3. EO（Equation of the Origins）修正项（单位：角秒）
    Dim eo_arcsec As Double
'    eo_arcsec = 0.014506 + 4612.15739966 * t + 1.39667721 * t * t - 0.00009344 * t * t * t + 0.00001882 * t * t * t * t
    eo_arcsec = 0.014506 + (4612.15739966 + (1.39667721 - (0.00009344 + 0.00001882 * t) * t) * t) * t   'vba是单精度浮点，此方法可提高精度
    
    ' 4. EO 转换为弧度
    Dim eo_rad As Double
    eo_rad = eo_arcsec * ARCSEC2RAD
    
    ' 5. GMST = ERA + EO
    Dim gmst As Double
    gmst = era + eo_rad
    
    ' 6. 归一化到 [0, 2π)
    gmst = gmst - TwoPI * Int(gmst / TwoPI)
    If gmst < 0 Then gmst = gmst + TwoPI
    
    Dim tmp As Date
    tmp = Rad2Deg(gmst)
    
    GetGMST = gmst
End Function

'==============函数结束===============

'   ====== 对于给定的经度θ和太阳赤经、赤纬，计算当前时刻对应的晨昏线纬度 ======
'输入：
    '经度(θ),单位：°
    '太阳赤经(α)，单位：rad
    '太阳赤纬(δ)，单位：rad
    '格林尼治恒星时(GST)，单位：rad
'输出：随本地时间变化的晨昏线纬度（°）

Function TerminatorLat(θ As Double, α As Double, δ As Double, Gst As Double) As Double
    Dim h As Double         '太阳时角（太阳时角=地方恒星时-太阳赤经，其中，地方恒星时=格林尼治恒星时+经度<东经为正>）
    
'    Const Omega As Double = 360# / 86164.09 * 3600   '定义地球自传角速度常数（≈15.0410687329257°/h），单位：°/h
    h = Gst + Deg2Rad(θ) - α   '计算太阳时角(rad)。
'   定义晨昏线阈值
'       民用暮光太阳高度角h0=-0.833°，即该时太阳中心视升降的几何地平纬度。h0=34′（平均大气折射角）+16′（太阳视半径）=50′≈0.833°
'       航海暮光太阳高度角h0=-6°
'       天文暮光太阳高度角h0=-12°

'    Dim h0 As Double: h0 = Deg2Rad(-6)     '定义航海暮光阈值，海平面可看见最亮的恒星
'    Dim h0 As Double: h0 = Deg2Rad(-12)    '定义天文暮光阈值，可进行天文观测
    Dim h0 As Double: h0 = Deg2Rad(-0.833)   '定义民用暮光阈值，户外活动不需要人工照明。数据来源：《天文算法》第14章
    
'   ======求解晨昏线方程(牛顿迭代法)======
    Dim φ As Double, φ_prev As Double
    Dim f As Double, df As Double
    Dim TOLERANCE As Double: TOLERANCE = 0.00000001 '定义门限
    Dim maxIter As Integer: maxIter = 20            '定义最大循环次数
    Dim iter As Integer
    
'   初始猜测值
    φ = Atan2(-Cos(h), Tan(δ))
'   叠代求解
    For iter = 1 To maxIter
        f = Sin(h0) - Sin(δ) * Sin(φ) - Cos(δ) * Cos(φ) * Cos(h)
        df = -Sin(δ) * Cos(φ) + Cos(δ) * Sin(φ) * Cos(h)
        φ_prev = φ
        φ = φ - f / df
        If Abs(φ - φ_prev) < TOLERANCE Then Exit For
    Next iter
    
    TerminatorLat = Rad2Deg(φ)         '返回晨昏线纬度（°）
'  ====== 解算结束 ======
    
End Function


'   ====== 生成晨昏线点集 ======
'   输入: Interval，给定的经度间隔
'   输出：TerLine（0,360）晨昏线经纬度点集(通过公共区域传递参数）

Sub GenerateTerminatorPoints(ByVal Interval As Integer)
    Dim CelLong As Double, CelLat As Double     '定义黄经，黄纬
    Dim RA As Double, Dec As Double             '定义赤经、赤纬变量
    Dim jMll As Double, jCnt As Double         '定义儒略千年数和儒略世纪数变量
    Dim GrnJd As Double     '定义格林尼治儒略日
    Dim tmp As Double       '定义测试变量

'   1、计算格林尼治时间儒略日及儒略千年数、世纪数
    GrnJd = CalcJulianDay(Now - GetLocalTimezoneOffset / 24#)   '计算当前日期的格林尼治儒略日，最后一项是时区修正项
    jMll = (GrnJd - JD2000) / 365250#   '计算相对于JD2000儒略千年数
    tmp = getSun(jMll, RA, Dec)
    
'   2、计算平恒星时GMST
    Dim Gst As Double       '定义格林尼治恒星时变量（这里取视恒星时）
    Gst = GetGMST(GrnJd)    '计算当前日期的和时间的格林威治恒星时（rad），因精度要求不高，这里用平恒星时替代真恒星时

'   3、计算晨昏线
    Dim i As Integer        '定义循环计数器
    Dim ha As Double        '定义太阳时角
    
    For i = LBound(TerLine) To 360 / Interval
        TerLine(i).TrmLong = -180 + i * Interval                                '填充晨昏线经度(°）
        '==============晨昏线常规算法=================
        '参考：https://celestialprogramming.com/snippets/terminator.html
        '注意：网页公式中的λ是指地方恒星时=TrmLong+GST，这样，指定经度的时角ha=GST+TrmLong-RA
'        ha = Deg2Rad(TerLine(i).TrmLong) + Gst - RA
'        TerLine(i).TrmLat = Rad2Deg(Atan2(-Cos(ha), Tan(Dec)))     '常规算法正确，仅验证。仍使用下面的高精度函数
        '===========================================
        TerLine(i).TrmLat = TerminatorLat(TerLine(i).TrmLong, RA, Dec, Gst)     '计算并填充晨昏线纬度(°）
    Next i
End Sub
>>>>>>> 3ad803849abb43864a700dd4efc05ab447f4a6d3
