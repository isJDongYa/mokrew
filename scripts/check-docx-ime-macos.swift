import AppKit
import ApplicationServices
import Carbon
import Foundation

enum InputTestError: Error {
    case unavailable, focus, creation, inputSource
}

func identifier(_ source: TISInputSource) -> String? {
    guard let property = TISGetInputSourceProperty(source, kTISPropertyInputSourceID) else { return nil }
    return Unmanaged<CFString>.fromOpaque(property).takeUnretainedValue() as String
}

func focus(_ app: NSRunningApplication) throws {
    if foreground(app) { return }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    _ = AXUIElementSetAttributeValue(element, kAXFrontmostAttribute as CFString, kCFBooleanTrue)
    _ = app.activate(options: [.activateAllWindows])
    for _ in 0..<60 {
        if foreground(app) { return }
        RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.05))
    }
    throw InputTestError.focus
}

func foreground(_ app: NSRunningApplication) -> Bool {
    guard NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier else { return false }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(element, kAXFrontmostAttribute as CFString, &value) == .success
        && (value as? Bool) == true
}

func postKey(_ key: CGKeyCode, target: NSRunningApplication, flags: CGEventFlags = []) throws {
    guard foreground(target) else {
        throw InputTestError.focus
    }
    guard let down = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: true),
          let up = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: false) else {
        throw InputTestError.creation
    }
    down.flags = flags
    up.flags = flags
    down.post(tap: .cghidEventTap)
    usleep(20_000)
    up.post(tap: .cghidEventTap)
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.095))
}

// Only the whitelisted menu routes below can be invoked. Resolve them in the
// same test application's accessibility hierarchy at every step.
func pressMenu(_ route: [String], app: NSRunningApplication, cancel: Bool = false) throws {
    func attribute(_ element: AXUIElement, _ name: CFString) throws -> CFTypeRef {
        var value: CFTypeRef?
        guard foreground(app),
              AXUIElementCopyAttributeValue(element, name, &value) == .success,
              let value else { throw InputTestError.unavailable }
        return value
    }
    func children(_ element: AXUIElement) throws -> [AXUIElement] {
        try attribute(element, kAXChildrenAttribute as CFString) as? [AXUIElement] ?? []
    }
    let root = AXUIElementCreateApplication(app.processIdentifier)
    let bar = try attribute(root, kAXMenuBarAttribute as CFString)
    guard CFGetTypeID(bar) == AXUIElementGetTypeID() else { throw InputTestError.unavailable }
    var level = bar as! AXUIElement
    var top: AXUIElement?
    for (index, name) in route.enumerated() {
        let option = try children(level).first { item in
            (try? attribute(item, kAXTitleAttribute as CFString) as? String) == name
        }
        guard let option, foreground(app),
              try attribute(option, kAXEnabledAttribute as CFString) as? Bool == true,
              AXUIElementPerformAction(option, kAXPressAction as CFString) == .success else { throw InputTestError.unavailable }
        if index + 1 < route.count {
            guard let submenu = try children(option).first else { throw InputTestError.unavailable }
            if index == 0 { top = submenu }
            level = submenu
        }
    }
    if cancel {
        // Cancel the menu itself. Extra Escape keystrokes can escape the menu
        // and collapse a backward selection on the editing surface.
        guard let top, foreground(app),
            AXUIElementPerformAction(top, kAXCancelAction as CFString) == .success else { throw InputTestError.unavailable }
    }
}

func output(_ line: String) {
    print(line)
    fflush(stdout)
}

func inputWindows(_ pid: Int32) throws -> String {
    let entries = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
        as? [[String: Any]] ?? []
    let windows = entries.compactMap { entry -> [String: Any]? in
        guard let owner = entry[kCGWindowOwnerPID as String] as? Int32,
              let bounds = entry[kCGWindowBounds as String] as? [String: Double] else { return nil }
        let bundle = NSRunningApplication(processIdentifier: owner)?.bundleIdentifier ?? ""
        guard owner == pid || bundle.hasPrefix("com.apple.inputmethod.") || bundle.hasPrefix("com.apple.TextInput") else { return nil }
        return ["target": owner == pid, "bundle": bundle, "bounds": bounds]
    }
    let json = try JSONSerialization.data(withJSONObject: windows)
    return String(decoding: json, as: UTF8.self)
}

// Only the explicit clipboard checks take this path. Keep all representations
// in memory. If another application writes, leave its pasteboard untouched.
final class MenuPasteboard {
    let board = NSPasteboard.general
    var saved: [NSPasteboardItem] = []
    var owned: Int
    var expected: String
    var restored = false
    init(_ token: String) throws {
        switch token {
        case "title": expected = "观测站"
        case "line": expected = "东四站\n夜班"
        default: throw InputTestError.unavailable
        }
        let stamp = board.changeCount
        owned = stamp
        for source in board.pasteboardItems ?? [] {
            let target = NSPasteboardItem()
            for type in source.types {
                guard let data = source.data(forType: type),
                      target.setData(data, forType: type) else { throw InputTestError.unavailable }
            }
            guard !source.types.isEmpty else { throw InputTestError.unavailable }
            saved.append(target)
        }
        guard board.changeCount == stamp else { throw InputTestError.unavailable }
        owned = board.clearContents()
    }
    func verify() throws {
        for _ in 0..<80 {
            let current = board.changeCount
            if current != owned, board.string(forType: .string)?.replacingOccurrences(of: "\r\n", with: "\n") == expected,
               board.changeCount == current {
                owned = current
                return
            }
            RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.025))
        }
        throw InputTestError.unavailable
    }
    func restore() throws {
        if restored { return }
        restored = true
        if board.changeCount != owned {
            guard board.string(forType: .string)?.replacingOccurrences(of: "\r\n", with: "\n") == expected else {
                throw InputTestError.unavailable
            }
            owned = board.changeCount
        }
        guard board.changeCount == owned else { throw InputTestError.unavailable }
        board.clearContents()
        if !saved.isEmpty {
            guard board.writeObjects(saved) else { throw InputTestError.unavailable }
        }
    }
}

func run() throws {
    guard CommandLine.arguments.count == 2, let pid = Int32(CommandLine.arguments[1]),
          let app = NSRunningApplication(processIdentifier: pid),
          app.executableURL?.resolvingSymlinksInPath().path == ProcessInfo.processInfo.environment["DOCX_LOCAL_ELECTRON"], AXIsProcessTrusted(), CGPreflightPostEventAccess() else { throw InputTestError.unavailable }
    let previousApplication = NSWorkspace.shared.frontmostApplication
    let previous = TISCopyCurrentKeyboardInputSource().takeRetainedValue()
    let previousIdentifier = identifier(previous) ?? ""
    defer {
        _ = TISSelectInputSource(previous)
        if let previousApplication, previousApplication.processIdentifier != pid {
            _ = previousApplication.activate(options: [])
        }
        let restored = identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) ?? ""
        output("restored " + restored)
    }
    try focus(app)
    if ProcessInfo.processInfo.environment["DOCX_LOCAL_PAPER_MENU"] == "1" {
        var pasteboard: MenuPasteboard?
        var hover: (previous:CGPoint, target:CGPoint)?
        defer {
            if let hover, let current=CGEvent(source:nil)?.location,
               abs(current.x-hover.target.x)<1 && abs(current.y-hover.target.y)<1 {
                CGWarpMouseCursorPosition(hover.previous)
            }
            try? pasteboard?.restore()
        }
        let routes = [
            "工具": ["本地备份…","拼写检查…","设置拼写检查语言…","中文简繁转换…","字数统计…","修订","比较…"],
            "拆分窗口": ["水平拆分","垂直拆分","取消拆分","dismiss"],
            "窗口": ["并排查看…","同步滚动","新建窗口","关闭窗口","显示上一个窗口","显示下一个窗口","在新文稿窗口中打开",
                "水平平铺","垂直平铺","层叠","最小化","1 docx-01-operations-handbook.docx","2 docx-02-mixed-sections.docx",
                "3 巡检丙.docx","docx-02-mixed-sections.docx · mokrew"],
            "工作区": ["docx-01-operations-handbook.docx","巡检乙.docx"],
            "文件": ["1 docx-01-operations-handbook.docx","2 docx-01-operations-handbook.docx","1 巡检乙.docx","2 巡检乙.docx","本地备份…","备份管理…","文字偏好设置…","页面设置…","属性…","文件加密…","打印","打印预览","导出 PDF","导出页面图片"],
            "编辑": ["复制","剪切","粘贴","选择性粘贴…","查找…","替换…","定位…","全选"],
            "清除": ["格式","内容","dismiss"],
            "视图": ["页眉页脚","脚注","页面","大纲","Web 版式","写作模式","任务窗格","显示文稿窗口面板","状态栏","标尺","网格线","显示段落标记","全屏显示","护眼模式","显示脚注和尾注分隔线","显示比例…","标记"],
            "审阅窗格": ["垂直审阅窗格","水平审阅窗格","关闭审阅窗格"],
            "排版": ["论文排版","段落整理","段落重排","文字悬挂对齐","段落首行缩进2字符"],
            "更多段落处理": ["转为空段分割风格","换行符转为回车","段落首行缩进转为空格","增加空段"],
            "删除文字": ["删除空段","删除段首空格","删除空格","删除换行符"],
            "分隔符": ["分页符", "分栏符", "换行符", "分节符（下一页）", "分节符（连续）", "分节符（偶数页）", "分节符（奇数页）"],
            "空白页": ["纵向空白页", "横向空白页"],
            "页码": ["无页码", "顶端居左", "顶端居中", "顶端居右", "顶端内侧", "顶端外侧", "底端居左", "底端居中", "底端居右", "底端内侧", "底端外侧", "页码…"],
            "背景":["其他填充颜色…","取色器","渐变…","纹理…","图案…","图片…"],
            "中文版式":["拼音指南…","带圈字符…","合并字符…","双行合一…"],
            "格式菜单": ["项目符号和编号…","文字方向…","更改大小写…","分栏…","边框和底纹…","字体…","段落…","制表位…","首字下沉…","样式和格式…"],
            "插入菜单": ["日期和时间…","域…","公式","LaTeX 公式…","符号…","批注","编号","文件…","图表…","对象…","书签…","超链接…"],
            "引用": ["dismiss","脚注和尾注…","题注…","交叉引用…","目录…","索引…"],
            "水印": ["dismiss","插入水印…","删除文档中的水印"],
            "图片": ["dismiss","本地图片…","插入画布…","艺术字"],
            "文本框": ["dismiss","横向","竖向"],
            "页眉横线": ["dismiss"],
            "页眉横线颜色": ["dismiss", "更多颜色"],
            "页面与正文": ["分页符"],
            "行号": ["无行号", "连续", "每页重新开始", "每节重新开始", "禁止用于当前段落", "空行不显示行号", "行编号选项…"],
            "导航窗格": ["靠左", "靠右", "隐藏"],
            "插入": ["表格…", "在上方插入行", "在下方插入行", "在左侧插入列", "在右侧插入列", "单元格…"],
            "删除": ["表格", "列", "行", "单元格…"],
            "选择": ["表格", "列", "行", "单元格"],
            "拆分表格": ["按行拆分", "按列拆分"],
            "快速计算": ["求和", "平均值", "最大值", "最小值"],
            "自动调整": ["表格自动布局", "根据窗口调整表格", "根据内容调整表格", "行列互换", "平均分布各行", "平均分布各列"],
            "转换": ["文本转换成表格…", "表格转换成文本…"],
            "表格工具": ["绘制表格", "虚框选择表格", "显示虚框", "合并单元格", "拆分单元格…", "公式…", "标题行重复", "斜线表头…", "表格属性…"]
        ]
        output("ready " + previousIdentifier)
        while let command = readLine(), command != "stop" {
            let pair = command.components(separatedBy: "/")
            if pair.count == 2, pair[0] == "title", foreground(app),
               ["docx-01-operations-handbook.docx","docx-02-mixed-sections.docx","巡检丙.docx"].contains(pair[1]) {
                let owner = AXUIElementCreateApplication(pid)
                var list: CFTypeRef?
                guard AXUIElementCopyAttributeValue(owner,kAXWindowsAttribute as CFString,&list) == .success,
                      let wins=list as? [AXUIElement] else { throw InputTestError.unavailable }
                let matches=wins.filter { win in
                    var name: CFTypeRef?
                    return AXUIElementCopyAttributeValue(win,kAXTitleAttribute as CFString,&name) == .success &&
                        name as? String == pair[1]+" · mokrew"
                }
                var position: CFTypeRef?, dimensions: CFTypeRef?
                var origin=CGPoint.zero, size=CGSize.zero
                guard matches.count==1,let window=matches.first,
                      AXUIElementCopyAttributeValue(window,kAXPositionAttribute as CFString,&position) == .success,
                      AXUIElementCopyAttributeValue(window,kAXSizeAttribute as CFString,&dimensions) == .success,
                      let position,let dimensions,CFGetTypeID(position)==AXValueGetTypeID(),CFGetTypeID(dimensions)==AXValueGetTypeID(),
                      AXValueGetValue(position as! AXValue,.cgPoint,&origin),AXValueGetValue(dimensions as! AXValue,.cgSize,&size) else {
                    throw InputTestError.unavailable
                }
                let point=CGPoint(x:origin.x+size.width*0.75,y:origin.y+14)
                let frames=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],kCGNullWindowID) as? [[String:Any]] ?? []
                let windows=frames.compactMap { row -> Int64? in
                    guard row[kCGWindowOwnerPID as String] as? Int32 == pid,
                          let box=row[kCGWindowBounds as String] as? [String:Double],
                          box["X"]==origin.x,box["Y"]==origin.y,box["Width"]==size.width,box["Height"]==size.height else {return nil}
                    return row[kCGWindowNumber as String] as? Int64
                }
                guard windows.count==1,let number=windows.first else {throw InputTestError.unavailable}

                var at:AXUIElement?,process:Int32=0,top:CFTypeRef?
                guard let previous=CGEvent(source:nil)?.location,
                      AXUIElementCopyElementAtPosition(AXUIElementCreateSystemWide(),Float(point.x),Float(point.y),&at) == .success,
                      let at,AXUIElementGetPid(at,&process) == .success,process==pid,
                      CFEqual(window,at) || (AXUIElementCopyAttributeValue(at,kAXWindowAttribute as CFString,&top) == .success && CFEqual(window,top)),
                      foreground(app) else { throw InputTestError.focus }
                defer {
                    if CGEvent(source:nil)?.location == point { CGWarpMouseCursorPosition(previous) }
                }
                for kind:CGEventType in [.mouseMoved,.leftMouseDown,.leftMouseUp] {
                    guard let event=CGEvent(mouseEventSource:nil,mouseType:kind,mouseCursorPosition:point,mouseButton:.left)
                        else { throw InputTestError.creation }
                    event.flags=[]
                    event.setIntegerValueField(.mouseEventClickState,value:kind == .mouseMoved ? 0 : 1)
                    event.setIntegerValueField(.mouseEventWindowUnderMousePointer,value:number)
                    event.setIntegerValueField(.mouseEventWindowUnderMousePointerThatCanHandleThisEvent,value:number)
                    event.post(tap:.cghidEventTap)
                    RunLoop.current.run(until:Date(timeIntervalSinceNow:0.07))
                }
                var focused:CFTypeRef?
                for _ in 0..<20 {
                    if AXUIElementCopyAttributeValue(owner,kAXFocusedWindowAttribute as CFString,&focused) == .success && CFEqual(window,focused) {break}
                    RunLoop.current.run(until:Date(timeIntervalSinceNow:0.05))
                }

                guard CFEqual(window,focused) else { throw InputTestError.focus }
                output("done "+command+" "+String(Double(point.x))+","+String(Double(point.y)))
                continue
            }
            if command == "document/dock" {
                // Only the isolated, uniquely titled test window is eligible.
                let title="docx-02-mixed-sections.docx · mokrew"
                func attr(_ element:AXUIElement,_ name:CFString)->CFTypeRef? {
                    var value:CFTypeRef?
                    guard AXUIElementCopyAttributeValue(element,name,&value) == .success else { return nil }
                    return value
                }
                guard let dock=NSRunningApplication.runningApplications(withBundleIdentifier:"com.apple.dock").first,
                      let lists=attr(AXUIElementCreateApplication(dock.processIdentifier),kAXChildrenAttribute as CFString) as? [AXUIElement] else { throw InputTestError.unavailable }
                let owner=AXUIElementCreateApplication(pid)
                var restored=false
                for _ in 0..<20 {
                    guard foreground(app),let wins=attr(owner,kAXWindowsAttribute as CFString) as? [AXUIElement],
                          wins.filter({attr($0,kAXTitleAttribute as CFString) as? String==title &&
                                attr($0,kAXMinimizedAttribute as CFString) as? Bool == true}).count==1 else { throw InputTestError.focus }
                    let candidates=lists.flatMap { attr($0,kAXChildrenAttribute as CFString) as? [AXUIElement] ?? [] }
                        .filter { attr($0,kAXTitleAttribute as CFString) as? String == title }
                    if candidates.count==1,let result=candidates.first,
                       attr(result,kAXSubroleAttribute as CFString) as? String == "AXMinimizedWindowDockItem",
                       AXUIElementPerformAction(result,kAXPressAction as CFString) == .success {
                        restored=true
                        break
                    }
                    RunLoop.current.run(until:Date(timeIntervalSinceNow:0.08))
                }
                output("done "+command+(restored ? " restored" : " unavailable"))
                continue
            }
            if command == "document/minimize" {
                try postKey(46,target:app,flags:.maskCommand)
                output("done "+command)
                continue
            }
            if command == "document/close" {
                try postKey(13, target: app, flags: .maskCommand)
                output("done " + command)
                continue
            }
            if command == "document/focus" {
                try focus(app)
                output("done " + command)
                continue
            }
            if pair.count == 3, pair[0] == "hover", foreground(app), hover == nil,
               let x=Double(pair[1]), let y=Double(pair[2]), x.isFinite, y.isFinite,
               let previous=CGEvent(source:nil)?.location {
                let point=CGPoint(x:x,y:y)
                var node:AXUIElement?
                AXUIElementCopyElementAtPosition(AXUIElementCreateSystemWide(),Float(x),Float(y),&node)
                var owner:Int32=0
                guard let node, AXUIElementGetPid(node,&owner) == .success, owner == pid,
                      let event=CGEvent(mouseEventSource:nil,mouseType:.mouseMoved,mouseCursorPosition:point,mouseButton:.left)
                    else { throw InputTestError.focus }
                hover=(previous,point)
                event.post(tap:.cghidEventTap)
                RunLoop.current.run(until:Date(timeIntervalSinceNow:0.05))
                output("done " + command)
                continue
            }
            if pair.count == 2, foreground(app), pair[0] == "pasteboard" {
                if let active = pasteboard {
                    if pair[1] == "check" { try active.verify() }
                    else if pair[1] == "restore" { try active.restore(); pasteboard = nil }
                    else { throw InputTestError.unavailable }
                } else { pasteboard = try MenuPasteboard(pair[1]) }
                output("done " + command)
                continue
            }
            if ["select/keyboard", "print/keyboard"].contains(command), foreground(app) {
                try postKey(command == "select/keyboard" ? 0 : 35, target: app, flags: .maskCommand)
                output("done " + command)
                continue
            }
            guard pair.count == 2, let choices = routes[pair[0]], foreground(app) else { throw InputTestError.unavailable }
            let table = ["插入", "删除", "选择", "拆分表格", "快速计算", "自动调整", "转换", "表格工具"]
            let section = table.contains(pair[0]) ? "表格" : (["行号", "导航窗格"].contains(pair[0]) ? "视图" : "插入")
            if pair[0] == "中文版式" || pair[0] == "背景" {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                try pressMenu(["格式",pair[0],pair[1]],app:app)
            } else if pair[0] == "格式菜单" {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                try pressMenu(["格式",pair[1]],app:app)
            } else if ["插入菜单","引用","文本框","图片","水印"].contains(pair[0]) {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                let path = pair[0] == "插入菜单" ? ["插入"] : ["插入",pair[0]]
                if pair[1] == "dismiss" { try pressMenu(path, app:app, cancel:true) }
                else { try pressMenu(path + [pair[1]], app:app) }
            } else if ["页眉横线","页眉横线颜色"].contains(pair[0]) {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                var path = ["插入", "页眉横线"]
                if pair[0] == "页眉横线颜色" { path.append(pair[0]) }
                if pair[1] == "dismiss" { try pressMenu(path, app: app, cancel:true) }
                else { try pressMenu(path + [pair[1]], app: app) }
            } else if pair[0] == "拆分窗口" {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                if pair[1] == "dismiss" { try pressMenu(["窗口","拆分窗口"], app:app, cancel:true) }
                else { try pressMenu(["窗口"] + pair, app:app) }
            } else if ["文件","工具","工作区","窗口"].contains(pair[0]) {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                try pressMenu(pair, app: app)
            } else if ["编辑","清除"].contains(pair[0]) {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                if pair[1] == "dismiss" { try pressMenu(["编辑","清除"], app: app, cancel: true) }
                else { try pressMenu(pair[0] == "编辑" ? pair : ["编辑"] + pair, app: app) }
            } else if ["视图","审阅窗格"].contains(pair[0]) {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                try pressMenu(pair[0] == "视图" ? pair : ["视图"] + pair, app: app)
            } else if ["排版", "更多段落处理", "删除文字"].contains(pair[0]) {
                var path = ["工具", "排版"]
                if pair[0] != "排版" { path.append(pair[0] == "删除文字" ? "删除" : pair[0]) }
                if pair[1] == "dismiss" {
                    try pressMenu(path, app: app, cancel: true)
                } else {
                    guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                    try pressMenu(path + [pair[1]], app: app)
                }
            } else if pair[1] == "dismiss" {
                try pressMenu([section, pair[0]], app: app)
                try postKey(53, target: app)
                try postKey(53, target: app)
            } else {
                guard choices.contains(pair[1]) else { throw InputTestError.unavailable }
                try pressMenu(pair[0] == "表格工具" ? [section, pair[1]] : [section] + pair, app: app)
            }
            output("done " + command)
        }
        return
    }
    let pinyinID = "com.apple.inputmethod.SCIM.ITABC"
    let properties = [kTISPropertyInputSourceID as String: pinyinID] as CFDictionary
    guard let sources = TISCreateInputSourceList(properties, false)?.takeRetainedValue() as? [TISInputSource],
          let pinyin = sources.first, TISSelectInputSource(pinyin) == noErr else {
        throw InputTestError.inputSource
    }
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.25))
    guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
        throw InputTestError.inputSource
    }
    output("ready " + previousIdentifier)
    let pinyinKeys: [CGKeyCode] = [6, 4, 31, 45, 5, 13, 14, 45]
    while let command = readLine() {
        switch command {
        case "compose", "jiaojie", "jiaodui", "jixu":
            guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
                throw InputTestError.inputSource
            }
            let spellings: [String: [CGKeyCode]] = [
                "jiaojie": [38, 34, 0, 31, 38, 34, 14],
                "jiaodui": [38, 34, 0, 31, 2, 32, 34],
                "jixu": [38, 34, 7, 32]
            ]
            for key in spellings[command] ?? pinyinKeys { try postKey(key, target: app) }
        case let request where request.hasPrefix("click:"):
            let coords = request.split(separator: ":").dropFirst().compactMap { Double($0) }
            guard foreground(app), coords.count == 2, let previousPoint = CGEvent(source:nil)?.location else { throw InputTestError.focus }
            let point = CGPoint(x:coords[0], y:coords[1])
            var element:AXUIElement?
            AXUIElementCopyElementAtPosition(AXUIElementCreateSystemWide(), Float(point.x), Float(point.y), &element)
            var owner:Int32 = 0
            guard let element, AXUIElementGetPid(element,&owner) == .success, owner == pid else { throw InputTestError.focus }
            defer { CGWarpMouseCursorPosition(previousPoint) }
            for kind: CGEventType in [.mouseMoved, .leftMouseDown, .leftMouseUp] {
                guard foreground(app), let event = CGEvent(mouseEventSource:nil,mouseType:kind,mouseCursorPosition:point,mouseButton:.left) else { throw InputTestError.focus }
                event.setIntegerValueField(.mouseEventClickState,value:1)
                event.post(tap:.cghidEventTap)
                RunLoop.current.run(until: Date(timeIntervalSinceNow:0.06))
            }
        case "menuClose":
            try pressMenu(["文件", "关闭"], app: app)
        case "menuCloseAll":
            try pressMenu(["文件", "关闭所有文档"], app: app)
        case "menuSaveAll":
            try pressMenu(["文件", "保存所有文档"], app: app)
        case "menuSaveAs":
            try pressMenu(["文件", "另存为"], app: app)
        case "menuTemplate":
            try pressMenu(["文件", "本机上的模板…"], app: app)
        case "menuNew":
            try pressMenu(["文件", "新建…"], app: app)
        case "menuOpen":
            try pressMenu(["文件", "打开"], app: app)
        case "shortcutClose":
            try postKey(13, target: app, flags: .maskCommand)
        case "shortcutNew":
            try postKey(45, target: app, flags: .maskCommand)
        case "shortcutOpen":
            try postKey(31, target: app, flags: .maskCommand)
        case "menuSettings":
            try pressMenu(["Electron", "设置…"], app: app)
        case "shortcutSettings":
            try postKey(43, target: app, flags: .maskCommand)
        case "menuHelp":
            try pressMenu(["帮助", "快捷键操作"], app: app)
        case "menuSearch":
            try pressMenu(["帮助", "查找命令"], app: app)
        case "menuHide", "shortcutHide":
            if command == "menuHide" {
                try pressMenu(["Electron", "Hide Electron"], app: app)
            } else {
                try postKey(4, target: app, flags: .maskCommand)
            }
            for _ in 0..<40 where !app.isHidden {
                RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.05))
            }
            guard app.isHidden, !foreground(app) else { throw InputTestError.unavailable }
            _ = app.unhide()
            try focus(app)
            guard !app.isHidden else { throw InputTestError.focus }
        case "menuQuit":
            try pressMenu(["Electron", "Quit Electron"], app: app)
        case "menuUndo":
            try pressMenu(["编辑", "撤销"], app: app)
        case "menuRedo":
            try pressMenu(["编辑", "重做"], app: app)
        case "menuSave":
            try pressMenu(["文件", "保存"], app: app)
        case "menuBold":
            try pressMenu(["格式", "字体", "加粗"], app: app)
        case "shortcutUndo":
            try postKey(6, target: app, flags: .maskCommand)
        case "shortcutRedo":
            try postKey(16, target: app, flags: .maskCommand)
        case "shortcutSave":
            try postKey(1, target: app, flags: .maskCommand)
        case "nextChar":
            try postKey(124, target: app)
        case "prevChar":
            try postKey(123, target: app)
        case "backspace":
            try postKey(51, target: app)
        case "candidateSecond":
            try postKey(19, target: app)
        case "candidateThird":
            try postKey(20, target: app)
        case "confirm":
            try postKey(49, target: app)
        case "confirmFirst":
            try postKey(18, target: app)
        case "candidateDown":
            try postKey(125, target: app)
        case "candidateUp":
            try postKey(126, target: app)
        case "confirmReturn":
            try postKey(36, target: app)
        case "cancel":
            try postKey(53, target: app)
        case "geometry":
            output("done geometry " + (try inputWindows(pid)))
            continue
        case "stop":
            return
        default:
            throw InputTestError.unavailable
        }
        output("done " + command)
    }
}

do { try run() } catch {
    print("failure " + String(describing: error))
    exit(1)
}
