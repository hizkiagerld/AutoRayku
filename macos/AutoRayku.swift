import AppKit
import UniformTypeIdentifiers

private enum ReportSource {
    case folder(URL)
    case files([URL])

    init?(urls: [URL]) {
        if urls.count == 1, let url = urls.first, url.hasDirectoryPath {
            self = .folder(url)
        } else if !urls.isEmpty && urls.allSatisfy({ !$0.hasDirectoryPath && $0.pathExtension.lowercased() == "docx" }) {
            self = .files(urls)
        } else {
            return nil
        }
    }

    var urls: [URL] {
        switch self {
        case .folder(let folder): [folder]
        case .files(let files): files
        }
    }

    var directory: URL {
        switch self {
        case .folder(let folder): folder
        case .files(let files): files[0].deletingLastPathComponent()
        }
    }

    var outputName: String {
        switch self {
        case .folder(let folder): "\(folder.lastPathComponent)_Compiled_Report"
        case .files: "Monthly_Report"
        }
    }

    var selectionLabel: String {
        switch self {
        case .folder(let folder): folder.lastPathComponent
        case .files(let files): files.count == 1 ? files[0].lastPathComponent : "\(files.count) Word files selected"
        }
    }
}

private struct Report: Decodable {
    let filesFound: Int
    let output: String?
    let issues: [String]
}

private struct ReportError: Decodable, LocalizedError {
    let error: String
    var errorDescription: String? { error }
}

private final class ExportFileName: NSObject, NSOpenSavePanelDelegate {
    let field: NSTextField

    init(_ defaultName: String) {
        field = NSTextField(string: defaultName)
        super.init()
        field.setAccessibilityLabel("File Name")
    }

    func output(in folder: URL) throws -> URL {
        let entered = field.currentEditor()?.string ?? field.stringValue
        let name = entered.trimmingCharacters(in: .whitespacesAndNewlines)
        let hasExtension = name.lowercased().hasSuffix(".xlsx")
        let stem = hasExtension ? String(name.dropLast(5)) : name
        let invalidCharacters = CharacterSet(charactersIn: "/:").union(.controlCharacters)
        guard !stem.trimmingCharacters(in: .whitespaces).isEmpty, stem != ".", stem != "..",
              name.rangeOfCharacter(from: invalidCharacters) == nil else {
            throw ReportError(error: "Enter a file name without slashes or colons.")
        }
        return folder.appendingPathComponent(hasExtension ? name : "\(name).xlsx", isDirectory: false)
    }

    func panel(_ sender: Any, validate url: URL) throws {
        _ = try output(in: url)
    }
}

private func compileReports(from source: ReportSource, output: URL) -> Result<Report, Error> {
    do {
        guard let resources = Bundle.main.resourceURL else {
            throw CocoaError(.fileNoSuchFile)
        }
        let process = Process()
        process.executableURL = resources.appendingPathComponent("python/bin/python3")
        let script = resources.appendingPathComponent("Monthly Compiler Ver 1.0.py")
        process.arguments = ["-I", "-B", "-X", "utf8", script.path,
                             "--json", "--output", output.path, "--"] + source.urls.map(\.path)
        let stdout = Pipe()
        process.standardOutput = stdout
        try process.run()
        let response = stdout.fileHandleForReading.readDataToEndOfFile()
        process.waitUntilExit()

        let decoder = JSONDecoder()
        decoder.keyDecodingStrategy = .convertFromSnakeCase
        if process.terminationStatus == 0 {
            return .success(try decoder.decode(Report.self, from: response))
        }
        throw (try? decoder.decode(ReportError.self, from: response))
            ?? ReportError(error: "The report could not be created (exit code \(process.terminationStatus)).")
    } catch let error as ReportError {
        return .failure(error)
    } catch {
        return .failure(ReportError(error: "AutoRayku could not run the report. Please try again."))
    }
}

private final class ActionButton: NSButton {
    enum Style { case folder, primary, secondary }

    private let style: Style
    private static let green = NSColor(srgbRed: 0.07, green: 0.37, blue: 0.28, alpha: 1)

    init(_ title: String, icon: String? = nil, style: Style, target: AnyObject, action: Selector) {
        self.style = style
        super.init(frame: .zero)
        self.title = title
        self.target = target
        self.action = action
        font = .systemFont(ofSize: 15, weight: .semibold)
        if let icon {
            image = NSImage(systemSymbolName: icon, accessibilityDescription: nil)?
                .withSymbolConfiguration(.init(pointSize: 15, weight: .medium))
            imagePosition = .imageLeading
            imageHugsTitle = true
        }
        isBordered = false
        focusRingType = .exterior
        wantsLayer = true
        layer?.cornerRadius = 11
        heightAnchor.constraint(equalToConstant: style == .folder ? 46 : 52).isActive = true
        updateStyle()
    }

    required init?(coder: NSCoder) { nil }

    override var isEnabled: Bool {
        didSet { updateStyle() }
    }

    override func highlight(_ flag: Bool) {
        super.highlight(flag)
        updateStyle(pressed: flag)
    }

    override func viewDidChangeEffectiveAppearance() {
        super.viewDidChangeEffectiveAppearance()
        updateStyle()
    }

    override var focusRingMaskBounds: NSRect { bounds }

    override func drawFocusRingMask() {
        NSBezierPath(roundedRect: bounds, xRadius: 11, yRadius: 11).fill()
    }

    private func updateStyle(pressed: Bool = false) {
        effectiveAppearance.performAsCurrentDrawingAppearance {
            let dark = effectiveAppearance.bestMatch(from: [.darkAqua, .aqua]) == .darkAqua
            let accent = dark ? NSColor(srgbRed: 0.55, green: 0.84, blue: 0.73, alpha: 1) : Self.green
            let primary = style == .primary && isEnabled
            let fill = primary ? Self.green : NSColor.controlBackgroundColor
            let pressedFill = fill.blended(withFraction: 0.12, of: primary ? .black : .labelColor) ?? fill
            contentTintColor = isEnabled ? (primary ? .white : accent) : .secondaryLabelColor
            layer?.backgroundColor = (pressed ? pressedFill : fill).cgColor
            layer?.borderColor = NSColor.separatorColor.cgColor
            layer?.borderWidth = primary ? 0 : 1
        }
    }
}

private final class AutoRayku: NSObject, NSApplicationDelegate {
    private static let minimumHeight: CGFloat = 486
    private let window = NSWindow(
        contentRect: NSRect(x: 0, y: 0, width: 540, height: AutoRayku.minimumHeight),
        styleMask: [.titled, .closable, .miniaturizable, .resizable],
        backing: .buffered, defer: false
    )
    private let selectionLabel = NSTextField(labelWithString: "No files or folder selected")
    private let exportLabel = NSTextField(labelWithString: "")
    private let status = NSTextField(wrappingLabelWithString: "")
    private let details = NSTextView.scrollableTextView()
    private let progress = NSProgressIndicator()
    private let stack = NSStackView()
    private lazy var sourcePanel = NSOpenPanel()
    private lazy var statusRow = NSStackView(views: [progress, status])
    private lazy var chooseButton = ActionButton("Choose File or Folder…", icon: "folder", style: .folder,
                                                 target: self, action: #selector(chooseSource))
    private lazy var exportButton = NSButton(title: "Choose Export Location…", target: self,
                                             action: #selector(chooseExport))
    private lazy var exportRow = NSStackView(views: [exportLabel, exportButton])
    private lazy var compileButton = ActionButton("Create Monthly Report", style: .primary,
                                                  target: self, action: #selector(createReport))
    private lazy var openButton = ActionButton("Open Excel Location", icon: "folder", style: .secondary,
                                               target: self, action: #selector(openExcelLocation))
    private var source: ReportSource?
    private var exportURL: URL?
    private var workbook: URL?

    func applicationDidFinishLaunching(_ notification: Notification) {
        let appMenu = NSMenuItem()
        appMenu.submenu = NSMenu(title: "AutoRayku")
        appMenu.submenu?.addItem(withTitle: "Quit AutoRayku",
                                 action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        let editMenu = NSMenuItem(title: "Edit", action: nil, keyEquivalent: "")
        editMenu.submenu = NSMenu(title: "Edit")
        editMenu.submenu?.addItem(withTitle: "Cut", action: #selector(NSText.cut(_:)), keyEquivalent: "x")
        editMenu.submenu?.addItem(withTitle: "Copy", action: #selector(NSText.copy(_:)), keyEquivalent: "c")
        editMenu.submenu?.addItem(withTitle: "Paste", action: #selector(NSText.paste(_:)), keyEquivalent: "v")
        editMenu.submenu?.addItem(withTitle: "Select All", action: #selector(NSText.selectAll(_:)), keyEquivalent: "a")
        let mainMenu = NSMenu()
        mainMenu.addItem(appMenu)
        mainMenu.addItem(editMenu)
        NSApp.mainMenu = mainMenu

        setupWindow()
        window.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }

    private func setupWindow() {
        window.title = "AutoRayku"
        window.titleVisibility = .hidden
        window.titlebarAppearsTransparent = true
        window.contentMinSize = NSSize(width: 450, height: Self.minimumHeight)
        window.center()

        let logo = NSImageView()
        if let url = Bundle.main.url(forResource: "autorayku-mark", withExtension: "png") {
            logo.image = NSImage(contentsOf: url)
        }
        logo.imageScaling = .scaleProportionallyUpOrDown
        logo.wantsLayer = true
        logo.layer?.cornerRadius = 18
        logo.layer?.masksToBounds = true
        logo.setAccessibilityElement(false)

        let title = NSTextField(labelWithString: "AutoRayku")
        title.font = .systemFont(ofSize: 33, weight: .bold)
        title.textColor = .labelColor
        let instruction = NSTextField(wrappingLabelWithString:
            "Choose daily Word reports or their folder to create a monthly media monitoring report in Excel.")
        instruction.font = .systemFont(ofSize: 14)
        instruction.textColor = .secondaryLabelColor
        instruction.alignment = .center

        selectionLabel.textColor = .secondaryLabelColor
        selectionLabel.alignment = .center
        selectionLabel.font = .systemFont(ofSize: 12)
        selectionLabel.lineBreakMode = .byTruncatingMiddle

        exportLabel.textColor = .secondaryLabelColor
        exportLabel.font = .systemFont(ofSize: 12)
        exportLabel.lineBreakMode = .byTruncatingMiddle
        exportLabel.setContentCompressionResistancePriority(.defaultLow, for: .horizontal)
        exportButton.controlSize = .small
        exportRow.orientation = .horizontal
        exportRow.spacing = 8
        exportRow.isHidden = true

        compileButton.isEnabled = false
        compileButton.keyEquivalent = "\r"
        openButton.isEnabled = false
        progress.style = .spinning
        progress.controlSize = .small
        progress.isDisplayedWhenStopped = false

        status.font = .systemFont(ofSize: 13, weight: .medium)
        status.alignment = .center
        status.setContentCompressionResistancePriority(.defaultLow, for: .horizontal)
        statusRow.orientation = .horizontal
        statusRow.spacing = 8
        statusRow.isHidden = true

        details.borderType = .bezelBorder
        details.hasVerticalScroller = true
        details.setAccessibilityLabel("Report details")
        if let textView = details.documentView as? NSTextView {
            textView.isEditable = false
            textView.font = .systemFont(ofSize: NSFont.systemFontSize)
            textView.textContainerInset = NSSize(width: 8, height: 10)
            textView.setAccessibilityLabel("Report details")
        }
        details.isHidden = true

        for view in [logo, title, instruction, chooseButton, selectionLabel, exportRow,
                     compileButton, openButton, statusRow, details] {
            stack.addArrangedSubview(view)
        }
        stack.orientation = .vertical
        stack.alignment = .centerX
        stack.spacing = 10
        stack.setCustomSpacing(12, after: logo)
        stack.setCustomSpacing(7, after: title)
        stack.setCustomSpacing(26, after: instruction)
        stack.setCustomSpacing(7, after: chooseButton)
        stack.setCustomSpacing(8, after: selectionLabel)
        stack.setCustomSpacing(18, after: exportRow)
        stack.setCustomSpacing(18, after: openButton)
        stack.translatesAutoresizingMaskIntoConstraints = false

        let content = NSView()
        content.addSubview(stack)
        window.contentView = content
        NSLayoutConstraint.activate([
            stack.topAnchor.constraint(equalTo: content.topAnchor, constant: 28),
            stack.centerXAnchor.constraint(equalTo: content.centerXAnchor),
            stack.widthAnchor.constraint(equalToConstant: 368),
            logo.widthAnchor.constraint(equalToConstant: 82),
            logo.heightAnchor.constraint(equalTo: logo.widthAnchor),
            instruction.widthAnchor.constraint(equalTo: stack.widthAnchor, multiplier: 0.92),
            chooseButton.widthAnchor.constraint(equalTo: stack.widthAnchor),
            selectionLabel.widthAnchor.constraint(equalTo: stack.widthAnchor),
            exportRow.widthAnchor.constraint(lessThanOrEqualTo: stack.widthAnchor),
            compileButton.widthAnchor.constraint(equalTo: stack.widthAnchor),
            openButton.widthAnchor.constraint(equalTo: stack.widthAnchor),
            statusRow.widthAnchor.constraint(lessThanOrEqualTo: stack.widthAnchor),
            details.widthAnchor.constraint(equalTo: stack.widthAnchor),
            details.heightAnchor.constraint(equalToConstant: 116)
        ])
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }

    @objc private func chooseSource() {
        let panel = sourcePanel
        let mode = NSSegmentedControl(labels: ["Folder", "Word Files"], trackingMode: .selectOne,
                                      target: self, action: #selector(changeSourceMode(_:)))
        mode.setAccessibilityLabel("Source type")
        mode.translatesAutoresizingMaskIntoConstraints = false
        if case .files? = source {
            mode.selectedSegment = 1
        } else {
            mode.selectedSegment = 0
        }

        let accessory = NSView(frame: NSRect(x: 0, y: 0, width: 240, height: 40))
        accessory.addSubview(mode)
        NSLayoutConstraint.activate([
            mode.centerXAnchor.constraint(equalTo: accessory.centerXAnchor),
            mode.centerYAnchor.constraint(equalTo: accessory.centerYAnchor)
        ])
        panel.accessoryView = accessory
        panel.isAccessoryViewDisclosed = true
        changeSourceMode(mode)
        panel.directoryURL = source?.directory
        panel.beginSheetModal(for: window) { [weak self] response in
            guard response == .OK, let self else { return }
            guard let source = ReportSource(urls: panel.urls) else {
                self.status.stringValue = "Choose one folder or select only Word files (.docx)."
                self.status.toolTip = nil
                self.statusRow.isHidden = false
                self.details.isHidden = true
                self.fitWindowToResults()
                return
            }
            self.source = source
            self.selectionLabel.stringValue = source.selectionLabel
            self.selectionLabel.toolTip = source.urls.map(\.path).joined(separator: "\n")
            self.exportRow.isHidden = false
            self.setExport(nil)
            DispatchQueue.main.async { self.chooseExport() }
        }
    }

    @objc private func changeSourceMode(_ sender: NSSegmentedControl) {
        let files = sender.selectedSegment == 1
        sourcePanel.canChooseDirectories = !files
        sourcePanel.canChooseFiles = files
        sourcePanel.allowsMultipleSelection = files
        sourcePanel.allowedContentTypes = files ? [UTType(filenameExtension: "docx") ?? .item] : []
        sourcePanel.prompt = files ? "Choose Files" : "Choose Folder"
        sourcePanel.message = files
            ? "Select one or more Word files (.docx). Hold Command to select multiple files."
            : "Choose the folder containing your daily Word reports."
        sourcePanel.validateVisibleColumns()
    }

    @objc private func chooseExport() {
        guard let source else { return }
        let fileName = ExportFileName(exportURL?.lastPathComponent ?? "\(source.outputName).xlsx")
        let label = NSTextField(labelWithString: "File Name")
        let row = NSStackView(views: [label, fileName.field])
        row.orientation = .horizontal
        row.spacing = 10
        row.translatesAutoresizingMaskIntoConstraints = false
        let accessory = NSView(frame: NSRect(x: 0, y: 0, width: 360, height: 48))
        accessory.addSubview(row)
        NSLayoutConstraint.activate([
            row.centerXAnchor.constraint(equalTo: accessory.centerXAnchor),
            row.centerYAnchor.constraint(equalTo: accessory.centerYAnchor),
            fileName.field.widthAnchor.constraint(equalToConstant: 260)
        ])

        let panel = NSOpenPanel()
        panel.canChooseDirectories = true
        panel.canChooseFiles = false
        panel.canCreateDirectories = true
        panel.directoryURL = exportURL?.deletingLastPathComponent() ?? source.directory
        panel.message = "Choose a folder and file name for the monthly Excel report."
        panel.prompt = "Choose Export Location"
        panel.accessoryView = accessory
        panel.isAccessoryViewDisclosed = true
        panel.delegate = fileName
        panel.beginSheetModal(for: window) { [weak self] response in
            guard response == .OK, let folder = panel.url, let self else { return }
            guard let output = try? fileName.output(in: folder), output != self.exportURL else { return }
            self.setExport(output)
        }
    }

    private func setExport(_ output: URL?) {
        exportURL = output
        exportLabel.isHidden = output == nil
        exportLabel.stringValue = output.map { "\($0.lastPathComponent) in \($0.deletingLastPathComponent().lastPathComponent)" } ?? ""
        exportLabel.toolTip = output?.path
        exportButton.title = output == nil ? "Choose Export Location…" : "Change…"
        exportButton.setAccessibilityLabel(output == nil ? "Choose Export Location" : "Change Export Location or File Name")
        compileButton.isEnabled = output != nil
        openButton.isEnabled = false
        workbook = nil
        statusRow.isHidden = true
        details.isHidden = true
        fitWindowToResults()
    }

    @objc private func createReport() {
        guard let source, let exportURL else { return }
        guard FileManager.default.fileExists(atPath: exportURL.path) else {
            runReport(source, output: exportURL)
            return
        }

        let folder = exportURL.deletingLastPathComponent()
        let base = exportURL.deletingPathExtension().lastPathComponent
        var number = 2
        var output: URL
        repeat {
            output = folder.appendingPathComponent("\(base)_\(number).\(exportURL.pathExtension)")
            number += 1
        } while FileManager.default.fileExists(atPath: output.path)

        let dialog = NSAlert()
        dialog.messageText = "A report already exists"
        dialog.informativeText = "Save the new report as \(output.lastPathComponent)?"
        dialog.addButton(withTitle: "Save as New File")
        dialog.addButton(withTitle: "Cancel").keyEquivalent = "\u{1b}"
        dialog.beginSheetModal(for: window) { [weak self] response in
            if response == .alertFirstButtonReturn {
                self?.runReport(source, output: output)
            }
        }
    }

    private func runReport(_ source: ReportSource, output: URL) {
        chooseButton.isEnabled = false
        exportButton.isEnabled = false
        compileButton.isEnabled = false
        openButton.isEnabled = false
        workbook = nil
        details.isHidden = true
        status.stringValue = "Creating your monthly Excel report…"
        status.toolTip = nil
        statusRow.isHidden = false
        progress.startAnimation(nil)
        fitWindowToResults()
        DispatchQueue.global(qos: .userInitiated).async { [weak self] in
            let result = compileReports(from: source, output: output)
            DispatchQueue.main.async { self?.showResult(result) }
        }
    }

    private func showResult(_ result: Result<Report, Error>) {
        progress.stopAnimation(nil)
        chooseButton.isEnabled = true
        exportButton.isEnabled = true
        compileButton.isEnabled = true

        switch result {
        case .success(let report):
            if let path = report.output {
                let url = URL(fileURLWithPath: path)
                workbook = url
                openButton.isEnabled = true
                status.stringValue = "Saved as \(url.lastPathComponent)."
                status.toolTip = path
            } else if report.filesFound == 0 && report.issues.isEmpty {
                status.stringValue = "This folder contains no Word reports (.docx)."
            } else {
                status.stringValue = "No articles were found to include in the report."
            }
            if let textView = details.documentView as? NSTextView {
                textView.string = report.issues.joined(separator: "\n\n")
                textView.scrollToBeginningOfDocument(nil)
            }
            details.isHidden = report.issues.isEmpty
        case .failure(let error):
            status.stringValue = error.localizedDescription
        }

        fitWindowToResults()
        NSAccessibility.post(element: status, notification: .valueChanged)
    }

    private func fitWindowToResults() {
        guard let content = window.contentView else { return }
        content.layoutSubtreeIfNeeded()
        let height = max(Self.minimumHeight, ceil(stack.fittingSize.height) + 54)
        window.contentMinSize.height = height
        if content.bounds.height < height {
            window.setContentSize(NSSize(width: content.bounds.width, height: height))
        }
    }

    @objc private func openExcelLocation() {
        guard let workbook else { return }
        guard FileManager.default.fileExists(atPath: workbook.path) else {
            self.workbook = nil
            openButton.isEnabled = false
            status.stringValue = "The Excel report could not be found at its saved location."
            fitWindowToResults()
            return
        }
        NSWorkspace.shared.activateFileViewerSelecting([workbook])
    }
}

let application = NSApplication.shared
private let delegate = AutoRayku()
application.delegate = delegate
application.setActivationPolicy(.regular)
application.run()
