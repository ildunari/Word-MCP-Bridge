import AppKit
import Foundation
import SwiftUI

struct BridgeLaunchSpec: Equatable {
    let command: String
    let args: [String]
    let currentDirectoryURL: URL?
    let environmentOverrides: [String: String]

    init(
        command: String,
        args: [String],
        currentDirectoryURL: URL?,
        environmentOverrides: [String: String] = [:]
    ) {
        self.command = command
        self.args = args
        self.currentDirectoryURL = currentDirectoryURL
        self.environmentOverrides = environmentOverrides
    }
}

@MainActor
final class BridgeController: NSObject, ObservableObject {
    nonisolated private static let bridgeAutoStartRetryInterval: TimeInterval = 10
    nonisolated private static let taskpaneAutoStartRetryInterval: TimeInterval = 10
    nonisolated private static let taskpaneAutoOpenRetryInterval: TimeInterval = 15

    @Published private(set) var snapshot: HelperSnapshot?
    @Published private(set) var setupState = HelperSetupState(
        wordInstallStatus: .unavailable,
        taskpaneServerReachable: false,
        taskpaneServerProcessRunning: false,
        taskpaneServerStarting: false,
        bridgeReachable: false,
        bridgeProcessRunning: false,
        bridgeStarting: false,
        wordAppRunning: false,
        connectedSessionCount: 0,
        assetAvailability: .unavailable,
        runtimeAvailability: .unavailable
    )
    @Published private(set) var isLoading = false
    @Published private(set) var isStarting = false
    @Published private(set) var isStopping = false
    @Published private(set) var lastError: String?
    @Published private(set) var isTaskpaneServerStarting = false
    @Published private(set) var taskpaneServerLastError: String?
    @Published private(set) var isWordAddinStarting = false
    @Published private(set) var wordAddinLastError: String?
    @Published private(set) var wordInstallStatus: WordInstallStatus = .unavailable
    @Published private(set) var isInstallingWordAddin = false
    @Published private(set) var isOpeningWordTaskpane = false
    @Published private(set) var wordInstallLastError: String?

    private var pollTask: Task<Void, Never>?
    private var bridgeProcess: Process?
    private var taskpaneServerProcess: Process?
    private var wordAddinProcess: Process?
    private var isTaskpaneServerReachable = false
    private var lastBridgeAutoStartAttemptAt: Date?
    private var lastTaskpaneAutoStartAttemptAt: Date?
    private var lastTaskpaneAutoOpenAttemptAt: Date?
    private var previousSnapshot: HelperSnapshot?
    private var previousBridgeReachable = false
    private lazy var session: URLSession = {
        URLSession(configuration: .ephemeral, delegate: self, delegateQueue: nil)
    }()

    let baseURL = URL(string: "https://localhost:4017")!
    let taskpaneBaseURL = URL(string: "https://localhost:3014")!

    var isBridgeRunning: Bool {
        setupState.bridgeReachable || setupState.bridgeProcessRunning || isStarting
    }

    var isWordAddinDevRunning: Bool {
        wordAddinProcess?.isRunning == true
    }

    var isWordRunning: Bool {
        !NSRunningApplication.runningApplications(withBundleIdentifier: "com.microsoft.Word").isEmpty
    }

    override init() {
        super.init()
        NotificationCenter.default.addObserver(
            forName: NSApplication.willTerminateNotification,
            object: nil,
            queue: .main
        ) { [weak self] _ in
            Task { @MainActor [weak self] in
                self?.stopTaskpaneServerOnQuit()
                self?.stopWordAddinProcessOnQuit()
            }
        }
    }

    deinit {
        pollTask?.cancel()
    }

    func startMonitoring() {
        guard pollTask == nil else { return }
        pollTask = Task { [weak self] in
            guard let self else { return }
            self.updateSetupState()
            await self.requestNotificationsIfNeeded()
            while !Task.isCancelled {
                self.autoStartTaskpaneServerIfNeeded()
                self.autoStartBridgeIfNeeded()
                await self.refresh(showLoading: false)
                await self.refreshTaskpaneServer()
                self.autoOpenTaskpaneIfNeeded()
                try? await Task.sleep(for: .seconds(3))
            }
        }
    }

    func refresh(showLoading: Bool = true) async {
        if showLoading {
            isLoading = true
        }

        defer {
            if showLoading {
                isLoading = false
            }
        }

        do {
            let response: BridgeServerStatusResponse = try await requestJSON(path: "/status")
            previousSnapshot = snapshot
            snapshot = HelperSnapshot(fetchedAt: Date(), status: response.status)
            lastError = nil
            updateSetupState()
            maybeNotifyOnStateTransition()
        } catch {
            previousSnapshot = snapshot
            snapshot = nil
            lastError = describe(error: error)
            updateSetupState()
            maybeNotifyOnStateTransition()
        }
    }

    func startBridge() {
        guard bridgeProcess == nil || bridgeProcess?.isRunning == false else { return }
        guard snapshot == nil else { return }
        let environment = launchEnvironment()
        let repoRoot = resolveRepoRoot()
        let certificateURLs: (certURL: URL, keyURL: URL)
        do {
            certificateURLs = try LocalhostCertificateService.ensureReady()
        } catch {
            lastError = "Could not prepare the helper's localhost certificate: \(error.localizedDescription)"
            updateSetupState()
            return
        }

        guard var launchSpec = Self.makeBridgeLaunchSpec(
            environment: environment,
            resourcesRoot: Bundle.main.resourceURL,
            repoRoot: repoRoot
        ) else {
            lastError = "Could not start the bridge because the helper could not find a packaged bridge runtime or a local developer checkout."
            return
        }
        launchSpec = BridgeLaunchSpec(
            command: launchSpec.command,
            args: launchSpec.args,
            currentDirectoryURL: launchSpec.currentDirectoryURL,
            environmentOverrides: launchSpec.environmentOverrides.merging([
                "OFFICE_BRIDGE_CERT": certificateURLs.certURL.path(),
                "OFFICE_BRIDGE_KEY": certificateURLs.keyURL.path(),
            ], uniquingKeysWith: { _, new in new })
        )

        isStarting = true
        lastError = nil

        let process = Process()
        process.currentDirectoryURL = launchSpec.currentDirectoryURL
        process.executableURL = URL(fileURLWithPath: launchSpec.command)
        process.arguments = launchSpec.args
        process.environment = environment.merging(launchSpec.environmentOverrides, uniquingKeysWith: { _, new in new })
        process.terminationHandler = { [weak self] process in
            Task { @MainActor [weak self] in
                self?.bridgeProcess = nil
                self?.isStarting = false
                if process.terminationStatus != 0 {
                    self?.lastError = self?.friendlyBridgeExitMessage(status: process.terminationStatus)
                }
                self?.updateSetupState()
            }
        }

        let output = Pipe()
        process.standardOutput = output
        process.standardError = output

        do {
            try process.run()
            bridgeProcess = process
            Task { @MainActor [weak self] in
                try? await Task.sleep(for: .seconds(2))
                self?.isStarting = false
                await self?.refresh(showLoading: false)
                if self?.bridgeProcess?.isRunning == true, self?.snapshot == nil, self?.lastError == nil {
                    self?.lastError = "The bridge process started, but the local status endpoint is not reachable yet."
                }
                self?.updateSetupState()
            }
        } catch {
            isStarting = false
            lastError = "Failed to start bridge: \(error.localizedDescription)"
            updateSetupState()
        }
    }

    func stopBridge() {
        guard !isStopping else { return }
        isStopping = true

        Task {
            defer { isStopping = false }
            do {
                var request = URLRequest(url: baseURL.appending(path: "shutdown"))
                request.httpMethod = "POST"
                if let authToken = bridgeAuthToken() {
                    request.setValue(authToken, forHTTPHeaderField: "X-Office-Bridge-Token")
                }
                let (_, response) = try await session.data(for: request)
                if let http = response as? HTTPURLResponse, !(200 ..< 300).contains(http.statusCode) {
                    throw URLError(.badServerResponse)
                }
                try? await Task.sleep(for: .seconds(1))
                await refresh(showLoading: false)
            } catch {
                lastError = "Failed to stop bridge: \(error.localizedDescription)"
            }
        }
    }

    func copyMcpConfig() {
        let block = Self.makeMcpConfigSnippet(
            environment: launchEnvironment(),
            resourcesRoot: Bundle.main.resourceURL,
            repoRoot: resolveRepoRoot(),
            bridgeURL: "https://localhost:4017"
        )
        NSPasteboard.general.clearContents()
        NSPasteboard.general.setString(block, forType: .string)
    }

    func openRepoReadme() {
        if let setupGuideURL = resolvedAssetAvailability().setupGuideURL {
            NSWorkspace.shared.open(setupGuideURL)
            return
        }
        guard let repoRoot = resolveRepoRoot() else { return }
        NSWorkspace.shared.open(repoRoot.appending(path: "README.md"))
    }

    func openManifestFolder() {
        if let productionManifestURL = resolvedAssetAvailability().productionManifestURL {
            NSWorkspace.shared.activateFileViewerSelecting([productionManifestURL])
            return
        }
        guard let repoRoot = resolveRepoRoot() else { return }
        NSWorkspace.shared.open(repoRoot.appending(path: "packages/word-addin"))
    }

    func openWord() {
        if let wordURL = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Word") {
            NSWorkspace.shared.openApplication(at: wordURL, configuration: NSWorkspace.OpenConfiguration())
            return
        }
        lastError = "Microsoft Word is not installed or could not be found."
    }

    func restartWordNow() {
        Task { @MainActor [weak self] in
            guard let self else { return }
            self.wordInstallLastError = nil
            do {
                try await self.restartWordApplication()
                self.updateSetupState()
            } catch {
                self.wordInstallLastError = error.localizedDescription
                self.updateSetupState()
            }
        }
    }

    func openProductionManifest() {
        guard let productionManifestURL = resolvedAssetAvailability().productionManifestURL else {
            lastError = "The local production manifest is not available in the app bundle or repo."
            return
        }
        NSWorkspace.shared.activateFileViewerSelecting([productionManifestURL])
    }

    func openDevelopmentManifest() {
        guard let developmentManifestURL = resolvedAssetAvailability().developmentManifestURL else {
            lastError = "The local development manifest is not available in the app bundle or repo."
            return
        }
        NSWorkspace.shared.activateFileViewerSelecting([developmentManifestURL])
    }

    func openSetupGuide() {
        guard let setupGuideURL = resolvedAssetAvailability().setupGuideURL else {
            lastError = "The setup guide is not available in the app bundle or repo."
            return
        }
        NSWorkspace.shared.open(setupGuideURL)
    }

    func installInWord() {
        runWordInstallWorkflow(forceReinstall: false, shouldOpenTaskpaneAfterInstall: true)
    }

    func reinstallInWord() {
        runWordInstallWorkflow(forceReinstall: true, shouldOpenTaskpaneAfterInstall: true)
    }

    func repairWordInstall() {
        runWordInstallWorkflow(forceReinstall: true, shouldOpenTaskpaneAfterInstall: true)
    }

    func openWordMcpBridge() {
        Task { @MainActor [weak self] in
            guard let self else { return }
            self.isOpeningWordTaskpane = true
            defer {
                self.isOpeningWordTaskpane = false
            }

            self.wordInstallLastError = nil
            do {
                try await self.ensureProductionRuntimeReady()
                let currentStatus = self.currentWordInstallStatus()
                if !currentStatus.isInstalledCurrent {
                    let installResult = try WordInstallService.installBundledManifest(
                        bundledManifestURL: currentStatus.bundledManifestURL ?? self.resolvedAssetAvailability().productionManifestURL,
                        wordIsRunning: self.isWordRunning
                    )
                    self.wordInstallStatus = installResult.status
                }

                if self.wordInstallStatus.requiresWordRestart {
                    self.wordInstallLastError = "The add-in was refreshed while Word was open. Use Restart Word Now, then click Open Word MCP Bridge again."
                    self.updateSetupState()
                    return
                }

                try await self.ensureWordRunning()
                try await self.launchTaskpane()
            } catch {
                self.wordInstallLastError = error.localizedDescription
                self.updateSetupState()
            }
        }
    }

    func completeOnboarding() {
        UserDefaults.standard.set(true, forKey: HelperPreferences.hasCompletedOnboardingKey)
        UserDefaults.standard.set(false, forKey: HelperPreferences.dismissSetupBannerKey)
    }

    func resetOnboarding() {
        UserDefaults.standard.set(false, forKey: HelperPreferences.hasCompletedOnboardingKey)
        UserDefaults.standard.set(false, forKey: HelperPreferences.dismissSetupBannerKey)
    }

    func startWordAddinDevSession() {
        guard wordAddinProcess?.isRunning != true else { return }
        guard let repoRoot = resolveRepoRoot() else {
            wordAddinLastError = "Could not locate the Word-MCP-Bridge repo root. Set WORD_MCP_BRIDGE_REPO_ROOT or clone the repo under ~/LocalDev/Word-MCP-Bridge."
            return
        }
        let wordAddinDir = repoRoot.appending(path: "packages/word-addin")
        let manifestPath = wordAddinDir.appending(path: "manifest.xml")
        guard FileManager.default.fileExists(atPath: manifestPath.path()) else {
            wordAddinLastError = "Could not find packages/word-addin/manifest.xml in the repo."
            return
        }

        isWordAddinStarting = true
        wordAddinLastError = nil

        let process = Process()
        process.currentDirectoryURL = wordAddinDir
        process.executableURL = URL(fileURLWithPath: "/usr/bin/env")
        process.arguments = ["pnpm", "exec", "office-addin-debugging", "start", "manifest.xml"]
        process.environment = launchEnvironment()

        let stderrPipe = Pipe()
        if let nullOut = try? FileHandle(forWritingTo: URL(fileURLWithPath: "/dev/null")) {
            process.standardOutput = nullOut
        }
        process.standardError = stderrPipe

        process.terminationHandler = { [weak self] proc in
            Task { @MainActor [weak self] in
                self?.wordAddinProcess = nil
                self?.isWordAddinStarting = false
                if proc.terminationStatus != 0 {
                    let data = stderrPipe.fileHandleForReading.readDataToEndOfFile()
                    let text = String(data: data, encoding: .utf8)?
                        .trimmingCharacters(in: .whitespacesAndNewlines) ?? ""
                    let detail = text.isEmpty ? "exit code \(proc.terminationStatus)" : text
                    self?.wordAddinLastError = "Word dev add-in exited: \(detail)"
                }
                self?.updateSetupState()
            }
        }

        do {
            try process.run()
            wordAddinProcess = process
            Task { @MainActor [weak self] in
                try? await Task.sleep(for: .seconds(1.5))
                self?.isWordAddinStarting = false
                self?.updateSetupState()
            }
        } catch {
            isWordAddinStarting = false
            wordAddinLastError = "Failed to start Word dev add-in: \(error.localizedDescription)"
            updateSetupState()
        }
    }

    func stopWordAddinDevSession() {
        wordAddinLastError = nil
        if let proc = wordAddinProcess, proc.isRunning {
            proc.terminate()
        }
        wordAddinProcess = nil
        isWordAddinStarting = false

        guard let repoRoot = resolveRepoRoot() else {
            updateSetupState()
            return
        }
        let wordAddinDir = repoRoot.appending(path: "packages/word-addin")
        let manifestPath = wordAddinDir.appending(path: "manifest.xml")
        guard FileManager.default.fileExists(atPath: manifestPath.path()) else {
            updateSetupState()
            return
        }

        let stopProcess = Process()
        stopProcess.executableURL = URL(fileURLWithPath: "/usr/bin/env")
        stopProcess.arguments = ["pnpm", "exec", "office-addin-debugging", "stop", "manifest.xml"]
        stopProcess.currentDirectoryURL = wordAddinDir
        stopProcess.environment = launchEnvironment()
        let stderrPipe = Pipe()
        if let nullOut = try? FileHandle(forWritingTo: URL(fileURLWithPath: "/dev/null")) {
            stopProcess.standardOutput = nullOut
        }
        stopProcess.standardError = stderrPipe
        stopProcess.terminationHandler = { [weak self] proc in
            Task { @MainActor [weak self] in
                if proc.terminationStatus != 0 {
                    let data = stderrPipe.fileHandleForReading.readDataToEndOfFile()
                    let text = String(data: data, encoding: .utf8)?
                        .trimmingCharacters(in: .whitespacesAndNewlines) ?? ""
                    let detail = text.isEmpty ? "exit code \(proc.terminationStatus)" : text
                    self?.wordAddinLastError = "Word dev add-in stop exited: \(detail)"
                }
                self?.updateSetupState()
            }
        }

        do {
            try stopProcess.run()
        } catch {
            wordAddinLastError = "Could not run office-addin-debugging stop: \(error.localizedDescription)"
            updateSetupState()
        }
    }

    private func stopWordAddinProcessOnQuit() {
        if let proc = wordAddinProcess, proc.isRunning {
            proc.terminate()
        }
        wordAddinProcess = nil
    }

    func startTaskpaneServer() {
        guard taskpaneServerProcess?.isRunning != true else { return }
        let resourcesRoot = Bundle.main.resourceURL
        guard resolvedTaskpaneAssetRoot(resourcesRoot: resourcesRoot) != nil else {
            taskpaneServerLastError = "Could not find packaged taskpane assets. Rebuild the helper bundle so it includes the local taskpane files."
            isTaskpaneServerReachable = false
            updateSetupState()
            return
        }
        let certs: (certURL: URL, keyURL: URL)
        do {
            certs = try LocalhostCertificateService.ensureReady()
        } catch {
            taskpaneServerLastError = "Could not prepare the helper's localhost HTTPS certificate: \(error.localizedDescription)"
            isTaskpaneServerReachable = false
            updateSetupState()
            return
        }
        guard let spec = Self.makeTaskpaneServerLaunchSpec(
            environment: launchEnvironment(),
            resourcesRoot: resourcesRoot,
            repoRoot: resolveRepoRoot(),
            port: 3014,
            certURL: certs.certURL,
            keyURL: certs.keyURL
        ) else {
            taskpaneServerLastError = "Could not start the local taskpane server. The helper could not find its bundled server script."
            isTaskpaneServerReachable = false
            updateSetupState()
            return
        }

        isTaskpaneServerStarting = true
        taskpaneServerLastError = nil

        let process = Process()
        process.currentDirectoryURL = spec.currentDirectoryURL
        process.executableURL = URL(fileURLWithPath: spec.command)
        process.arguments = spec.args
        process.environment = launchEnvironment()

        let stderrPipe = Pipe()
        if let nullOut = try? FileHandle(forWritingTo: URL(fileURLWithPath: "/dev/null")) {
            process.standardOutput = nullOut
        }
        process.standardError = stderrPipe

        process.terminationHandler = { [weak self] proc in
            Task { @MainActor [weak self] in
                self?.taskpaneServerProcess = nil
                self?.isTaskpaneServerStarting = false
                self?.isTaskpaneServerReachable = false
                if proc.terminationStatus != 0 {
                    let data = stderrPipe.fileHandleForReading.readDataToEndOfFile()
                    let text = String(data: data, encoding: .utf8)?
                        .trimmingCharacters(in: .whitespacesAndNewlines) ?? ""
                    let detail = text.isEmpty ? "exit code \(proc.terminationStatus)" : text
                    self?.taskpaneServerLastError = "Local taskpane server exited: \(detail)"
                }
                self?.updateSetupState()
            }
        }

        do {
            try process.run()
            taskpaneServerProcess = process
            Task { @MainActor [weak self] in
                try? await Task.sleep(for: .seconds(1))
                self?.isTaskpaneServerStarting = false
                await self?.refreshTaskpaneServer()
                self?.updateSetupState()
            }
        } catch {
            isTaskpaneServerStarting = false
            taskpaneServerLastError = "Failed to start the local taskpane server: \(error.localizedDescription)"
            isTaskpaneServerReachable = false
            updateSetupState()
        }
    }

    func stopTaskpaneServer() {
        taskpaneServerLastError = nil
        if let proc = taskpaneServerProcess, proc.isRunning {
            proc.terminate()
        }
        taskpaneServerProcess = nil
        isTaskpaneServerStarting = false
        isTaskpaneServerReachable = false
        updateSetupState()
    }

    private func stopTaskpaneServerOnQuit() {
        if let proc = taskpaneServerProcess, proc.isRunning {
            proc.terminate()
        }
        taskpaneServerProcess = nil
        isTaskpaneServerReachable = false
    }

    private func refreshTaskpaneServer() async {
        do {
            var request = URLRequest(url: taskpaneBaseURL.appending(path: "healthz"))
            request.timeoutInterval = 2
            let (_, response) = try await session.data(for: request)
            if let http = response as? HTTPURLResponse, (200 ..< 300).contains(http.statusCode) {
                taskpaneServerLastError = nil
                isTaskpaneServerReachable = true
            } else {
                taskpaneServerLastError = "The helper's local taskpane server responded unexpectedly."
                isTaskpaneServerReachable = false
            }
        } catch {
            isTaskpaneServerReachable = false
            if taskpaneServerProcess?.isRunning == true || isTaskpaneServerStarting {
                taskpaneServerLastError = "Could not connect to the helper's local taskpane server."
            }
        }
        updateSetupState()
    }

    private func requestJSON<T: Decodable>(path: String) async throws -> T {
        let url = baseURL.appending(path: path)
        let (data, response) = try await session.data(from: url)
        guard let http = response as? HTTPURLResponse, (200 ..< 300).contains(http.statusCode) else {
            throw URLError(.badServerResponse)
        }
        return try JSONDecoder().decode(T.self, from: data)
    }

    private func resolveRepoRoot() -> URL? {
        if let configured = ProcessInfo.processInfo.environment["WORD_MCP_BRIDGE_REPO_ROOT"] {
            let url = URL(fileURLWithPath: configured, isDirectory: true)
            if isWordMCPBridgeRepo(url) {
                return url
            }
        }

        let home = FileManager.default.homeDirectoryForCurrentUser
        let homeCandidates = [
            Self.appendingRelativePath("LocalDev/Word-MCP-Bridge", to: home),
            Self.appendingRelativePath("Code/Word-MCP-Bridge", to: home),
            Self.appendingRelativePath("Developer/Word-MCP-Bridge", to: home),
            Self.appendingRelativePath("Projects/Word-MCP-Bridge", to: home),
            Self.appendingRelativePath("src/Word-MCP-Bridge", to: home),
        ]
        for candidate in homeCandidates where isWordMCPBridgeRepo(candidate) {
            return candidate
        }

        var current = URL(fileURLWithPath: FileManager.default.currentDirectoryPath, isDirectory: true)
        for _ in 0 ..< 8 {
            if isWordMCPBridgeRepo(current) {
                return current
            }
            current.deleteLastPathComponent()
        }
        return nil
    }

    private func isWordMCPBridgeRepo(_ directory: URL) -> Bool {
        let packageJSON = Self.appendingRelativePath("package.json", to: directory)
        guard let data = try? Data(contentsOf: packageJSON),
              let text = String(data: data, encoding: .utf8) else {
            return false
        }
        return text.contains("\"name\": \"word-mcp-bridge\"")
    }

    private func launchEnvironment() -> [String: String] {
        var env = ProcessInfo.processInfo.environment
        let home = NSHomeDirectory()
        let extraPaths = [
            "/opt/homebrew/bin",
            "/usr/local/bin",
            "\(home)/.volta/bin",
            "\(home)/.local/share/pnpm",
        ]
        let existing = env["PATH"] ?? ""
        var segments: [String] = []
        var seen = Set<String>()
        for segment in extraPaths + existing.split(separator: ":").map(String.init) {
            if !segment.isEmpty, !seen.contains(segment) {
                seen.insert(segment)
                segments.append(segment)
            }
        }
        env["PATH"] = segments.joined(separator: ":")
        return env
    }

    private func autoStartBridgeIfNeeded() {
        guard Self.shouldAutoStartBridge(
            autoStartPreferenceValue: UserDefaults.standard.object(
                forKey: HelperPreferences.autoStartBridgeOnLaunchKey
            ),
            bridgeReachable: setupState.bridgeReachable,
            bridgeProcessRunning: bridgeProcess?.isRunning == true,
            bridgeStarting: isStarting,
            lastAttemptAt: lastBridgeAutoStartAttemptAt,
            now: Date()
        ) else {
            return
        }
        lastBridgeAutoStartAttemptAt = Date()
        startBridge()
    }

    nonisolated static func shouldAutoStartBridge(
        autoStartPreferenceValue: Any?,
        bridgeReachable: Bool,
        bridgeProcessRunning: Bool,
        bridgeStarting: Bool,
        lastAttemptAt: Date?,
        now: Date,
        retryInterval: TimeInterval = bridgeAutoStartRetryInterval
    ) -> Bool {
        let autoStartEnabled: Bool
        if let value = autoStartPreferenceValue as? Bool {
            autoStartEnabled = value
        } else {
            autoStartEnabled = true
        }

        guard autoStartEnabled else { return false }
        guard !bridgeReachable, !bridgeProcessRunning, !bridgeStarting else { return false }

        if let lastAttemptAt, now.timeIntervalSince(lastAttemptAt) < retryInterval {
            return false
        }

        return true
    }

    private func autoStartTaskpaneServerIfNeeded() {
        guard Self.shouldAutoStartTaskpaneServer(
            taskpaneReachable: isTaskpaneServerReachable,
            taskpaneProcessRunning: taskpaneServerProcess?.isRunning == true,
            taskpaneStarting: isTaskpaneServerStarting,
            lastAttemptAt: lastTaskpaneAutoStartAttemptAt,
            now: Date()
        ) else {
            return
        }
        lastTaskpaneAutoStartAttemptAt = Date()
        startTaskpaneServer()
    }

    private func autoOpenTaskpaneIfNeeded() {
        guard Self.shouldAutoOpenTaskpane(
            autoOpenPreferenceValue: UserDefaults.standard.object(
                forKey: HelperPreferences.autoOpenWordTaskpaneOnWordLaunchKey
            ),
            installReady: wordInstallStatus.isInstalledCurrent,
            certificateReady: setupState.runtimeAvailability.hasLocalhostCertificate,
            taskpaneLauncherReady: setupState.runtimeAvailability.hasTaskpaneLauncher,
            taskpaneReachable: isTaskpaneServerReachable,
            bridgeReachable: snapshot != nil,
            wordRunning: isWordRunning,
            hasWordSession: setupState.hasWordSession,
            isOpeningTaskpane: isOpeningWordTaskpane || isInstallingWordAddin,
            restartRequired: wordInstallStatus.requiresWordRestart,
            lastAttemptAt: lastTaskpaneAutoOpenAttemptAt,
            now: Date()
        ) else {
            return
        }
        lastTaskpaneAutoOpenAttemptAt = Date()
        openWordMcpBridge()
    }

    nonisolated static func shouldAutoStartTaskpaneServer(
        taskpaneReachable: Bool,
        taskpaneProcessRunning: Bool,
        taskpaneStarting: Bool,
        lastAttemptAt: Date?,
        now: Date,
        retryInterval: TimeInterval = taskpaneAutoStartRetryInterval
    ) -> Bool {
        guard !taskpaneReachable, !taskpaneProcessRunning, !taskpaneStarting else { return false }

        if let lastAttemptAt, now.timeIntervalSince(lastAttemptAt) < retryInterval {
            return false
        }

        return true
    }

    nonisolated static func shouldAutoOpenTaskpane(
        autoOpenPreferenceValue: Any?,
        installReady: Bool,
        certificateReady: Bool,
        taskpaneLauncherReady: Bool,
        taskpaneReachable: Bool,
        bridgeReachable: Bool,
        wordRunning: Bool,
        hasWordSession: Bool,
        isOpeningTaskpane: Bool,
        restartRequired: Bool,
        lastAttemptAt: Date?,
        now: Date,
        retryInterval: TimeInterval = taskpaneAutoOpenRetryInterval
    ) -> Bool {
        let autoOpenEnabled = (autoOpenPreferenceValue as? Bool) ?? true
        guard autoOpenEnabled else { return false }
        guard installReady, certificateReady, taskpaneLauncherReady, taskpaneReachable, bridgeReachable, wordRunning else { return false }
        guard !hasWordSession, !isOpeningTaskpane, !restartRequired else { return false }
        if let lastAttemptAt, now.timeIntervalSince(lastAttemptAt) < retryInterval {
            return false
        }
        return true
    }

    private func resolvedAssetAvailability() -> HelperAssetAvailability {
        HelperAssetAvailability(
            productionManifestURL: resolvedAssetURL(
                bundledPath: "setup/manifest.prod.xml",
                repoRelativePath: "packages/word-addin/manifest.prod.xml"
            ),
            developmentManifestURL: resolvedAssetURL(
                bundledPath: "setup/manifest.xml",
                repoRelativePath: "packages/word-addin/manifest.xml"
            ),
            setupGuideURL: resolvedAssetURL(
                bundledPath: "setup/SETUP-GUIDE.md",
                repoRelativePath: "apps/mac-helper/SETUP-GUIDE.md"
            )
        )
    }

    private func resolvedRuntimeAvailability() -> HelperRuntimeAvailability {
        let resourcesRoot = Bundle.main.resourceURL
        let repoRoot = resolveRepoRoot()
        let repoBridgeURL = repoRoot.flatMap { Self.repoBridgeScriptURL(repoRoot: $0) }
        let repoTaskpaneServerURL = repoRoot.map {
            Self.appendingRelativePath("apps/mac-helper/Scripts/serve_taskpane.mjs", to: $0)
        }.flatMap { FileManager.default.fileExists(atPath: $0.path()) ? $0 : nil }
        let repoTaskpaneLauncherURL = repoRoot.map {
            Self.appendingRelativePath("scripts/bridge/launch-word-taskpane.sh", to: $0)
        }.flatMap { FileManager.default.fileExists(atPath: $0.path()) ? $0 : nil }
        let nodePath = Self.findExecutable(named: "node", environment: launchEnvironment())
        let certificateURLs = resolvedLocalhostCertificateURLs()
        return HelperRuntimeAvailability(
            bundledBridgeExecutableURL: Self.resolvedBundledBridgeExecutableURL(resourcesRoot: resourcesRoot) ?? repoBridgeURL,
            bundledTaskpaneServerScriptURL: Self.resolvedBundledTaskpaneServerScriptURL(resourcesRoot: resourcesRoot) ?? repoTaskpaneServerURL,
            bundledTaskpaneLauncherURL: Self.resolvedBundledTaskpaneLauncherURL(resourcesRoot: resourcesRoot) ?? repoTaskpaneLauncherURL,
            bundledNodeURL: Self.resolvedBundledNodeURL(resourcesRoot: resourcesRoot) ?? nodePath.map { URL(fileURLWithPath: $0) },
            certificateURL: certificateURLs?.certURL,
            keyURL: certificateURLs?.keyURL,
            certificateExpirationDate: certificateURLs.flatMap { LocalhostCertificateService.certificateExpirationDate(at: $0.certURL) },
            accessibilityTrusted: AXIsProcessTrusted()
        )
    }

    private func resolvedAssetURL(bundledPath: String, repoRelativePath: String) -> URL? {
        if let resourceRoot = Bundle.main.resourceURL {
            let resourceURL = Self.appendingRelativePath(bundledPath, to: resourceRoot)
            if FileManager.default.fileExists(atPath: resourceURL.path()) {
                return resourceURL
            }
        }

        if let repoRoot = resolveRepoRoot() {
            let repoURL = Self.appendingRelativePath(repoRelativePath, to: repoRoot)
            if FileManager.default.fileExists(atPath: repoURL.path()) {
                return repoURL
            }
        }

        return nil
    }

    private func resolvedTaskpaneAssetRoot(resourcesRoot: URL?) -> URL? {
        if let resourcesRoot {
            let bundled = Self.appendingRelativePath("taskpane-dist", to: resourcesRoot)
            if FileManager.default.fileExists(atPath: bundled.appending(path: "taskpane.html").path()) {
                return bundled
            }
        }

        if let repoRoot = resolveRepoRoot() {
            let repoDist = Self.appendingRelativePath("packages/word-addin/dist", to: repoRoot)
            if FileManager.default.fileExists(atPath: repoDist.appending(path: "taskpane.html").path()) {
                return repoDist
            }
        }

        return nil
    }

    private func resolvedLocalhostCertificateURLs() -> (certURL: URL, keyURL: URL)? {
        LocalhostCertificateService.resolveExistingCertificateURLs()
    }

    nonisolated static func appendingRelativePath(_ relativePath: String, to baseURL: URL) -> URL {
        relativePath
            .split(separator: "/", omittingEmptySubsequences: true)
            .reduce(baseURL) { partialURL, component in
                partialURL.appendingPathComponent(String(component), isDirectory: false)
            }
    }

    nonisolated static func makeBridgeLaunchSpec(
        environment: [String: String],
        resourcesRoot: URL?,
        repoRoot: URL?
    ) -> BridgeLaunchSpec? {
        if let bundledExecutable = resolvedBundledBridgeExecutableURL(resourcesRoot: resourcesRoot) {
            return BridgeLaunchSpec(
                command: bundledExecutable.path,
                args: ["serve"],
                currentDirectoryURL: resourcesRoot
            )
        }

        if let repoRoot, let bridgeScriptURL = repoBridgeScriptURL(repoRoot: repoRoot) {
            return BridgeLaunchSpec(
                command: "/usr/bin/env",
                args: ["node", bridgeScriptURL.path(), "serve"],
                currentDirectoryURL: repoRoot
            )
        }

        if let officeBridgePath = findExecutable(named: "office-bridge", environment: environment) {
            return BridgeLaunchSpec(
                command: officeBridgePath,
                args: ["serve"],
                currentDirectoryURL: nil
            )
        }

        if let repoRoot {
            return BridgeLaunchSpec(
                command: "/usr/bin/env",
                args: ["pnpm", "bridge:serve"],
                currentDirectoryURL: repoRoot
            )
        }

        return nil
    }

    nonisolated static func makeTaskpaneServerLaunchSpec(
        environment: [String: String],
        resourcesRoot: URL?,
        repoRoot: URL?,
        port: Int,
        certURL: URL,
        keyURL: URL
    ) -> BridgeLaunchSpec? {
        let bundledNode = resolvedBundledNodeURL(resourcesRoot: resourcesRoot)
        let bundledScript = resourcesRoot.map { appendingRelativePath("taskpane/serve_taskpane.mjs", to: $0) }
        let bundledAssets = resourcesRoot.map { appendingRelativePath("taskpane-dist", to: $0) }

        if let nodeURL = bundledNode,
           let scriptURL = bundledScript,
           let assetRoot = bundledAssets,
           FileManager.default.isExecutableFile(atPath: nodeURL.path()),
           FileManager.default.fileExists(atPath: scriptURL.path()),
           FileManager.default.fileExists(atPath: assetRoot.appending(path: "taskpane.html").path()) {
            return BridgeLaunchSpec(
                command: nodeURL.path,
                args: [
                    scriptURL.path,
                    "--root",
                    assetRoot.path,
                    "--port",
                    "\(port)",
                    "--cert",
                    certURL.path,
                    "--key",
                    keyURL.path,
                ],
                currentDirectoryURL: resourcesRoot
            )
        }

        if let repoRoot {
            let scriptURL = appendingRelativePath("apps/mac-helper/Scripts/serve_taskpane.mjs", to: repoRoot)
            let assetRoot = appendingRelativePath("packages/word-addin/dist", to: repoRoot)
            if let nodePath = findExecutable(named: "node", environment: environment),
               FileManager.default.fileExists(atPath: scriptURL.path()),
               FileManager.default.fileExists(atPath: assetRoot.appending(path: "taskpane.html").path()) {
                return BridgeLaunchSpec(
                    command: nodePath,
                    args: [
                        scriptURL.path,
                        "--root",
                        assetRoot.path,
                        "--port",
                        "\(port)",
                        "--cert",
                        certURL.path,
                        "--key",
                        keyURL.path,
                    ],
                    currentDirectoryURL: repoRoot
                )
            }
        }

        return nil
    }

    nonisolated static func makeTaskpaneLauncherSpec(
        resourcesRoot: URL?,
        repoRoot: URL?,
        bridgeURL: String,
        timeoutSeconds: Int
    ) -> BridgeLaunchSpec? {
        if let bundledLauncher = resolvedBundledTaskpaneLauncherURL(resourcesRoot: resourcesRoot),
           FileManager.default.isExecutableFile(atPath: bundledLauncher.path()) {
            return BridgeLaunchSpec(
                command: bundledLauncher.path,
                args: ["--mode", "open"],
                currentDirectoryURL: resourcesRoot
            )
        }

        if let repoRoot {
            let scriptURL = appendingRelativePath("scripts/bridge/launch-word-taskpane.sh", to: repoRoot)
            if FileManager.default.fileExists(atPath: scriptURL.path()) {
                return BridgeLaunchSpec(
                    command: "/bin/bash",
                    args: [
                        scriptURL.path,
                        "--mode",
                        "open",
                        "--bridge-url",
                        bridgeURL,
                        "--timeout",
                        "\(timeoutSeconds)",
                    ],
                    currentDirectoryURL: repoRoot
                )
            }
        }

        return nil
    }

    nonisolated static func makeMcpConfigSnippet(
        environment: [String: String],
        resourcesRoot: URL?,
        repoRoot: URL?,
        bridgeURL: String
    ) -> String {
        let launchSpec = makeMcpLaunchSpec(
            environment: environment,
            resourcesRoot: resourcesRoot,
            repoRoot: repoRoot,
            bridgeURL: bridgeURL
        )

        let argsJSON = launchSpec.args
            .map { "\"\($0.replacingOccurrences(of: "\\", with: "\\\\").replacingOccurrences(of: "\"", with: "\\\""))\"" }
            .joined(separator: ", ")

        return """
        {
          "mcpServers": {
            "word-mcp-bridge": {
              "command": "\(launchSpec.command)",
              "args": [\(argsJSON)]
            }
          }
        }
        """
    }

    nonisolated static func makeMcpLaunchSpec(
        environment: [String: String],
        resourcesRoot: URL?,
        repoRoot: URL?,
        bridgeURL: String
    ) -> BridgeLaunchSpec {
        if let bundledExecutable = resolvedBundledBridgeExecutableURL(resourcesRoot: resourcesRoot) {
            return BridgeLaunchSpec(
                command: bundledExecutable.path,
                args: ["mcp-serve", "--url", bridgeURL],
                currentDirectoryURL: resourcesRoot
            )
        }

        if let repoRoot, let bridgeScriptURL = repoBridgeScriptURL(repoRoot: repoRoot) {
            return BridgeLaunchSpec(
                command: "/usr/bin/env",
                args: ["node", bridgeScriptURL.path(), "mcp-serve", "--url", bridgeURL],
                currentDirectoryURL: repoRoot
            )
        }

        if let officeBridgePath = findExecutable(named: "office-bridge", environment: environment) {
            return BridgeLaunchSpec(
                command: officeBridgePath,
                args: ["mcp-serve", "--url", bridgeURL],
                currentDirectoryURL: nil
            )
        }

        return BridgeLaunchSpec(
            command: "office-bridge",
            args: ["mcp-serve", "--url", bridgeURL],
            currentDirectoryURL: nil
        )
    }

    private nonisolated static func repoBridgeScriptURL(repoRoot: URL) -> URL? {
        let scriptURL = appendingRelativePath("packages/bridge/bin/office-bridge.js", to: repoRoot)
        return FileManager.default.fileExists(atPath: scriptURL.path()) ? scriptURL : nil
    }

    private nonisolated static func resolvedBundledBridgeExecutableURL(resourcesRoot: URL?) -> URL? {
        guard let resourcesRoot else { return nil }
        let executableURL = appendingRelativePath("runtime/bin/office-bridge", to: resourcesRoot)
        return FileManager.default.fileExists(atPath: executableURL.path()) ? executableURL : nil
    }

    private nonisolated static func resolvedBundledNodeURL(resourcesRoot: URL?) -> URL? {
        guard let resourcesRoot else { return nil }
        let nodeURL = appendingRelativePath("runtime/node/bin/node", to: resourcesRoot)
        return FileManager.default.fileExists(atPath: nodeURL.path()) ? nodeURL : nil
    }

    private nonisolated static func resolvedBundledTaskpaneServerScriptURL(resourcesRoot: URL?) -> URL? {
        guard let resourcesRoot else { return nil }
        let scriptURL = appendingRelativePath("taskpane/serve_taskpane.mjs", to: resourcesRoot)
        return FileManager.default.fileExists(atPath: scriptURL.path()) ? scriptURL : nil
    }

    private nonisolated static func resolvedBundledTaskpaneLauncherURL(resourcesRoot: URL?) -> URL? {
        guard let resourcesRoot else { return nil }
        let launcherURL = appendingRelativePath("runtime/bin/word-mcp-bridge-word-launcher", to: resourcesRoot)
        return FileManager.default.fileExists(atPath: launcherURL.path()) ? launcherURL : nil
    }

    private nonisolated static func findExecutable(named executable: String, environment: [String: String]) -> String? {
        let searchPath = environment["PATH"] ?? ProcessInfo.processInfo.environment["PATH"] ?? ""
        for pathEntry in searchPath.split(separator: ":") {
            let candidate = URL(fileURLWithPath: String(pathEntry), isDirectory: true)
                .appendingPathComponent(executable, isDirectory: false)
            if FileManager.default.isExecutableFile(atPath: candidate.path()) {
                return candidate.path()
            }
        }
        return nil
    }

    private func updateSetupState() {
        let assetAvailability = resolvedAssetAvailability()
        let runtimeAvailability = resolvedRuntimeAvailability()
        let installStatus = currentWordInstallStatus(assetAvailability: assetAvailability)
        wordInstallStatus = installStatus
        setupState = HelperSetupState(
            wordInstallStatus: installStatus,
            taskpaneServerReachable: isTaskpaneServerReachable,
            taskpaneServerProcessRunning: taskpaneServerProcess?.isRunning == true,
            taskpaneServerStarting: isTaskpaneServerStarting,
            bridgeReachable: snapshot != nil,
            bridgeProcessRunning: bridgeProcess?.isRunning == true,
            bridgeStarting: isStarting,
            wordAppRunning: isWordRunning,
            connectedSessionCount: snapshot?.status.sessionCount ?? 0,
            assetAvailability: assetAvailability,
            runtimeAvailability: runtimeAvailability
        )
    }

    private func currentWordInstallStatus(assetAvailability: HelperAssetAvailability? = nil) -> WordInstallStatus {
        WordInstallService.evaluateInstallStatus(
            bundledManifestURL: (assetAvailability ?? resolvedAssetAvailability()).productionManifestURL,
            wordIsRunning: isWordRunning
        )
    }

    private func runWordInstallWorkflow(forceReinstall: Bool, shouldOpenTaskpaneAfterInstall: Bool) {
        Task { @MainActor [weak self] in
            guard let self else { return }
            self.isInstallingWordAddin = true
            defer {
                self.isInstallingWordAddin = false
            }

            self.wordInstallLastError = nil
            do {
                try await self.ensureProductionRuntimeReady()
                let existingStatus = self.currentWordInstallStatus()

                if forceReinstall || !existingStatus.isInstalledCurrent {
                    let installResult = try WordInstallService.installBundledManifest(
                        bundledManifestURL: existingStatus.bundledManifestURL ?? self.resolvedAssetAvailability().productionManifestURL,
                        wordIsRunning: self.isWordRunning
                    )
                    self.wordInstallStatus = installResult.status
                } else {
                    self.wordInstallStatus = existingStatus
                }

                self.updateSetupState()
                try await self.ensureWordRunning()

                guard shouldOpenTaskpaneAfterInstall else { return }
                guard !self.wordInstallStatus.requiresWordRestart else {
                    self.wordInstallLastError = "The add-in was installed while Word was open. Use Restart Word Now, then click Open Word MCP Bridge."
                    self.updateSetupState()
                    return
                }
                try await self.launchTaskpane()
            } catch {
                self.wordInstallLastError = error.localizedDescription
                self.updateSetupState()
            }
        }
    }

    private func ensureProductionRuntimeReady() async throws {
        if !isTaskpaneServerReachable, !isTaskpaneServerStarting {
            startTaskpaneServer()
        }
        if snapshot == nil, !isStarting {
            startBridge()
        }
        try await waitForLocalTaskpaneServer()
        try await waitForBridge()
    }

    private func waitForLocalTaskpaneServer(timeoutSeconds: TimeInterval = 8) async throws {
        let deadline = Date().addingTimeInterval(timeoutSeconds)
        while Date() < deadline {
            await refreshTaskpaneServer()
            if isTaskpaneServerReachable {
                return
            }
            try await Task.sleep(for: .milliseconds(500))
        }
        throw NSError(
            domain: "BridgeController",
            code: 20,
            userInfo: [NSLocalizedDescriptionKey: "The local taskpane page on port 3014 did not become reachable in time."]
        )
    }

    private func waitForBridge(timeoutSeconds: TimeInterval = 8) async throws {
        let deadline = Date().addingTimeInterval(timeoutSeconds)
        while Date() < deadline {
            await refresh(showLoading: false)
            if snapshot != nil {
                return
            }
            try await Task.sleep(for: .milliseconds(500))
        }
        throw NSError(
            domain: "BridgeController",
            code: 21,
            userInfo: [NSLocalizedDescriptionKey: "The local bridge on port 4017 did not become reachable in time."]
        )
    }

    private func ensureWordRunning() async throws {
        if !WordInstallService.isWordInstalled() {
            throw NSError(
                domain: "BridgeController",
                code: 22,
                userInfo: [NSLocalizedDescriptionKey: "Microsoft Word is not installed or could not be found."]
            )
        }
        if !isWordRunning {
            openWord()
            let deadline = Date().addingTimeInterval(8)
            while Date() < deadline {
                if isWordRunning {
                    return
                }
                try await Task.sleep(for: .milliseconds(500))
            }
            throw NSError(
                domain: "BridgeController",
                code: 23,
                userInfo: [NSLocalizedDescriptionKey: "Microsoft Word did not launch in time."]
            )
        }
    }

    private func restartWordApplication() async throws {
        if isWordRunning {
            _ = try runProcess(
                command: "/usr/bin/osascript",
                args: ["-e", "tell application \"Microsoft Word\" to quit"],
                currentDirectoryURL: nil
            )

            let quitDeadline = Date().addingTimeInterval(15)
            while Date() < quitDeadline {
                if !isWordRunning {
                    break
                }
                try await Task.sleep(for: .milliseconds(500))
            }

            guard !isWordRunning else {
                throw NSError(
                    domain: "BridgeController",
                    code: 27,
                    userInfo: [NSLocalizedDescriptionKey: "Word did not quit in time. Close it manually, then try again."]
                )
            }
        }

        try await ensureWordRunning()
    }

    private func launchTaskpane(timeoutSeconds: Int = 20) async throws {
        let baselineWordSessions = snapshot?.status.sessions.filter { $0.snapshot.app == "word" } ?? []
        let launchStartedAtMs = Int64(Date().timeIntervalSince1970 * 1_000)
        guard let launchSpec = Self.makeTaskpaneLauncherSpec(
            resourcesRoot: Bundle.main.resourceURL,
            repoRoot: resolveRepoRoot(),
            bridgeURL: baseURL.absoluteString,
            timeoutSeconds: timeoutSeconds
        ) else {
            throw NSError(
                domain: "BridgeController",
                code: 24,
                userInfo: [NSLocalizedDescriptionKey: "The helper could not find the bundled Word taskpane launcher."]
            )
        }

        let output = try runProcess(
            command: launchSpec.command,
            args: launchSpec.args,
            currentDirectoryURL: launchSpec.currentDirectoryURL
        )

        if output.terminationStatus != 0 && output.terminationStatus != 2 {
            throw NSError(
                domain: "BridgeController",
                code: 25,
                userInfo: [NSLocalizedDescriptionKey: output.text.isEmpty ? "The Word taskpane launcher failed." : output.text]
            )
        }

        if output.terminationStatus == 2 {
            throw NSError(
                domain: "BridgeController",
                code: 26,
                userInfo: [NSLocalizedDescriptionKey: output.text.isEmpty ? "The helper tried to open the taskpane, but no live Word bridge session appeared yet." : output.text]
            )
        }

        try await waitForWordSession(
            baselineWordSessions: baselineWordSessions,
            launchStartedAtMs: launchStartedAtMs,
            launcherOutput: output.text,
            timeoutSeconds: Double(timeoutSeconds)
        )
        await refresh(showLoading: false)
    }

    private func waitForWordSession(
        baselineWordSessions: [BridgeSessionPayload],
        launchStartedAtMs: Int64,
        launcherOutput: String,
        timeoutSeconds: TimeInterval = 12
    ) async throws {
        let deadline = Date().addingTimeInterval(timeoutSeconds)
        while Date() < deadline {
            await refresh(showLoading: false)
            if let sessions = snapshot?.status.sessions,
               Self.didLaunchWordSessionSuccessfully(
                   baselineWordSessions: baselineWordSessions,
                   currentSessions: sessions,
                   launchStartedAtMs: launchStartedAtMs,
                   launcherOutput: launcherOutput
               ) {
                return
            }
            try await Task.sleep(for: .milliseconds(500))
        }
        throw NSError(
            domain: "BridgeController",
            code: 28,
            userInfo: [NSLocalizedDescriptionKey: "The helper opened Word, but no live Word taskpane session appeared in time."]
        )
    }

    nonisolated static func didLaunchWordSessionSuccessfully(
        baselineWordSessions: [BridgeSessionPayload],
        currentSessions: [BridgeSessionPayload],
        launchStartedAtMs: Int64,
        launcherOutput: String
    ) -> Bool {
        let currentWordSessions = currentSessions.filter { $0.snapshot.app == "word" }
        guard !currentWordSessions.isEmpty else { return false }

        if currentWordSessions.contains(where: { $0.connectedAt >= launchStartedAtMs || $0.lastSeenAt >= launchStartedAtMs }) {
            return true
        }

        let baselineIDs = Set(baselineWordSessions.map(\.sessionId))
        let currentIDs = Set(currentWordSessions.map(\.sessionId))
        if !currentIDs.subtracting(baselineIDs).isEmpty {
            return true
        }

        if launcherOutput.localizedCaseInsensitiveContains("already open"),
           !baselineIDs.isEmpty,
           baselineIDs.isSubset(of: currentIDs) {
            return true
        }

        return false
    }

    private func runProcess(
        command: String,
        args: [String],
        currentDirectoryURL: URL?
    ) throws -> (terminationStatus: Int32, text: String) {
        let process = Process()
        process.currentDirectoryURL = currentDirectoryURL
        process.executableURL = URL(fileURLWithPath: command)
        process.arguments = args
        process.environment = launchEnvironment()

        let output = Pipe()
        process.standardOutput = output
        process.standardError = output

        try process.run()
        process.waitUntilExit()

        let data = output.fileHandleForReading.readDataToEndOfFile()
        let text = String(decoding: data, as: UTF8.self)
            .trimmingCharacters(in: .whitespacesAndNewlines)
        return (process.terminationStatus, text)
    }

    private func bridgeAuthToken() -> String? {
        if let envToken = ProcessInfo.processInfo.environment["OFFICE_BRIDGE_TOKEN"]?
            .trimmingCharacters(in: .whitespacesAndNewlines),
            !envToken.isEmpty {
            return envToken
        }

        let tokenURL = URL(fileURLWithPath: NSTemporaryDirectory(), isDirectory: true)
            .appending(path: "office-agents-bridge", directoryHint: .isDirectory)
            .appending(path: "auth-token", directoryHint: .notDirectory)
        guard let token = try? String(contentsOf: tokenURL, encoding: .utf8)
            .trimmingCharacters(in: .whitespacesAndNewlines),
            !token.isEmpty else {
            return nil
        }
        return token
    }

    private func friendlyBridgeExitMessage(status: Int32) -> String {
        if status != 0 {
            return "Bridge exited with status \(status). If port 4017 is already in use, stop the existing bridge server before starting a new one."
        }
        return "Bridge exited."
    }

    private func describe(error: Error) -> String {
        if error is DecodingError {
            return "Bridge status response was not in the format the helper expected."
        }
        if let urlError = error as? URLError {
            switch urlError.code {
            case .cannotConnectToHost, .cannotFindHost, .timedOut:
                return "Could not connect to the local bridge server."
            case .badServerResponse:
                return "The bridge responded unexpectedly. Make sure the local bridge server is running on port 4017 and using the same auth token."
            default:
                break
            }
        }
        return error.localizedDescription
    }

    private func requestNotificationsIfNeeded() async {
        guard UserDefaults.standard.object(forKey: HelperPreferences.notificationsEnabledKey) == nil
            || UserDefaults.standard.bool(forKey: HelperPreferences.notificationsEnabledKey)
        else {
            return
        }

        await HelperNotifications.requestAuthorizationIfNeeded()
    }

    private func maybeNotifyOnStateTransition() {
        let notificationsEnabled =
            UserDefaults.standard.object(forKey: HelperPreferences.notificationsEnabledKey) == nil
            || UserDefaults.standard.bool(forKey: HelperPreferences.notificationsEnabledKey)
        guard notificationsEnabled else {
            previousBridgeReachable = snapshot != nil
            return
        }

        let currentBridgeReachable = snapshot != nil
        let previousConnected = (previousSnapshot?.status.sessionCount ?? 0) > 0
        let currentConnected = (snapshot?.status.sessionCount ?? 0) > 0

        if !previousConnected && currentConnected {
            HelperNotifications.post(
                title: "Word connected",
                body: "A Word taskpane session is connected to Word MCP Bridge."
            )
        } else if previousConnected && !currentConnected {
            HelperNotifications.post(
                title: "Word disconnected",
                body: "The helper lost its live Word taskpane session. Open Word and the add-in to reconnect."
            )
        }

        if previousBridgeReachable && !currentBridgeReachable && !isStopping {
            HelperNotifications.post(
                title: "Bridge not reachable",
                body: "The local bridge stopped responding. Reopen the helper or restart the bridge."
            )
        }

        previousBridgeReachable = currentBridgeReachable
    }
}

extension BridgeController: URLSessionDelegate {
    nonisolated func urlSession(
        _ session: URLSession,
        didReceive challenge: URLAuthenticationChallenge,
        completionHandler: @escaping (URLSession.AuthChallengeDisposition, URLCredential?) -> Void
    ) {
        guard challenge.protectionSpace.host == "127.0.0.1" || challenge.protectionSpace.host == "localhost",
              let trust = challenge.protectionSpace.serverTrust else {
            completionHandler(.performDefaultHandling, nil)
            return
        }

        completionHandler(.useCredential, URLCredential(trust: trust))
    }
}
