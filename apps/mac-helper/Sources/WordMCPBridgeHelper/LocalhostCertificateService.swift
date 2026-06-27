import CryptoKit
import Foundation

enum LocalhostCertificateService {
    private static let bundleDirectoryName = "Word MCP Bridge"
    private static let certificateCommonName = "Word MCP Bridge Localhost"
    private static let trustMarkerFileName = "localhost.trusted.sha256"

    struct CertificateURLs: Equatable {
        let certificateURL: URL
        let keyURL: URL
        let opensslConfigURL: URL
    }

    static func resolveExistingCertificateURLs(
        fileManager: FileManager = .default,
        homeDirectory: URL? = nil
    ) -> (certURL: URL, keyURL: URL)? {
        let helperURLs = helperCertificateURLs(fileManager: fileManager, homeDirectory: homeDirectory)
        if fileManager.fileExists(atPath: filesystemPath(for: helperURLs.certificateURL)),
           fileManager.fileExists(atPath: filesystemPath(for: helperURLs.keyURL)) {
            return (helperURLs.certificateURL, helperURLs.keyURL)
        }

        let legacyURLs = legacyCertificateURLs(fileManager: fileManager, homeDirectory: homeDirectory)
        if fileManager.fileExists(atPath: filesystemPath(for: legacyURLs.certURL)),
           fileManager.fileExists(atPath: filesystemPath(for: legacyURLs.keyURL)) {
            return legacyURLs
        }

        return nil
    }

    static func ensureReady(
        fileManager: FileManager = .default,
        homeDirectory: URL? = nil,
        trustCertificateHandler: ((URL, URL?) throws -> Void)? = nil,
        certificateValidityHandler: ((URL) -> Bool)? = nil
    ) throws -> (certURL: URL, keyURL: URL) {
        let helperURLs = helperCertificateURLs(fileManager: fileManager, homeDirectory: homeDirectory)
        let trustHandler = trustCertificateHandler ?? trustCertificate
        let validityHandler = certificateValidityHandler ?? certificateIsCurrentlyValid
        if fileManager.fileExists(atPath: filesystemPath(for: helperURLs.certificateURL)),
           fileManager.fileExists(atPath: filesystemPath(for: helperURLs.keyURL)),
           validityHandler(helperURLs.certificateURL) {
            try trustCertificateIfNeeded(
                at: helperURLs.certificateURL,
                helperURLs: helperURLs,
                fileManager: fileManager,
                homeDirectory: homeDirectory,
                trustHandler: trustHandler
            )
            return (helperURLs.certificateURL, helperURLs.keyURL)
        }

        try fileManager.createDirectory(
            at: helperURLs.certificateURL.deletingLastPathComponent(),
            withIntermediateDirectories: true
        )

        let legacyURLs = legacyCertificateURLs(fileManager: fileManager, homeDirectory: homeDirectory)
        if fileManager.fileExists(atPath: filesystemPath(for: legacyURLs.certURL)),
           fileManager.fileExists(atPath: filesystemPath(for: legacyURLs.keyURL)),
           validityHandler(legacyURLs.certURL) {
            try copyLegacyCertificate(legacyURLs: legacyURLs, helperURLs: helperURLs, fileManager: fileManager)
            try rememberTrustedCertificate(
                at: helperURLs.certificateURL,
                helperURLs: helperURLs,
                fileManager: fileManager
            )
            return (helperURLs.certificateURL, helperURLs.keyURL)
        }

        try removeHelperCertificateFiles(helperURLs: helperURLs, fileManager: fileManager)
        try writeOpenSSLConfig(to: helperURLs.opensslConfigURL)
        defer { try? fileManager.removeItem(at: helperURLs.opensslConfigURL) }

        try runProcess(
            command: "/usr/bin/openssl",
            arguments: [
                "req",
                "-x509",
                "-nodes",
                "-newkey",
                "rsa:2048",
                "-sha256",
                "-days",
                "825",
                "-subj",
                "/CN=\(certificateCommonName)",
                "-keyout",
                filesystemPath(for: helperURLs.keyURL),
                "-out",
                filesystemPath(for: helperURLs.certificateURL),
                "-config",
                filesystemPath(for: helperURLs.opensslConfigURL),
                "-extensions",
                "v3_req",
            ]
        )
        try trustCertificateIfNeeded(
            at: helperURLs.certificateURL,
            helperURLs: helperURLs,
            fileManager: fileManager,
            homeDirectory: homeDirectory,
            trustHandler: trustHandler
        )
        return (helperURLs.certificateURL, helperURLs.keyURL)
    }

    static func helperCertificateURLs(fileManager: FileManager = .default, homeDirectory: URL? = nil) -> CertificateURLs {
        let directory = (homeDirectory ?? fileManager.homeDirectoryForCurrentUser)
            .appendingPathComponent("Library", isDirectory: true)
            .appendingPathComponent("Application Support", isDirectory: true)
            .appendingPathComponent(bundleDirectoryName, isDirectory: true)
            .appendingPathComponent("certs", isDirectory: true)
        return CertificateURLs(
            certificateURL: directory.appendingPathComponent("localhost.crt", isDirectory: false),
            keyURL: directory.appendingPathComponent("localhost.key", isDirectory: false),
            opensslConfigURL: directory.appendingPathComponent("openssl-localhost.cnf", isDirectory: false)
        )
    }

    static func loginKeychainURL(fileManager: FileManager = .default, homeDirectory: URL? = nil) -> URL {
        (homeDirectory ?? fileManager.homeDirectoryForCurrentUser)
            .appendingPathComponent("Library", isDirectory: true)
            .appendingPathComponent("Keychains", isDirectory: true)
            .appendingPathComponent("login.keychain-db", isDirectory: false)
    }

    static func certificateExpirationDate(at certURL: URL) -> Date? {
        guard let output = try? runProcessCapturingOutput(
            command: "/usr/bin/openssl",
            arguments: [
                "x509",
                "-enddate",
                "-noout",
                "-in",
                filesystemPath(for: certURL),
            ]
        ) else {
            return nil
        }

        let prefix = "notAfter="
        guard output.hasPrefix(prefix) else { return nil }
        let rawDate = String(output.dropFirst(prefix.count))
            .trimmingCharacters(in: .whitespacesAndNewlines)

        let formatter = DateFormatter()
        formatter.locale = Locale(identifier: "en_US_POSIX")
        formatter.timeZone = TimeZone(secondsFromGMT: 0)
        formatter.dateFormat = "MMM d HH:mm:ss yyyy z"
        return formatter.date(from: rawDate)
    }

    private static func legacyCertificateURLs(
        fileManager: FileManager,
        homeDirectory: URL?
    ) -> (certURL: URL, keyURL: URL) {
        let home = homeDirectory ?? fileManager.homeDirectoryForCurrentUser
        return (
            home.appendingPathComponent(".office-addin-dev-certs", isDirectory: true)
                .appendingPathComponent("localhost.crt", isDirectory: false),
            home.appendingPathComponent(".office-addin-dev-certs", isDirectory: true)
                .appendingPathComponent("localhost.key", isDirectory: false)
        )
    }

    private static func copyLegacyCertificate(
        legacyURLs: (certURL: URL, keyURL: URL),
        helperURLs: CertificateURLs,
        fileManager: FileManager
    ) throws {
        try removeHelperCertificateFiles(helperURLs: helperURLs, fileManager: fileManager)
        try fileManager.copyItem(at: legacyURLs.certURL, to: helperURLs.certificateURL)
        try fileManager.copyItem(at: legacyURLs.keyURL, to: helperURLs.keyURL)
    }

    private static func removeHelperCertificateFiles(
        helperURLs: CertificateURLs,
        fileManager: FileManager
    ) throws {
        for url in [helperURLs.certificateURL, helperURLs.keyURL, trustMarkerURL(for: helperURLs)] {
            if fileManager.fileExists(atPath: filesystemPath(for: url)) {
                try fileManager.removeItem(at: url)
            }
        }
    }

    private static func writeOpenSSLConfig(to url: URL) throws {
        let config = """
        [req]
        distinguished_name = req_distinguished_name
        x509_extensions = v3_req
        prompt = no

        [req_distinguished_name]
        CN = localhost
        O = Word MCP Bridge

        [v3_req]
        keyUsage = critical, digitalSignature, keyEncipherment
        extendedKeyUsage = serverAuth
        subjectAltName = @alt_names

        [alt_names]
        DNS.1 = localhost
        IP.1 = 127.0.0.1
        """
        try config.write(to: url, atomically: true, encoding: .utf8)
    }

    private static func trustCertificate(at certURL: URL, homeDirectory: URL?) throws {
        try runProcess(
            command: "/usr/bin/security",
            arguments: [
                "add-trusted-cert",
                "-d",
                "-r",
                "trustRoot",
                "-k",
                filesystemPath(for: loginKeychainURL(homeDirectory: homeDirectory)),
                filesystemPath(for: certURL),
            ]
        )
    }

    private static func trustCertificateIfNeeded(
        at certURL: URL,
        helperURLs: CertificateURLs,
        fileManager: FileManager,
        homeDirectory: URL?,
        trustHandler: (URL, URL?) throws -> Void
    ) throws {
        let hash = try certificateContentHash(at: certURL)
        let markerURL = trustMarkerURL(for: helperURLs)
        let existingHash = try? String(contentsOf: markerURL, encoding: .utf8)
            .trimmingCharacters(in: .whitespacesAndNewlines)
        guard existingHash != hash else { return }

        try trustHandler(certURL, homeDirectory)
        try hash.write(to: markerURL, atomically: true, encoding: .utf8)
    }

    private static func rememberTrustedCertificate(
        at certURL: URL,
        helperURLs: CertificateURLs,
        fileManager: FileManager
    ) throws {
        let hash = try certificateContentHash(at: certURL)
        try hash.write(to: trustMarkerURL(for: helperURLs), atomically: true, encoding: .utf8)
    }

    private static func trustMarkerURL(for helperURLs: CertificateURLs) -> URL {
        helperURLs.certificateURL
            .deletingLastPathComponent()
            .appendingPathComponent(trustMarkerFileName, isDirectory: false)
    }

    private static func certificateContentHash(at certURL: URL) throws -> String {
        let data = try Data(contentsOf: certURL)
        return SHA256.hash(data: data)
            .map { String(format: "%02x", $0) }
            .joined()
    }

    private static func certificateIsCurrentlyValid(at certURL: URL) -> Bool {
        let process = Process()
        process.executableURL = URL(fileURLWithPath: "/usr/bin/openssl")
        process.arguments = [
            "x509",
            "-checkend",
            "0",
            "-noout",
            "-in",
            filesystemPath(for: certURL),
        ]
        process.standardOutput = Pipe()
        process.standardError = Pipe()

        do {
            try process.run()
            process.waitUntilExit()
            return process.terminationStatus == 0
        } catch {
            return false
        }
    }

    private static func runProcessCapturingOutput(command: String, arguments: [String]) throws -> String {
        let process = Process()
        process.executableURL = URL(fileURLWithPath: command)
        process.arguments = arguments

        let output = Pipe()
        process.standardOutput = output
        process.standardError = output

        try process.run()
        process.waitUntilExit()

        let data = output.fileHandleForReading.readDataToEndOfFile()
        let text = String(decoding: data, as: UTF8.self)
            .trimmingCharacters(in: .whitespacesAndNewlines)
        guard process.terminationStatus == 0 else {
            throw NSError(
                domain: "LocalhostCertificateService",
                code: Int(process.terminationStatus),
                userInfo: [
                    NSLocalizedDescriptionKey: text.isEmpty ? "Command failed with exit code \(process.terminationStatus)." : text,
                ]
            )
        }
        return text
    }

    private static func runProcess(command: String, arguments: [String]) throws {
        let process = Process()
        process.executableURL = URL(fileURLWithPath: command)
        process.arguments = arguments

        let output = Pipe()
        process.standardOutput = output
        process.standardError = output

        try process.run()
        process.waitUntilExit()

        guard process.terminationStatus == 0 else {
            let data = output.fileHandleForReading.readDataToEndOfFile()
            let text = String(decoding: data, as: UTF8.self)
                .trimmingCharacters(in: .whitespacesAndNewlines)
            throw NSError(
                domain: "LocalhostCertificateService",
                code: Int(process.terminationStatus),
                userInfo: [
                    NSLocalizedDescriptionKey: text.isEmpty ? "Command failed with exit code \(process.terminationStatus)." : text,
                ]
            )
        }
    }

    private static func filesystemPath(for url: URL) -> String {
        url.path.removingPercentEncoding ?? url.path
    }
}
