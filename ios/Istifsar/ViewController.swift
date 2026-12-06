import Photos
import UIKit
import WebKit

private final class LocalAssetSchemeHandler: NSObject, WKURLSchemeHandler {
    private let publicRootURL: URL?

    override init() {
        self.publicRootURL = Bundle.main.resourceURL?.appendingPathComponent("Public", isDirectory: true)
        super.init()
    }

    func webView(_ webView: WKWebView, start urlSchemeTask: WKURLSchemeTask) {
        guard let requestURL = urlSchemeTask.request.url,
              let rootURL = publicRootURL else {
            urlSchemeTask.didFailWithError(NSError(domain: "IstifsarLocalAssets", code: 404))
            return
        }

        var relativePath = requestURL.path
        if relativePath.isEmpty || relativePath == "/" {
            relativePath = "index.html"
        } else if relativePath.hasPrefix("/") {
            relativePath.removeFirst()
        }

        var targetURL = rootURL.appendingPathComponent(relativePath).standardizedFileURL
        let rootPath = rootURL.standardizedFileURL.path

        if !targetURL.path.hasPrefix(rootPath) {
            urlSchemeTask.didFailWithError(NSError(domain: "IstifsarLocalAssets", code: 403))
            return
        }

        if !FileManager.default.fileExists(atPath: targetURL.path) {
            let fallbackURL = rootURL.appendingPathComponent("index.html").standardizedFileURL
            if FileManager.default.fileExists(atPath: fallbackURL.path) && !relativePath.contains(".") {
                targetURL = fallbackURL
            } else {
                urlSchemeTask.didFailWithError(NSError(domain: "IstifsarLocalAssets", code: 404))
                return
            }
        }

        do {
            let data = try Data(contentsOf: targetURL)
            let mimeType = Self.mimeType(for: targetURL.pathExtension.lowercased())
            let headers: [String: String] = [
                "Content-Type": mimeType,
                "Content-Length": String(data.count),
                "Access-Control-Allow-Origin": "*",
                "Cache-Control": "no-cache"
            ]
            if let response = HTTPURLResponse(
                url: requestURL,
                statusCode: 200,
                httpVersion: "HTTP/1.1",
                headerFields: headers
            ) {
                urlSchemeTask.didReceive(response)
                urlSchemeTask.didReceive(data)
                urlSchemeTask.didFinish()
            } else {
                urlSchemeTask.didFailWithError(NSError(domain: "IstifsarLocalAssets", code: 500))
            }
        } catch {
            urlSchemeTask.didFailWithError(error)
        }
    }

    func webView(_ webView: WKWebView, stop urlSchemeTask: WKURLSchemeTask) {
        // Synchronous local bundle reads finish immediately
    }

    private static func mimeType(for ext: String) -> String {
        switch ext {
        case "html", "htm": return "text/html; charset=utf-8"
        case "js", "mjs": return "application/javascript; charset=utf-8"
        case "css": return "text/css; charset=utf-8"
        case "json": return "application/json; charset=utf-8"
        case "webmanifest": return "application/manifest+json; charset=utf-8"
        case "svg": return "image/svg+xml"
        case "png": return "image/png"
        case "jpg", "jpeg": return "image/jpeg"
        case "ico": return "image/x-icon"
        case "woff": return "font/woff"
        case "woff2": return "font/woff2"
        case "txt": return "text/plain; charset=utf-8"
        default: return "application/octet-stream"
        }
    }
}

final class ViewController: UIViewController, WKNavigationDelegate, WKScriptMessageHandler {
    private var webView: WKWebView!
    private var pendingExportURL: URL?

    override var preferredStatusBarStyle: UIStatusBarStyle {
        return .darkContent
    }

    override func viewDidLoad() {
        super.viewDidLoad()
        view.backgroundColor = .white

        let userContentController = WKUserContentController()
        userContentController.add(self, name: "iosBridge")

        let config = WKWebViewConfiguration()
        config.userContentController = userContentController
        config.websiteDataStore = .default()
        config.setURLSchemeHandler(LocalAssetSchemeHandler(), forURLScheme: "istifsar")

        webView = WKWebView(frame: .zero, configuration: config)
        webView.translatesAutoresizingMaskIntoConstraints = false
        webView.navigationDelegate = self
        webView.isOpaque = false
        webView.backgroundColor = .white
        webView.scrollView.backgroundColor = .white
        webView.scrollView.bounces = false
        webView.scrollView.contentInsetAdjustmentBehavior = .never
        webView.allowsBackForwardNavigationGestures = false

        view.addSubview(webView)
        NSLayoutConstraint.activate([
            webView.topAnchor.constraint(equalTo: view.topAnchor),
            webView.bottomAnchor.constraint(equalTo: view.bottomAnchor),
            webView.leadingAnchor.constraint(equalTo: view.leadingAnchor),
            webView.trailingAnchor.constraint(equalTo: view.trailingAnchor)
        ])

        if let url = URL(string: "istifsar://app/index.html") {
            webView.load(URLRequest(url: url))
        }
    }

    func webView(
        _ webView: WKWebView,
        decidePolicyFor navigationAction: WKNavigationAction,
        decisionHandler: @escaping (WKNavigationActionPolicy) -> Void
    ) {
        if let scheme = navigationAction.request.url?.scheme?.lowercased(), scheme == "istifsar" {
            decisionHandler(.allow)
        } else {
            decisionHandler(.cancel)
        }
    }

    func userContentController(
        _ userContentController: WKUserContentController,
        didReceive message: WKScriptMessage
    ) {
        guard message.name == "iosBridge",
              let body = message.body as? [String: Any],
              let action = body["action"] as? String,
              let filename = body["filename"] as? String,
              let base64 = body["base64"] as? String,
              let data = Data(base64Encoded: base64, options: .ignoreUnknownCharacters) else {
            return
        }

        let safeName = filename.replacingOccurrences(
            of: "[^a-zA-Z0-9._-]",
            with: "_",
            options: .regularExpression
        )
        let tempURL = FileManager.default.temporaryDirectory.appendingPathComponent(safeName)
        do {
            try data.write(to: tempURL, options: .atomic)
        } catch {
            return
        }

        DispatchQueue.main.async { [weak self] in
            guard let self = self else { return }
            if action == "share" {
                let activityVC = UIActivityViewController(
                    activityItems: [tempURL],
                    applicationActivities: nil
                )
                if let popover = activityVC.popoverPresentationController {
                    popover.sourceView = self.view
                    popover.sourceRect = CGRect(
                        x: self.view.bounds.midX,
                        y: self.view.bounds.midY,
                        width: 1,
                        height: 1
                    )
                }
                self.present(activityVC, animated: true)
            } else if action == "save" {
                self.saveImageToPhotosOrFiles(data: data, fallbackFileURL: tempURL)
            }
        }
    }

    private func saveImageToPhotosOrFiles(data: Data, fallbackFileURL: URL) {
        guard let image = UIImage(data: data) else {
            presentDocumentExporter(for: fallbackFileURL)
            return
        }

        let status: PHAuthorizationStatus
        if #available(iOS 14, *) {
            status = PHPhotoLibrary.authorizationStatus(for: .addOnly)
        } else {
            status = PHPhotoLibrary.authorizationStatus()
        }

        switch status {
        case .authorized, .limited:
            PHPhotoLibrary.shared().performChanges({
                PHAssetChangeRequest.creationRequestForAsset(from: image)
            }, completionHandler: { [weak self] success, _ in
                if !success {
                    DispatchQueue.main.async {
                        self?.presentDocumentExporter(for: fallbackFileURL)
                    }
                }
            })
        case .notDetermined:
            if #available(iOS 14, *) {
                PHPhotoLibrary.requestAuthorization(for: .addOnly) { [weak self] newStatus in
                    DispatchQueue.main.async {
                        if newStatus == .authorized || newStatus == .limited {
                            PHPhotoLibrary.shared().performChanges({
                                PHAssetChangeRequest.creationRequestForAsset(from: image)
                            })
                        } else {
                            self?.presentDocumentExporter(for: fallbackFileURL)
                        }
                    }
                }
            } else {
                PHPhotoLibrary.requestAuthorization { [weak self] newStatus in
                    DispatchQueue.main.async {
                        if newStatus == .authorized {
                            PHPhotoLibrary.shared().performChanges({
                                PHAssetChangeRequest.creationRequestForAsset(from: image)
                            })
                        } else {
                            self?.presentDocumentExporter(for: fallbackFileURL)
                        }
                    }
                }
            }
        default:
            presentDocumentExporter(for: fallbackFileURL)
        }
    }

    private func presentDocumentExporter(for fileURL: URL) {
        pendingExportURL = fileURL
        let picker = UIDocumentPickerViewController(forExporting: [fileURL], asCopy: true)
        present(picker, animated: true)
    }
}
