/****************************************************************************
**
** Document.Editor - A cross-platform rich text document editor built with Qt6 and C++17.
** Copyright (C) 2027  Semagsoft
**
** This program is free software; you can redistribute it and/or modify
** it under the terms of the GNU General Public License as published by
** the Free Software Foundation; either version 2 of the License, or
** (at your option) any later version.
**
** This program is distributed in the hope that it will be useful,
** but WITHOUT ANY WARRANTY; without even the implied warranty of
** MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
** GNU General Public License for more details.
**
** You should have received a copy of the GNU General Public License along
** with this program; if not, write to the Free Software Foundation, Inc.,
** 51 Franklin Street, Fifth Floor, Boston, MA 02110-1301 USA.
**
***************************************************************************/
#pragma once

#include <QElapsedTimer>
#include <QObject>
#include <QSslSocket>
#include <QString>
#include <QTimer>

// FTP client with optional FTPS (FTP over TLS) support. An ftp:// URL uses a
// plaintext control channel (existing behaviour). An ftps:// URL uses implicit
// TLS on the control channel (default port 990) and a TLS-protected data
// channel (PBSZ 0 / PROT P), so credentials and document content are not sent
// in the clear. FTPS certificates are verified against the system CA store by
// default; self-signed certs are accepted only when the caller opts in via
// setAllowSelfSignedCertificates(true).
class FtpClient : public QObject
{
    Q_OBJECT

public:
    explicit FtpClient(QObject* parent = nullptr);
    ~FtpClient() override;

    void upload(const QString& localPath,
        const QString& remoteUrl,
        const QString& username = QString(),
        const QString& password = QString());
    void download(const QString& remoteUrl,
        const QString& localPath,
        const QString& username = QString(),
        const QString& password = QString());

    bool isBusy() const;
    void cancel();

    // Whether the current/last transfer uses FTPS (TLS). Useful for UI to show
    // a secure-connection indicator.
    bool usesSsl() const { return m_useSsl; }

    // Whether self-signed FTPS certificates are accepted. Defaults to false:
    // FTPS certificates are verified against the system CA store. Opt in to
    // accept self-signed certs (e.g. user-configured FTPS servers) at the cost
    // of no server authentication (encryption without MITM protection).
    bool allowSelfSignedCertificates() const { return m_allowSelfSignedCertificates; }
    void setAllowSelfSignedCertificates(bool allow);

signals:
    void uploadCompleted();
    void downloadCompleted();
    void transferFailed(const QString& error);
    void transferProgress(qint64 bytesSent, qint64 bytesTotal);

private:
    enum class State
    {
        Idle,
        Connecting,
        Connected,
        LoggedIn,
        Pbsz, // FTPS: awaiting 200 to PBSZ 0
        Prot, // FTPS: awaiting 200 to PROT P
        Passive,
        Transferring
    };

    QSslSocket* m_control = nullptr;
    QSslSocket* m_data = nullptr;
    State m_state = State::Idle;

    QString m_host;
    quint16 m_port = 21;
    QString m_remotePath;
    QString m_localPath;
    QString m_username;
    QString m_password;
    bool m_isUpload = false;
    bool m_useSsl = false; // true for ftps:// URLs
    bool m_allowSelfSignedCertificates = false; // verify FTPS certs by default

    // PASV data
    QString m_dataHost;
    quint16 m_dataPort = 0;

    // Download completion handshake: the transfer is only finalized once the
    // data socket has closed AND the control channel reported 226/2xx.
    bool m_dataTransferDone = false;
    bool m_controlTransferDone = false;
    bool m_finalized = false;

    // Buffer for reading
    QByteArray m_replyBuffer;
    QByteArray m_dataBuffer;
    qint64 m_lastProgressBytes = 0;

    // Timeout: the global timer is an absolute deadline for the whole
    // transfer and is never renewed by incoming data. The idle timer is
    // restarted on each received chunk and aborts stalled transfers.
    QTimer* m_timeoutTimer = nullptr;
    QTimer* m_idleTimer = nullptr;
    QElapsedTimer m_elapsedTimer;
    static constexpr int kGlobalTimeoutMs = 600000; // 10 minutes, absolute
    static constexpr int kIdleTimeoutMs = 60000; // no data for 60s aborts
    static constexpr qint64 kMaxDownloadBytes = 256LL * 1024 * 1024;

    bool parseUrl(const QString& url,
        QString& host,
        quint16& port,
        QString& path,
        QString& user,
        QString& password,
        QString& error) const;
    void sendCommand(const QString& cmd);
    void connectDataChannel();
    void startTransfer();
    void finishTransfer();
    void tryFinalizeDownload();
    bool writeDownloadedData(QString& error);
    void abortTransfer(const QString& error);

    void onControlReadyRead();
    void onDataReadyRead();
    void onDataFinished();
    void onSocketError(QAbstractSocket::SocketError error);
    void onDataError(QAbstractSocket::SocketError error);
    void onSslErrors(const QList<QSslError>& errors);
};
