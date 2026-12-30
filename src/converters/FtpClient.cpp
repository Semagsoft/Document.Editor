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
#include "FtpClient.h"

#include <QFile>
#include <QFileInfo>
#include <QRegularExpression>
#include <QSaveFile>
#include <QUrl>

FtpClient::FtpClient(QObject* parent) : QObject(parent)
{
    m_control = new QSslSocket(this);
    connect(m_control, &QSslSocket::readyRead, this, &FtpClient::onControlReadyRead);
    connect(m_control, &QSslSocket::errorOccurred, this, &FtpClient::onSocketError);
    connect(m_control, &QSslSocket::sslErrors, this, &FtpClient::onSslErrors);
    // FTPS certificates are verified against the system CA store by default.
    // Self-signed certs are only accepted when the caller has opted in via
    // setAllowSelfSignedCertificates(true) (encryption without server
    // authentication is vulnerable to MITM).
    if (m_allowSelfSignedCertificates)
        m_control->setPeerVerifyMode(QSslSocket::VerifyNone);
    else
        m_control->setPeerVerifyMode(QSslSocket::VerifyPeer);

    m_data = new QSslSocket(this);
    connect(m_data, &QSslSocket::readyRead, this, &FtpClient::onDataReadyRead);
    connect(m_data, &QSslSocket::disconnected, this, &FtpClient::onDataFinished);
    connect(m_data, &QSslSocket::errorOccurred, this, &FtpClient::onDataError);
    connect(m_data, &QSslSocket::sslErrors, this, &FtpClient::onSslErrors);
    if (m_allowSelfSignedCertificates)
        m_data->setPeerVerifyMode(QSslSocket::VerifyNone);
    else
        m_data->setPeerVerifyMode(QSslSocket::VerifyPeer);

    m_timeoutTimer = new QTimer(this);
    m_timeoutTimer->setSingleShot(true);
    connect(m_timeoutTimer, &QTimer::timeout, this, [this]() {
        abortTransfer(
            tr("FTP transfer exceeded the %1 minute limit").arg(kGlobalTimeoutMs / 60000));
    });

    m_idleTimer = new QTimer(this);
    m_idleTimer->setSingleShot(true);
    connect(m_idleTimer, &QTimer::timeout, this, [this]() {
        abortTransfer(
            tr("FTP transfer stalled (no data received for %1 seconds)").arg(kIdleTimeoutMs / 1000));
    });
}

void FtpClient::setAllowSelfSignedCertificates(bool allow)
{
    m_allowSelfSignedCertificates = allow;
    // Re-apply the peer verify mode to already-created sockets so a change
    // made before connect() takes effect immediately.
    QSslSocket::PeerVerifyMode mode = allow ? QSslSocket::VerifyNone : QSslSocket::VerifyPeer;
    if (m_control)
        m_control->setPeerVerifyMode(mode);
    if (m_data)
        m_data->setPeerVerifyMode(mode);
}

FtpClient::~FtpClient()
{
    cancel();
}

bool FtpClient::parseUrl(const QString& url,
    QString& host,
    quint16& port,
    QString& path,
    QString& user,
    QString& password,
    QString& error) const
{
    auto hasCrlf = [](const QString& in) {
        return in.contains(QLatin1Char('\r')) || in.contains(QLatin1Char('\n'));
    };
    QUrl qurl(url);
    if (!qurl.isValid())
    {
        error = tr("The URL is not valid.");
        return false;
    }
    if (hasCrlf(url))
    {
        error = tr("The URL contains invalid characters.");
        return false;
    }
    host = qurl.host();
    if (host.isEmpty() || hasCrlf(host))
    {
        error = tr("The URL does not contain a valid host.");
        return false;
    }
    user = qurl.userName();
    password = qurl.password();
    if (hasCrlf(user) || hasCrlf(password))
    {
        error = tr("The credentials in the URL contain invalid characters.");
        return false;
    }
    // ftps:// defaults to the FTPS port (990); ftp:// to port 21.
    const int defaultPort = m_useSsl ? 990 : 21;
    const int p = qurl.port(defaultPort);
    if (p < 1 || p > 65535)
    {
        error = tr("The port %1 is out of range.").arg(p);
        return false;
    }
    port = static_cast<quint16>(p);
    path = qurl.path();
    if (hasCrlf(path))
    {
        error = tr("The remote path contains invalid characters.");
        return false;
    }
    if (path.isEmpty())
        path = QStringLiteral("/");
    return true;
}

void FtpClient::upload(const QString& localPath,
    const QString& remoteUrl,
    const QString& username,
    const QString& password)
{
    if (isBusy())
        return;

    m_localPath = localPath;
    QString urlError, urlUser, urlPassword;
    QUrl qurl(remoteUrl);
    m_useSsl = qurl.scheme() == QLatin1String("ftps");
    if (!parseUrl(remoteUrl, m_host, m_port, m_remotePath, urlUser, urlPassword, urlError))
    {
        m_state = State::Idle;
        m_useSsl = false;
        emit transferFailed(urlError);
        return;
    }
    if (username.contains(QLatin1Char('\r')) || username.contains(QLatin1Char('\n')) ||
        password.contains(QLatin1Char('\r')) || password.contains(QLatin1Char('\n')))
    {
        m_state = State::Idle;
        m_useSsl = false;
        emit transferFailed(tr("The credentials contain invalid characters."));
        return;
    }
    // Explicit credentials beat the URL's user-info; URL user-info beats
    // anonymous. (ftp://user:pass@host/file was silently ignored before.)
    m_username = !username.isEmpty() ? username
                                     : (!urlUser.isEmpty() ? urlUser : QStringLiteral("anonymous"));
    m_password = !password.isEmpty()
        ? password
        : (!urlPassword.isEmpty() ? urlPassword : QStringLiteral("anonymous@"));
    m_isUpload = true;
    m_dataTransferDone = false;
    m_controlTransferDone = false;
    m_finalized = false;

    // Reset sockets from any previous session: connectToHost() on an already
    // connected socket does not reliably start a fresh FTP session.
    m_replyBuffer.clear();
    m_control->abort();
    m_data->abort();

    m_state = State::Connecting;
    if (m_useSsl)
        m_control->connectToHostEncrypted(m_host, m_port);
    else
        m_control->connectToHost(m_host, m_port);
    m_elapsedTimer.start();
    m_lastProgressBytes = 0;
    m_timeoutTimer->start(kGlobalTimeoutMs);
}

void FtpClient::download(const QString& remoteUrl,
    const QString& localPath,
    const QString& username,
    const QString& password)
{
    if (isBusy())
        return;

    m_localPath = localPath;
    QString urlError, urlUser, urlPassword;
    QUrl qurl(remoteUrl);
    m_useSsl = qurl.scheme() == QLatin1String("ftps");
    if (!parseUrl(remoteUrl, m_host, m_port, m_remotePath, urlUser, urlPassword, urlError))
    {
        m_state = State::Idle;
        m_useSsl = false;
        emit transferFailed(urlError);
        return;
    }
    if (username.contains(QLatin1Char('\r')) || username.contains(QLatin1Char('\n')) ||
        password.contains(QLatin1Char('\r')) || password.contains(QLatin1Char('\n')))
    {
        m_state = State::Idle;
        m_useSsl = false;
        emit transferFailed(tr("The credentials contain invalid characters."));
        return;
    }
    // Explicit credentials beat the URL's user-info; URL user-info beats
    // anonymous. (ftp://user:pass@host/file was silently ignored before.)
    m_username = !username.isEmpty() ? username
                                     : (!urlUser.isEmpty() ? urlUser : QStringLiteral("anonymous"));
    m_password = !password.isEmpty()
        ? password
        : (!urlPassword.isEmpty() ? urlPassword : QStringLiteral("anonymous@"));
    m_isUpload = false;
    m_dataTransferDone = false;
    m_controlTransferDone = false;
    m_finalized = false;
    // Reset the download buffer here, at initiation -- NOT when the 150
    // reply is processed (see startTransfer()).
    m_dataBuffer.clear();

    // Reset sockets from any previous session: connectToHost() on an already
    // connected socket does not reliably start a fresh FTP session.
    m_replyBuffer.clear();
    m_control->abort();
    m_data->abort();

    m_state = State::Connecting;
    if (m_useSsl)
        m_control->connectToHostEncrypted(m_host, m_port);
    else
        m_control->connectToHost(m_host, m_port);
    m_elapsedTimer.start();
    m_lastProgressBytes = 0;
    m_timeoutTimer->start(kGlobalTimeoutMs);
}

bool FtpClient::isBusy() const
{
    return m_state != State::Idle;
}

void FtpClient::cancel()
{
    if (m_data->state() != QAbstractSocket::UnconnectedState)
        m_data->disconnectFromHost();
    if (m_control->state() == QAbstractSocket::ConnectedState)
    {
        sendCommand(QStringLiteral("QUIT"));
        m_control->disconnectFromHost();
    }
    else if (m_control->state() != QAbstractSocket::UnconnectedState)
    {
        m_control->abort();
    }
    m_state = State::Idle;
    m_useSsl = false;
    m_replyBuffer.clear();
    m_dataBuffer.clear();
    m_dataTransferDone = false;
    m_controlTransferDone = false;
    m_finalized = false;
    m_timeoutTimer->stop();
    if (m_idleTimer)
        m_idleTimer->stop();
}

void FtpClient::sendCommand(const QString& cmd)
{
    if (cmd.contains(QLatin1Char('\r')) || cmd.contains(QLatin1Char('\n')))
    {
        // Never let user input smuggle extra FTP commands into the control channel.
        abortTransfer(tr("Invalid characters in FTP command."));
        return;
    }
    m_control->write((cmd + QStringLiteral("\r\n")).toUtf8());
    m_control->flush();
}

void FtpClient::onControlReadyRead()
{
    m_replyBuffer += m_control->readAll();

    // FTP replies end with "NNN <text>\r\n" for last line
    // or "NNN-<text>\r\n" for multi-line
    while (true)
    {
        int endIdx = m_replyBuffer.indexOf(QByteArrayLiteral("\r\n"));
        if (endIdx < 0)
            break;

        QByteArray line = m_replyBuffer.left(endIdx);
        m_replyBuffer.remove(0, endIdx + 2);

        if (line.length() < 3)
            continue;

        int code = line.left(3).toInt();
        bool isLast = (line.length() < 4 || line[3] != '-');

        // Skip continuation lines of multi-line replies (e.g. "220-..." or
        // "230-..."). Acting on them mid-reply sends USER/PASS too early and
        // breaks PASV parsing.
        if (!isLast)
            continue;

        switch (m_state)
        {
        case State::Connecting:
            if (code == 220)
            {
                m_state = State::Connected;
                sendCommand(QStringLiteral("USER %1").arg(m_username));
            }
            else
            {
                abortTransfer(tr("Unexpected FTP response: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Idle:
            // Accept an unsolicited greeting, and ignore benign 2xx replies
            // (e.g. a late 226) that follow a completed/cancelled transfer.
            if (code == 220)
            {
                m_state = State::Connected;
                sendCommand(QStringLiteral("USER %1").arg(m_username));
            }
            else if (code >= 200 && code < 300)
            {
                // no-op
            }
            else
            {
                abortTransfer(tr("Unexpected FTP response: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Connected:
            if (code == 331)
                sendCommand(QStringLiteral("PASS %1").arg(m_password));
            else if (code == 230)
            {
                if (m_useSsl)
                {
                    // FTPS: protect the data channel before opening it.
                    sendCommand(QStringLiteral("PBSZ 0"));
                    m_state = State::Pbsz;
                }
                else
                {
                    sendCommand(QStringLiteral("PASV"));
                    m_state = State::LoggedIn; // await the 227 PASV response
                }
            }
            else
            {
                abortTransfer(tr("Login failed: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Pbsz:
            if (code == 200)
            {
                sendCommand(QStringLiteral("PROT P"));
                m_state = State::Prot;
            }
            else
            {
                abortTransfer(
                    tr("Failed to set FTPS buffer size: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Prot:
            if (code == 200)
            {
                sendCommand(QStringLiteral("PASV"));
                m_state = State::Passive;
            }
            else
            {
                abortTransfer(
                    tr("Failed to enable FTPS data protection: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::LoggedIn:
            if (code == 227)
            {
                // Parse PASV response: 227 Entering Passive Mode (h1,h2,h3,h4,p1,p2)
                QRegularExpression re(QStringLiteral(
                    "\\((\\d{1,3}),(\\d{1,3}),(\\d{1,3}),(\\d{1,3}),(\\d{1,3}),(\\d{1,3})\\)"));
                auto match = re.match(QString::fromUtf8(line));
                bool pasvOk = match.hasMatch();
                quint16 pasvPort = 0;
                if (pasvOk)
                {
                    for (int gi = 1; gi <= 6; ++gi)
                    {
                        if (match.captured(gi).toInt() > 255)
                            pasvOk = false;
                    }
                    int dataPort = match.captured(5).toInt() * 256 + match.captured(6).toInt();
                    if (dataPort < 1 || dataPort > 65535)
                        pasvOk = false;
                    else
                        pasvPort = static_cast<quint16>(dataPort);
                }
                if (pasvOk)
                {
                    // RFC 2577: do not trust the PASV-provided IP; reuse the
                    // control connection's host to avoid FTP bounce/SSRF.
                    m_dataHost = m_host;
                    m_dataPort = pasvPort;
                    m_state = State::Passive;
                    connectDataChannel();
                }
                else
                {
                    abortTransfer(tr("Failed to parse PASV response"));
                }
            }
            else
            {
                abortTransfer(tr("Failed to enter passive mode: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Passive:
            // 1xx = data connection open (e.g. 150), begin transfer now
            if (code >= 100 && code < 200)
            {
                m_state = State::Transferring;
                startTransfer();
            }
            else if (code >= 200 && code < 300)
            {
                // Some servers omit the 1xx preliminary reply
                finishTransfer();
            }
            else
            {
                abortTransfer(tr("Transfer rejected: %1").arg(QString::fromUtf8(line)));
            }
            break;

        case State::Transferring:
            // 226 = transfer complete
            if (code >= 200 && code < 300)
            {
                finishTransfer();
            }
            else
            {
                abortTransfer(tr("Transfer failed: %1").arg(QString::fromUtf8(line)));
            }
            break;
        }

        if (isLast && !isBusy())
            break;
    }
}

void FtpClient::connectDataChannel()
{
    m_data->abort();
    if (m_useSsl)
    {
        m_data->connectToHostEncrypted(m_dataHost, m_dataPort);
        connect(
            m_data,
            &QSslSocket::encrypted,
            this,
            [this]() {
                if (m_isUpload)
                    sendCommand(QStringLiteral("STOR %1").arg(m_remotePath));
                else
                    sendCommand(QStringLiteral("RETR %1").arg(m_remotePath));
            },
            Qt::SingleShotConnection);
    }
    else
    {
        m_data->connectToHost(m_dataHost, m_dataPort);
        connect(
            m_data,
            &QAbstractSocket::connected,
            this,
            [this]() {
                if (m_isUpload)
                    sendCommand(QStringLiteral("STOR %1").arg(m_remotePath));
                else
                    sendCommand(QStringLiteral("RETR %1").arg(m_remotePath));
            },
            Qt::SingleShotConnection);
    }
}

void FtpClient::startTransfer()
{
    // The absolute deadline keeps running from connect time. The idle timer
    // governs stalls during downloads (upload progress is invisible until the
    // server replies, so uploads are bounded by the absolute deadline only).
    if (!m_isUpload)
        m_idleTimer->start(kIdleTimeoutMs);
    if (m_isUpload)
    {
        QFile file(m_localPath);
        if (!file.open(QIODevice::ReadOnly))
        {
            abortTransfer(tr("Cannot open local file: %1").arg(m_localPath));
            return;
        }
        QByteArray data = file.readAll();
        file.close();
        // Write the payload, then half-close the data channel. QAbstractSocket
        // flushes any pending data before the connection actually closes, so
        // the server sees a clean EOF and replies 226.
        m_data->write(data);
        m_data->disconnectFromHost();
        m_lastProgressBytes = data.size();
        emit transferProgress(data.size(), data.size());
    }
    else
    {
        // Download: data arrives via onDataReadyRead until the server closes
        // the data channel (onDataFinished) or the 226 reply is processed.
        // Do NOT clear m_dataBuffer here: the server may send payload on the
        // data socket before this client processes the 150 reply on the
        // control socket (separate connections, no ordering guarantee), and
        // onDataReadyRead() has then already buffered it. The buffer is
        // reset when the download is initiated (download()).
    }
}

void FtpClient::finishTransfer()
{
    m_timeoutTimer->stop();
    if (m_idleTimer)
        m_idleTimer->stop();
    if (m_isUpload)
    {
        m_state = State::Idle;
        m_useSsl = false;
        emit uploadCompleted();
    }
    else
    {
        m_controlTransferDone = true;
        tryFinalizeDownload();
    }
}

bool FtpClient::writeDownloadedData(QString& error)
{
    // QSaveFile writes to a temporary sibling and atomically renames on
    // commit — a failed/partial write never clobbers an existing file.
    QSaveFile file(m_localPath);
    if (!file.open(QIODevice::WriteOnly))
    {
        error = tr("Could not write the file: %1").arg(file.errorString());
        return false;
    }
    if (file.write(m_dataBuffer) != m_dataBuffer.size())
    {
        error = tr("Could not write the file: short write");
        // file goes out of scope without commit() — temp file is discarded
        return false;
    }
    if (!file.commit())
    {
        error = tr("Could not write the file: %1").arg(file.errorString());
        return false;
    }
    return true;
}

void FtpClient::tryFinalizeDownload()
{
    if (m_finalized || m_isUpload)
        return;
    // Both sides must agree: the data socket reached EOF and the control
    // channel reported success (226/2xx).
    if (!m_dataTransferDone || !m_controlTransferDone)
        return;
    m_finalized = true;
    QString error;
    if (!writeDownloadedData(error))
    {
        m_state = State::Idle;
        m_useSsl = false;
        m_dataBuffer.clear();
        emit transferFailed(error);
        return;
    }
    m_lastProgressBytes = m_dataBuffer.size();
    emit transferProgress(m_dataBuffer.size(), m_dataBuffer.size());
    m_dataBuffer.clear();
    m_state = State::Idle;
    m_useSsl = false;
    emit downloadCompleted();
}

void FtpClient::onDataReadyRead()
{
    if (!m_isUpload)
    {
        const QByteArray chunk = m_data->readAll();
        if (m_dataBuffer.size() + chunk.size() > kMaxDownloadBytes)
        {
            abortTransfer(
                tr("Download exceeded the %1 MB size limit").arg(kMaxDownloadBytes / (1024 * 1024)));
            return;
        }
        m_dataBuffer += chunk;
        if (m_idleTimer)
            m_idleTimer->start(kIdleTimeoutMs);
    }
}

void FtpClient::onDataFinished()
{
    if (m_isUpload)
        return;
    // The server may report disconnect before the final readyRead() is
    // delivered to this client (platform-dependent, observed on macOS).
    // Drain any data still in the socket before declaring the transfer done,
    // otherwise tryFinalizeDownload() would commit an empty file.
    m_dataBuffer += m_data->readAll();
    m_dataTransferDone = true;
    tryFinalizeDownload();
}

void FtpClient::onSocketError(QAbstractSocket::SocketError error)
{
    Q_UNUSED(error);
    abortTransfer(m_control->errorString());
}

void FtpClient::onDataError(QAbstractSocket::SocketError error)
{
    // RemoteHostClosedError is the normal server-side EOF at the end of a
    // download; it is completed by onDataFinished()/the 226 reply, not a failure.
    if (error == QAbstractSocket::RemoteHostClosedError)
        return;
    if (m_state == State::Passive || m_state == State::Transferring)
        abortTransfer(m_data->errorString());
}

void FtpClient::abortTransfer(const QString& error)
{
    m_state = State::Idle;
    m_useSsl = false;
    m_replyBuffer.clear();
    m_dataBuffer.clear();
    m_dataTransferDone = false;
    m_controlTransferDone = false;
    m_finalized = false;
    m_timeoutTimer->stop();
    if (m_idleTimer)
        m_idleTimer->stop();
    if (m_data->state() != QAbstractSocket::UnconnectedState)
        m_data->abort();
    if (m_control->state() != QAbstractSocket::UnconnectedState)
        m_control->abort();
    emit transferFailed(error);
}

void FtpClient::onSslErrors(const QList<QSslError>& errors)
{
    if (m_allowSelfSignedCertificates)
    {
        // Self-signed FTPS certificates are accepted; the channel is encrypted
        // against passive network sniffing. Qt aborts the TLS handshake unless
        // ignoreSslErrors() is called in response to sslErrors(), so accept the
        // errors on whichever socket emitted them.
        if (auto* sock = qobject_cast<QSslSocket*>(sender()))
            sock->ignoreSslErrors();
        return;
    }

    // Certificate verification is enabled: an SSL error (e.g. self-signed or
    // untrusted cert) aborts the transfer rather than silently accepting a
    // potentially fraudulent server.
    QStringList errorStrings;
    for (const QSslError& err : errors)
        errorStrings.append(err.errorString());
    abortTransfer(
        tr("FTPS certificate verification failed: %1").arg(errorStrings.join(QLatin1String("; "))));
}
