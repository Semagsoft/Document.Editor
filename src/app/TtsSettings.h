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

#include <QObject>
#include <QSettings>
#include <QString>

class TtsSettings : public QObject
{
    Q_OBJECT

public:
    explicit TtsSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Text-to-Speech
    int ttsVoice() const { return m_ttsVoice; }
    void setTtsVoice(int voice);
    QString ttsVoiceModel() const { return m_ttsVoiceModel; }
    void setTtsVoiceModel(const QString& model);
    int ttsSpeed() const { return m_ttsSpeed; }
    void setTtsSpeed(int speed);

signals:
    void settingsChanged();

private:
    int m_ttsVoice = 0;
    QString m_ttsVoiceModel;
    int m_ttsSpeed = 0;
};
