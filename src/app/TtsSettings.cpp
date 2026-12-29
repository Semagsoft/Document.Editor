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
#include "TtsSettings.h"

TtsSettings::TtsSettings(QObject* parent) : QObject(parent) { }

void TtsSettings::load(QSettings& settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_ttsVoice = settings.value(QStringLiteral("TTSVoice"), 0).toInt();
    m_ttsVoiceModel = settings.value(QStringLiteral("TTSVoiceModel")).toString();
    m_ttsSpeed = settings.value(QStringLiteral("TTSSpeed"), 0).toInt();
    settings.endGroup();
}

void TtsSettings::save(QSettings& settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("TTSVoice"), m_ttsVoice);
    settings.setValue(QStringLiteral("TTSVoiceModel"), m_ttsVoiceModel);
    settings.setValue(QStringLiteral("TTSSpeed"), m_ttsSpeed);
    settings.endGroup();
}

void TtsSettings::setTtsVoice(int voice)
{
    m_ttsVoice = voice;
    emit settingsChanged();
}

void TtsSettings::setTtsVoiceModel(const QString& model)
{
    m_ttsVoiceModel = model;
    emit settingsChanged();
}

void TtsSettings::setTtsSpeed(int speed)
{
    m_ttsSpeed = speed;
    emit settingsChanged();
}
