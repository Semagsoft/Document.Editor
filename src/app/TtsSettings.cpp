#include "TtsSettings.h"

TtsSettings::TtsSettings(QObject *parent)
    : QObject(parent)
{
}

void TtsSettings::load(QSettings &settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_ttsVoice = settings.value(QStringLiteral("TTSVoice"), 0).toInt();
    m_ttsSpeed = settings.value(QStringLiteral("TTSSpeed"), 0).toInt();
    settings.endGroup();
}

void TtsSettings::save(QSettings &settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("TTSVoice"), m_ttsVoice);
    settings.setValue(QStringLiteral("TTSSpeed"), m_ttsSpeed);
    settings.endGroup();
}

void TtsSettings::setTtsVoice(int voice)
{
    m_ttsVoice = voice;
    emit settingsChanged();
}

void TtsSettings::setTtsSpeed(int speed)
{
    m_ttsSpeed = speed;
    emit settingsChanged();
}
