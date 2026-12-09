#pragma once

#include <QObject>
#include <QSettings>

class TtsSettings : public QObject
{
    Q_OBJECT

public:
    explicit TtsSettings(QObject *parent = nullptr);

    void load(QSettings &settings);
    void save(QSettings &settings) const;

    // Text-to-Speech
    int ttsVoice() const { return m_ttsVoice; }
    void setTtsVoice(int voice);
    int ttsSpeed() const { return m_ttsSpeed; }
    void setTtsSpeed(int speed);

signals:
    void settingsChanged();

private:
    int m_ttsVoice = 0;
    int m_ttsSpeed = 0;
};
