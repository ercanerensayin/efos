package com.ercan.efos

import java.util.Locale

/** yt-dlp'nin "AUDIO|acodec|abr|format_id" satırını okunur bir kaynak bilgisine çevirir. */
object KaynakSes {
    /** Kaydedilen dosyanın biçimi: mp3 → "MP3", diğerleri → ".m4a" gibi. */
    fun hedef(ext: String): String = if (ext.equals("mp3", true)) "MP3" else "." + ext.lowercase(Locale.ROOT)

    /** Dönen değer: (ör. "129 kbps Opus", düşük kaynak mı?) ya da satır okunamazsa null. */
    fun coz(line: String): Pair<String, Boolean>? {
        val p = line.split('|')
        if (p.size < 4) return null
        val acodec = p[1].trim().lowercase(Locale.ROOT)
        val abr = p[2].trim().toDoubleOrNull()
        val formatId = p[3].trim()
        val codec = when {
            acodec.startsWith("opus") -> "Opus"
            acodec.startsWith("mp4a") || acodec.startsWith("aac") -> "AAC"
            acodec.startsWith("mp3") -> "MP3"
            acodec.startsWith("vorbis") -> "Vorbis"
            acodec.startsWith("flac") -> "FLAC"
            acodec.isEmpty() || acodec == "none" || acodec == "na" -> ""
            else -> p[1].trim()
        }
        val parts = listOfNotNull(abr?.let { "${Math.round(it)} kbps" }, codec.ifEmpty { null })
        if (parts.isEmpty()) return null
        val low = formatId == "18" || (abr != null && abr < 100.0)
        return parts.joinToString(" ") to low
    }
}
