using System;
using System.Collections.Generic;
using System.Globalization;

namespace EFOS;

/// <summary>yt-dlp'nin "AUDIO|acodec|abr|format_id" satırını okunur bir kaynak bilgisine çevirir.</summary>
internal static class KaynakSes
{
	/// <summary>Kaydedilen dosyanın biçimi: mp3 → "MP3", diğerleri → ".m4a" gibi.</summary>
	public static string Hedef(string ext) =>
		ext.Equals("mp3", StringComparison.OrdinalIgnoreCase) ? "MP3" : "." + ext.ToLowerInvariant();

	public static (string Info, bool Low)? Coz(string line)
	{
		string[] p = line.Split('|');
		if (p.Length < 4) return null;
		string acodec = p[1].Trim().ToLowerInvariant();
		bool hasAbr = double.TryParse(p[2].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double abr);
		string formatId = p[3].Trim();
		string codec =
			acodec.StartsWith("opus") ? "Opus" :
			acodec.StartsWith("mp4a") || acodec.StartsWith("aac") ? "AAC" :
			acodec.StartsWith("mp3") ? "MP3" :
			acodec.StartsWith("vorbis") ? "Vorbis" :
			acodec.StartsWith("flac") ? "FLAC" :
			acodec.Length == 0 || acodec == "none" || acodec == "na" ? "" : p[1].Trim();
		var parts = new List<string>();
		if (hasAbr) parts.Add(Math.Round(abr).ToString(CultureInfo.InvariantCulture) + " kbps");
		if (codec.Length > 0) parts.Add(codec);
		if (parts.Count == 0) return null;
		bool low = formatId == "18" || (hasAbr && abr < 100.0);
		return (string.Join(" ", parts), low);
	}
}
