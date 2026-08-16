using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SinifKuraProgrami
{
    public static class TurkceEkHelper
    {
        static readonly string vowels = "aıoueiöü";
        static readonly Dictionary<string, string> yumasamaListesi = new()
    {
        { "p", "b" },
        { "ç", "c" },
        { "t", "d" },
        { "k", "ğ" }
    };

        public static string Ekle(string fullName, TurkceEkTuru ekTuru)
        {
            if (string.IsNullOrWhiteSpace(fullName))
                return fullName;

            // Önce küçük harfe çevir
            string lowerName = fullName.Trim().ToLower();
            string name = lowerName;
            string ek = "";
            
            // Son kelimeyi bul
            string[] words = lowerName.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            string lastWord = words[^1]; // Son kelime
            
            char lastVowel = lastWord.LastOrDefault(c => vowels.Contains(c));
            bool endsWithVowel = vowels.Contains(lastWord[^1]);

            switch (ekTuru)
            {
                case TurkceEkTuru.Iyelik:
                    ek = lastVowel switch
                    {
                        'a' or 'ı' => "ın",
                        'e' or 'i' => "in",
                        'o' or 'u' => "un",
                        'ö' or 'ü' => "ün",
                        _ => "in"
                    };

                    // yumuşama uygulanmalı mı?
                    string lastLetter = lastWord[^1].ToString();
                    bool isYumusama = yumasamaListesi.ContainsKey(lastLetter) && !endsWithVowel;

                    if (isYumusama)
                        name = lowerName[..^lastWord.Length] + lastWord[..^1] + yumasamaListesi[lastLetter];
                    else
                        name = lowerName;

                    if (endsWithVowel)
                    {
                        // İsmi büyük harfe çevir, ekleri küçük bırak
                        return $"{lowerName.ToUpper()}'n{ek}";  // HÜSEYİN EMİR TÜFEKCİ'nin
                    }
                    else
                    {
                        // Yumuşama varsa sadece son kelimeyi değiştir
                        if (isYumusama)
                        {
                            //string originalName = fullName.Trim();
                            //string[] originalWords = originalName.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                            //string originalLastWord = originalWords[^1];
                            //string modifiedLastWord = originalLastWord[..^1] + yumasamaListesi[lastLetter];
                            //string modifiedName = originalName[..^originalLastWord.Length] + modifiedLastWord;
                            //return $"{modifiedName}'{ek}";  // KİTABIN
                        }
                        else
                        {
                            return $"{fullName.Trim()}'{ek}";  // DENİZ EFE BİLGİN'in
                        }
                    }
                    return $"{fullName.Trim()}'{ek}";

                case TurkceEkTuru.Yonelme:
                    ek = "aıou".Contains(lastVowel) ? "a" : "e";
                    string yonelmeKaynastirma = endsWithVowel ? "y" : "";
                    if (endsWithVowel)
                        return $"{lowerName.ToUpper()}'{yonelmeKaynastirma}{ek}";
                    else
                        return $"{fullName.Trim()}'{ek}";

                case TurkceEkTuru.Bulunma:
                    ek = "aıou".Contains(lastVowel) ? "da" : "de";
                    if (IsSertSessiz(lastWord[^1])) ek = ek.Replace('d', 't');
                    string bulunmaKaynastirma = endsWithVowel ? "y" : "";
                    if (endsWithVowel)
                        return $"{lowerName.ToUpper()}'{bulunmaKaynastirma}{ek}";
                    else
                        return $"{fullName.Trim()}'{ek}";

                case TurkceEkTuru.Ayrilma:
                    ek = "aıou".Contains(lastVowel) ? "dan" : "den";
                    if (IsSertSessiz(lastWord[^1])) ek = ek.Replace('d', 't');
                    string ayrilmaKaynastirma = endsWithVowel ? "y" : "";
                    if (endsWithVowel)
                        return $"{lowerName.ToUpper()}'{ayrilmaKaynastirma}{ek}";
                    else
                        return $"{fullName.Trim()}'{ek}";
            }

            return fullName; // Bu satıra hiç gelmemeli ama güvenlik için
        }

        private static bool IsSertSessiz(char c) =>
            "çfhkpsşt".Contains(char.ToLower(c));
    }

}
